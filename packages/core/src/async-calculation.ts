import {
  evaluateFormula,
  parseFormula,
  parseNamedFormula,
  acceptsFunctionArity,
  functionDefinition,
  Aggregate,
  TextJoin,
  extractText,
  calendar,
  conditional,
  sumProduct,
  lookup,
  switchValue,
  conditionalPlan,
  FormulaError,
  type AST,
  type Reference,
} from '@opensheetjs/formula';
import { assert, type CellValue, scalarValue, type CellRecord } from './types.js';
import { ReferenceIndex } from './reference-index.js';
import type { Selection, Rect } from './types.js';
import { ByteCache } from './storage.js';
import type { NamedFormulaBinder } from './named-range-model.js';
import { parseRelativeFormula, type RelativeFormula } from './calculation.js';
type EvaluationWork = { remaining: number; signal?: AbortSignal };
type ScalarMemo = { generation: number; cache: ByteCache<CellValue> };
type EvaluationDepth = { depth: number; volatile?: boolean };
type CalculatedValue = { value: CellValue; depth: number };
type ReadClock = { instant?: number; generation?: number; values?: ByteCache<CalculatedValue> };
type CalculationReader = {
  read: (sheet: string, row: number, column: number) => Promise<CellRecord | undefined>;
  persistedAST?: (sheet: string, row: number, column: number) => Promise<AST | null | undefined>;
};
type SheetLookup = { generation: number; names?: Map<string, string | null> };
type Traversal = {
  references: number;
  clock: ReadClock;
  reader?: CalculationReader;
  sheetLookup?: SheetLookup;
};
export class AsyncCalculation {
  private cache: ByteCache<CalculatedValue>;
  private dependencies = new ReferenceIndex();
  private cacheGeneration = 0;
  private scalarGeneration = 0;
  private removed: string[] = [];
  private removing = false;
  get cacheBytes() {
    return this.cache.bytes;
  }
  get cacheBudget() {
    return this.cache.budget;
  }
  get hasNameBinder() {
    return this.bindNames !== undefined;
  }
  constructor(
    private read: CalculationReader['read'],
    private find: (name: string) => string | undefined,
    budget = 4 * 1024 * 1024,
    private persistedAST?: CalculationReader['persistedAST'],
    private dateSystem: () => '1900' | '1904' = () => '1900',
    private checkpoint?: () => void,
    private clock = () => Date.now(),
    private bindNames?: NamedFormulaBinder,
  ) {
    this.cache = this.newCache(budget);
  }
  private newCache(budget: number) {
    return new ByteCache<CalculatedValue>(budget, (id) => this.removeCached(id));
  }
  private removeCached(id: string) {
    this.cacheGeneration++;
    this.removed.push(id);
    if (this.removing) return;
    this.removing = true;
    try {
      while (this.removed.length) {
        const removed = this.removed.pop()!;
        this.dependencies.delete(removed);
        const [sheetId, row, column] = removed.split(':');
        for (const dependent of this.dependencies.query(sheetId, {
          startRow: +row,
          endRow: +row + 1,
          startColumn: +column,
          endColumn: +column + 1,
        }))
          this.cache.delete(dependent);
      }
    } finally {
      this.removing = false;
    }
  }
  clear() {
    this.cacheGeneration++;
    this.scalarGeneration++;
    // The entire graph is discarded, so per-entry eviction would only walk
    // dependents that are about to be discarded as well.
    this.cache = this.newCache(this.cache.budget);
    this.dependencies.clear();
  }
  setNameBinder(binder: NamedFormulaBinder | undefined) {
    this.bindNames = binder;
    this.clear();
  }
  invalidate(ranges: Selection[]) {
    this.cacheGeneration++;
    this.scalarGeneration++;
    // Deleting a cached result already propagates through removeCached.
    for (const range of ranges)
      for (const id of this.dependencies.query(range.sheetId, range)) this.cache.delete(id);
  }
  private resolveSheet(name: string, traversal: Traversal): string | undefined {
    const lookup = (traversal.sheetLookup ??= { generation: this.scalarGeneration });
    if (lookup.generation !== this.scalarGeneration) {
      lookup.names?.clear();
      lookup.generation = this.scalarGeneration;
    }
    const cached = lookup.names?.get(name);
    if (cached !== undefined) return cached ?? undefined;
    const id = this.find(name);
    // Bound aliases and misses as well as existing worksheet names.
    if (name.length <= 100 && (lookup.names?.size ?? 0) < 32)
      (lookup.names ??= new Map()).set(name, id ?? null);
    return id;
  }
  async value(
    sheet: string,
    row: number,
    column: number,
    stack?: Set<string>,
    work?: EvaluationWork,
    memo?: ScalarMemo,
    parent?: EvaluationDepth,
    checkpoint?: () => void,
    traversal?: Traversal,
  ): Promise<CellValue> {
    return this.resolveValue(sheet, row, column, stack, work, memo, parent, checkpoint, traversal);
  }
  // A range can consume a cache hit without suspending between cells.
  private resolveValue(
    sheet: string,
    row: number,
    column: number,
    stack = new Set<string>(),
    work?: EvaluationWork,
    memo?: ScalarMemo,
    parent?: EvaluationDepth,
    checkpoint?: () => void,
    traversal: Traversal = { references: 0, clock: {} },
  ): CellValue | Promise<CellValue> {
    work?.signal?.throwIfAborted();
    if (work && --work.remaining < 0) return { error: '#LIMIT!' };
    const id = `${sheet}:${row}:${column}`;
    if (stack.has(id)) return { error: '#CYCLE!' };
    const clock = traversal.clock;
    if (clock.generation !== this.scalarGeneration) {
      clock.values?.clear();
      clock.generation = this.scalarGeneration;
    }
    const timed = clock.values?.get(id);
    const cached = timed ?? this.cache.get(id);
    if (cached !== undefined) {
      if (stack.size + cached.depth > 128) return { error: '#LIMIT!' };
      if (parent) {
        parent.depth = Math.max(parent.depth, cached.depth);
        if (timed) parent.volatile = true;
      }
      return cached.value;
    }
    if (memo) {
      if (memo.generation !== this.scalarGeneration) {
        memo.cache.clear();
        memo.generation = this.scalarGeneration;
      }
      const scalar = memo.cache.get(id);
      if (scalar !== undefined) return scalar;
    }
    return this.readUncachedValue(
      sheet,
      row,
      column,
      id,
      stack,
      work,
      memo,
      parent,
      checkpoint,
      traversal,
    );
  }
  private async readUncachedValue(
    sheet: string,
    row: number,
    column: number,
    id: string,
    stack: Set<string>,
    work: EvaluationWork | undefined,
    memo: ScalarMemo | undefined,
    parent: EvaluationDepth | undefined,
    checkpoint: (() => void) | undefined,
    traversal: Traversal,
  ): Promise<CellValue> {
    const generation = this.cacheGeneration;
    const scalarGeneration = this.scalarGeneration;
    const clock = traversal.clock;
    const reader = traversal.reader;
    const cell = await (reader ? reader.read(sheet, row, column) : this.read(sheet, row, column));
    work?.signal?.throwIfAborted();
    if (!cell || cell.input.type !== 'formula') {
      const result = cell && cell.input.type !== 'formula' ? scalarValue(cell.input) : null;
      if (
        memo &&
        scalarGeneration === this.scalarGeneration &&
        memo.generation === scalarGeneration
      ) {
        const bytes = 192 + id.length * 2 + (typeof result === 'string' ? result.length * 2 : 128);
        memo.cache.set(id, result, bytes);
      }
      return result;
    }
    if (stack.size >= 128) return { error: '#LIMIT!' };
    stack.add(id);
    const childDepth: EvaluationDepth = { depth: 0 };
    let result: CellValue;
    let ast: AST | undefined;
    try {
      const persisted = this.bindNames
        ? undefined
        : await (reader?.persistedAST
            ? reader.persistedAST(sheet, row, column)
            : this.persistedAST?.(sheet, row, column));
      ast = persisted ?? (this.bindNames ? parseNamedFormula : parseFormula)(cell.input.expression);
      if (this.bindNames) ast = this.bindNames(sheet, ast);
      result = await this.evaluate(
        sheet,
        ast,
        stack,
        work,
        memo,
        childDepth,
        checkpoint,
        traversal,
      );
    } catch (error) {
      if (work?.signal?.aborted || (error as { code?: string }).code === 'ABORTED') throw error;
      result = { error: error instanceof Error ? error.message : '#VALUE!' };
    } finally {
      stack.delete(id);
    }
    const depth = childDepth.depth + 1;
    if (parent) {
      parent.depth = Math.max(parent.depth, depth);
      if (childDepth.volatile) parent.volatile = true;
    }
    if (childDepth.volatile) {
      if (
        scalarGeneration === this.scalarGeneration &&
        !(result && typeof result === 'object' && ['#LIMIT!', '#CYCLE!'].includes(result.error))
      ) {
        const values = (clock.values ??= new ByteCache(
          Math.max(memo?.cache.budget ?? 0, Math.min(this.cache.budget, 64 * 1024)),
        ));
        const bytes = 192 + id.length * 2 + (typeof result === 'string' ? result.length * 2 : 128);
        values.set(id, { value: result, depth }, bytes);
      }
      return result;
    }
    return this.remember(id, sheet, row, column, ast, result, generation, depth, traversal);
  }
  /** Reuse bounded scalar references only for the lifetime of one caller-owned read. */
  readSession(minimumScratchBytes = 0, checkpoint?: () => void, reader?: CalculationReader) {
    assert(
      Number.isSafeInteger(minimumScratchBytes) &&
        minimumScratchBytes >= 0 &&
        minimumScratchBytes <= 64 * 1024,
      'INVALID_ARGUMENT',
      'Invalid calculation scratch budget',
    );
    const memo: ScalarMemo = {
      generation: this.scalarGeneration,
      cache: new ByteCache(Math.max(minimumScratchBytes, Math.min(this.cache.budget, 64 * 1024))),
    };
    const clock: ReadClock = {};
    const sheetLookup: SheetLookup = { generation: this.scalarGeneration };
    const read = (sheet: string, row: number, column: number) =>
      this.value(sheet, row, column, new Set(), undefined, memo, undefined, checkpoint, {
        references: 0,
        clock,
        reader,
        sheetLookup,
      });
    return Object.assign(read, { usedClock: () => clock.instant !== undefined });
  }
  /** A shared calculation budget for one immutable staged workbook view. */
  validationSession(signal?: AbortSignal, steps = 1_000_000) {
    assert(
      Number.isSafeInteger(steps) && steps > 0 && steps <= 1_000_000,
      'INVALID_ARGUMENT',
      'Invalid validation calculation budget',
    );
    const work: EvaluationWork = { remaining: steps, signal };
    // The parent cache and persisted ASTs can belong to the pre-staging revision.
    // Keep both the values and parsed formulas local to this immutable staged view.
    const staged = new AsyncCalculation(
      this.read,
      this.find,
      this.cache.budget,
      undefined,
      this.dateSystem,
      this.checkpoint,
      this.clock,
      this.bindNames,
    );
    const traversal: Traversal = { references: 0, clock: {} };
    const evaluateFormula = async (sheet: string, request: RelativeFormula): Promise<CellValue> => {
      signal?.throwIfAborted();
      if (--work.remaining < 0) return { error: '#LIMIT!' };
      try {
        const ast = parseRelativeFormula(request, !!this.bindNames);
        return await staged.evaluate(
          sheet,
          this.bindNames ? this.bindNames(sheet, ast) : ast,
          new Set(),
          work,
          undefined,
          undefined,
          undefined,
          traversal,
        );
      } catch (error) {
        if (signal?.aborted || (error as { code?: string }).code === 'ABORTED') throw error;
        return { error: error instanceof Error ? error.message : '#VALUE!' };
      }
    };
    return {
      forSheet: (sheet: string) => ({
        read: (row: number, column: number) =>
          staged.value(
            sheet,
            row,
            column,
            new Set(),
            work,
            undefined,
            undefined,
            undefined,
            traversal,
          ),
        evaluateFormula: (request: Parameters<typeof evaluateFormula>[1]) =>
          evaluateFormula(sheet, request),
      }),
    };
  }
  private async evaluate(
    sheet: string,
    ast: AST,
    stack: Set<string>,
    shared?: EvaluationWork,
    memo?: ScalarMemo,
    depth?: EvaluationDepth,
    checkpoint = this.checkpoint,
    traversal: Traversal = { references: 0, clock: {} },
  ) {
    const work = shared ?? { remaining: 10_000_000 };
    let textWork: { remaining: number } | undefined;
    const readClock = () => {
      if (depth) depth.volatile = true;
      return (traversal.clock.instant ??= this.clock());
    };
    const resolveReference = (
      target: string | undefined,
      row: number,
      column: number,
    ): CellValue | Promise<CellValue> => {
      work.signal?.throwIfAborted();
      if (--work.remaining < 0) return { error: '#LIMIT!' };
      return target
        ? this.resolveValue(target, row, column, stack, shared, memo, depth, checkpoint, traversal)
        : { error: '#REF!' };
    };
    const readReference = (
      target: string | undefined,
      row: number,
      column: number,
    ): CellValue | Promise<CellValue> => {
      // Cached references still count toward the cooperative yield.
      if (++traversal.references < 1024) return resolveReference(target, row, column);
      traversal.references = 0;
      return new Promise<void>((resolve) => setTimeout(resolve, 0)).then(() => {
        checkpoint?.();
        return resolveReference(target, row, column);
      });
    };
    const targetSheet = (ref: Reference) =>
      ref.sheet ? this.resolveSheet(ref.sheet, traversal) : sheet;
    const literal = (value: CellValue): AST => ({ kind: 'literal', value });
    const run = async (ast: AST): Promise<CellValue> => {
      if (--work.remaining < 0) return { error: '#LIMIT!' };
      if (ast.kind === 'literal')
        return typeof ast.value === 'number' && !Number.isFinite(ast.value)
          ? { error: '#NUM!' }
          : ast.value;
      if (ast.kind === 'ref') return readReference(targetSheet(ast), ast.row, ast.column);
      if (ast.kind === 'name') return { error: ast.error ?? '#NAME?' };
      if (ast.kind === 'range') return { error: '#VALUE!' };
      if (ast.kind === 'unary')
        return evaluateFormula({ ...ast, value: literal(await run(ast.value)) }, () => null);
      if (ast.kind === 'binary') {
        const left = await run(ast.left);
        if (left && typeof left === 'object') return left;
        return evaluateFormula(
          { ...ast, left: literal(left), right: literal(await run(ast.right)) },
          () => null,
        );
      }
      const definition = functionDefinition(ast.name);
      if (!definition) return { error: '#NAME?' };
      if (!acceptsFunctionArity(definition, ast.args.length)) return { error: '#VALUE!' };
      if (
        definition.evaluation === 'conditional' ||
        definition.evaluation === 'sumproduct' ||
        definition.evaluation === 'lookup' ||
        definition.evaluation === 'switch' ||
        definition.evaluation === 'delimiter' ||
        definition.evaluation === 'calendar'
      ) {
        try {
          const iterator =
            definition.evaluation === 'calendar'
              ? calendar(ast.name, ast.args, this.dateSystem())
              : definition.evaluation === 'sumproduct'
                ? sumProduct(ast.args)
                : (definition.evaluation === 'lookup'
                    ? lookup
                    : definition.evaluation === 'switch'
                      ? switchValue
                      : definition.evaluation === 'delimiter'
                        ? extractText
                        : conditional)(ast.name, ast.args, (textWork ??= { remaining: 1_000_000 }));
          let step = iterator.next();
          while (!step.done) {
            if (work.remaining <= 0) return { error: '#LIMIT!' };
            step = iterator.next(await run(step.value));
          }
          return step.value;
        } catch (error) {
          if (error instanceof FormulaError) return { error: error.code };
          throw error;
        }
      }
      if (ast.name === 'IF') {
        const test = evaluateFormula(
          {
            kind: 'call',
            name: 'IF',
            args: [literal(await run(ast.args[0])), literal(true), literal(false)],
          },
          () => null,
        );
        return typeof test === 'object' && test
          ? test
          : run(ast.args[test ? 1 : 2] ?? literal(false));
      }
      if (ast.name === 'IFS') {
        for (let i = 0; i < ast.args.length; i += 2) {
          const test = evaluateFormula(
            {
              kind: 'call',
              name: 'IF',
              args: [literal(await run(ast.args[i])), literal(true), literal(false)],
            },
            () => null,
          );
          if (test && typeof test === 'object') return test;
          if (test) return run(ast.args[i + 1]);
        }
        return { error: '#N/A' };
      }
      if (ast.name === 'IFERROR' || ast.name === 'IFNA') {
        const v = await run(ast.args[0]);
        return v &&
          typeof v === 'object' &&
          v.error !== '#LIMIT!' &&
          v.error !== '#CYCLE!' &&
          (ast.name === 'IFERROR' || v.error === '#N/A')
          ? run(ast.args[1])
          : v;
      }
      if (definition.evaluation === 'aggregate' || definition.evaluation === 'text') {
        const aggregate =
          definition.evaluation === 'aggregate'
            ? new Aggregate(ast.name)
            : ast.name === 'TEXTJOIN'
              ? new TextJoin(await run(ast.args[0]), await run(ast.args[1]))
              : new TextJoin();
        for (const arg of ast.name === 'TEXTJOIN' ? ast.args.slice(2) : ast.args) {
          if (arg.kind !== 'range') aggregate.add(await run(arg), arg.kind === 'ref');
          else {
            const target = targetSheet(arg.start);
            const endRow = Math.max(arg.start.row, arg.end.row);
            const startColumn = Math.min(arg.start.column, arg.end.column);
            const endColumn = Math.max(arg.start.column, arg.end.column);
            for (let r = Math.min(arg.start.row, arg.end.row); r <= endRow; r++)
              for (let c = startColumn; c <= endColumn; c++) {
                if (work.remaining <= 0) return { error: '#LIMIT!' };
                const value = readReference(target, r, c);
                aggregate.add(value instanceof Promise ? await value : value, true);
              }
          }
        }
        return aggregate.result();
      }

      const args: AST[] = [];
      for (const arg of ast.args) {
        if (definition.evaluation === 'predicate' && arg.kind === 'range')
          return { error: '#VALUE!' };
        const value = await run(arg);
        if (value && typeof value === 'object' && definition.evaluation !== 'predicate')
          return value;
        args.push(literal(value));
      }
      const scalarTextWork =
        ast.name === 'FIND' || ast.name === 'SEARCH' || ast.name === 'NUMBERVALUE'
          ? (textWork ??= { remaining: 1_000_000 })
          : undefined;
      return evaluateFormula(
        { ...ast, args },
        () => null,
        undefined,
        this.dateSystem(),
        scalarTextWork,
        readClock,
      );
    };
    return run(ast);
  }
  private remember(
    id: string,
    sheet: string,
    row: number,
    column: number,
    ast: AST | undefined,
    result: CellValue,
    generation: number,
    depth: number,
    traversal: Traversal,
  ) {
    // Internal failures depend on the active traversal and are not stable cached values.
    if (result && typeof result === 'object' && ['#LIMIT!', '#CYCLE!'].includes(result.error))
      return result;
    if (!this.cache.budget || generation !== this.cacheGeneration) return result;
    const references = new Map<string, { sheet: string; range: Rect }>();
    const addRange = (
      target: string,
      startRow: number,
      endRow: number,
      startColumn: number,
      endColumn: number,
    ) => {
      const key = `${target}:${startRow}:${endRow}:${startColumn}:${endColumn}`;
      if (!references.has(key))
        references.set(key, {
          sheet: target,
          range: { startRow, endRow, startColumn, endColumn },
        });
    };
    const add = (ref: Reference, end = ref) => {
      const target = ref.sheet ? this.resolveSheet(ref.sheet, traversal) : sheet;
      if (!target) return;
      addRange(
        target,
        Math.min(ref.row, end.row),
        Math.max(ref.row, end.row) + 1,
        Math.min(ref.column, end.column),
        Math.max(ref.column, end.column) + 1,
      );
    };
    const visit = (node: AST) => {
      if (node.kind === 'ref') add(node);
      else if (node.kind === 'range') add(node.start, node.end);
      else if (node.kind === 'unary') visit(node.value);
      else if (node.kind === 'binary') {
        visit(node.left);
        visit(node.right);
      } else if (node.kind === 'call') {
        node.args.forEach(visit);
        if (functionDefinition(node.name)?.evaluation === 'conditional') {
          try {
            const plan = conditionalPlan(node.name, node.args);
            if (plan.values)
              add(plan.values.start, {
                ...plan.values.start,
                row: plan.values.start.row + plan.values.rows - 1,
                column: plan.values.start.column + plan.values.columns - 1,
              });
          } catch {
            /* Invalid plans have no additional projected dependencies. */
          }
        }
      }
    };
    if (ast) visit(ast);
    addRange(sheet, row, row + 1, column, column + 1);
    const refs = [...references.values()];
    const bytes = 80 + JSON.stringify(refs).length * 2 + JSON.stringify(result).length * 2;
    if (bytes > this.cache.budget) {
      this.cacheGeneration++;
      return result;
    }
    this.cache.set(id, { value: result, depth }, bytes);
    if (generation !== this.cacheGeneration) this.cache.delete(id);
    else this.dependencies.add(id, refs);
    return result;
  }
}
