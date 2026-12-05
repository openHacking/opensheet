import {
  evaluateFormula,
  FormulaError,
  parseFormula,
  parseNamedFormula,
  transformReferences,
  type AST,
  type Reference,
} from '@opensheetjs/formula';
import { key, LIMITS, scalarValue, type CellValue, type SheetSnapshot } from './types.js';
import { ByteCache } from './storage.js';
import type { NamedFormulaBinder } from './named-range-model.js';

export type RelativeFormula = { expression: string; rowOffset: number; columnOffset: number };
type FormulaWork = { references: number; text: { remaining: number } };

export function parseRelativeFormula(request: RelativeFormula, names: boolean) {
  return transformReferences(
    (names ? parseNamedFormula : parseFormula)(request.expression),
    (ref) => {
      const row = ref.row + (ref.absoluteRow ? 0 : request.rowOffset);
      const column = ref.column + (ref.absoluteColumn ? 0 : request.columnOffset);
      return row < 0 || row >= LIMITS.rows || column < 0 || column >= LIMITS.columns
        ? null
        : { ...ref, row, column };
    },
  );
}

export class FormulaCalculation {
  private cache = new ByteCache<{ value: CellValue; depth: number }>(4 * 1024 * 1024);
  private instant?: number;
  private readClock = () => (this.instant ??= Date.now());
  get cacheBytes() {
    return this.cache.bytes;
  }
  constructor(
    private readSheet: (id: string) => Readonly<SheetSnapshot>,
    private findSheet: (name: string) => string | undefined,
    private dateSystem: '1900' | '1904' = '1900',
    private bindNames?: NamedFormulaBinder,
  ) {}
  clear() {
    this.cache.clear();
    this.instant = undefined;
  }
  createRelativeEvaluator(sheetId: string) {
    const work: FormulaWork = { references: 1_000_000, text: { remaining: 10_000_000 } };
    return (request: RelativeFormula) => {
      if (--work.references < 0) return { error: '#LIMIT!' };
      try {
        return this.evaluate(
          sheetId,
          parseRelativeFormula(request, !!this.bindNames),
          new Set(),
          { depth: 0 },
          work,
        );
      } catch (error) {
        return { error: error instanceof Error ? error.message : '#VALUE!' };
      }
    };
  }
  private evaluate(
    sheetId: string,
    ast: AST,
    stack: Set<string>,
    childDepth: { depth: number },
    work?: FormulaWork,
  ): CellValue {
    return evaluateFormula(
      this.bindNames ? this.bindNames(sheetId, ast) : ast,
      (ref: Reference) => {
        if (work && --work.references < 0) throw new FormulaError('#LIMIT!');
        const target = ref.sheet ? this.findSheet(ref.sheet) : sheetId;
        return target
          ? this.value(target, ref.row, ref.column, stack, childDepth, work)
          : { error: '#REF!' };
      },
      undefined,
      this.dateSystem,
      work?.text,
      this.readClock,
    );
  }
  value(
    sheetId: string,
    row: number,
    column: number,
    stack = new Set<string>(),
    parent?: { depth: number },
    work?: FormulaWork,
  ): CellValue {
    const sh = this.readSheet(sheetId);
    if (row >= sh.rowOrder.length || column >= sh.columnOrder.length || row < 0 || column < 0)
      return { error: '#REF!' };
    const k = `${sheetId}:${row}:${column}`;
    if (stack.has(k)) return { error: '#CYCLE!' };
    const cached = this.cache.get(k);
    if (cached !== undefined) {
      if (stack.size + cached.depth > 128) return { error: '#LIMIT!' };
      if (parent) parent.depth = Math.max(parent.depth, cached.depth);
      return cached.value;
    }
    const c = sh.cells[key(sh.rowOrder[row], sh.columnOrder[column])];
    if (!c) return null;
    if (c.input.type !== 'formula') return scalarValue(c.input);
    if (stack.size >= 128) return { error: '#LIMIT!' };
    stack.add(k);
    const childDepth = { depth: 0 };
    let result: CellValue;
    try {
      const ast = (this.bindNames ? parseNamedFormula : parseFormula)(c.input.expression);
      result = this.evaluate(sheetId, ast, stack, childDepth, work);
    } catch (e) {
      result = { error: e instanceof Error ? e.message : '#VALUE!' };
    } finally {
      stack.delete(k);
    }
    const depth = childDepth.depth + 1;
    if (parent) parent.depth = Math.max(parent.depth, depth);
    if (!(result && typeof result === 'object' && ['#LIMIT!', '#CYCLE!'].includes(result.error))) {
      // Account for keys and per-entry overhead as well as string/error payloads.
      const bytes =
        160 +
        k.length * 2 +
        (typeof result === 'string' ? result.length * 2 : 0) +
        (result && typeof result === 'object' ? result.error.length * 2 : 0);
      this.cache.set(k, { value: result, depth }, bytes);
    }
    return result;
  }
}
