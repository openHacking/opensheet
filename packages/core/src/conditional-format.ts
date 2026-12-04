import { z } from 'zod';
import { parseFormula, parseNamedFormula } from '@opensheetjs/formula';
import {
  assert,
  LIMITS,
  rectSchema,
  styleSchema,
  type CellStyle,
  type CellValue,
  type Rect,
} from './types.js';
import { transformValidationRange } from './validation-range.js';
import {
  rewriteValidationSheetReferences,
  transformValidationEntries,
} from './validation-model.js';
import { abortable, verificationYield } from './verification-yield.js';

const numeric = z
  .object({
    kind: z.literal('number'),
    operator: z.enum(['eq', 'neq', 'lt', 'lte', 'gt', 'gte', 'between', 'notBetween']),
    first: z.number().finite(),
    second: z.number().finite().optional(),
  })
  .strict()
  .superRefine((value, context) => {
    const pair = value.operator === 'between' || value.operator === 'notBetween';
    if (
      pair !== (value.second !== undefined) ||
      (pair && value.second !== undefined && value.first > value.second)
    )
      context.addIssue({ code: 'custom', message: 'Invalid comparison bounds' });
  });
const textual = z
  .object({
    kind: z.literal('text'),
    operator: z.enum(['equals', 'notEquals', 'contains', 'notContains', 'startsWith', 'endsWith']),
    value: z.string().max(4096),
    caseSensitive: z.boolean(),
  })
  .strict();
const formula = z
  .object({ kind: z.literal('formula'), expression: z.string().min(1).max(4096) })
  .strict();
const visualStyle = styleSchema
  .pick({ bold: true, italic: true, underline: true, strike: true, color: true, background: true })
  .strict();
const ruleSchema = z
  .object({
    id: z
      .string()
      .min(1)
      .max(100)
      .regex(/^[\w-]+$/)
      .refine((id) => !['__proto__', 'constructor', 'prototype'].includes(id)),
    range: rectSchema.strict(),
    condition: z.union([numeric, textual, formula]),
    style: visualStyle,
    stopIfTrue: z.boolean(),
  })
  .strict();
export type ConditionalRule = z.infer<typeof ruleSchema>;
const MAX_RULES = 1024;
export const conditionalRulesSchema = z.array(ruleSchema).max(MAX_RULES);
export const MAX_CONDITIONAL_WORK = 1_000_000;
const MAX_TEXT = 1_000_000;

/** Validate and detach rules; array order is priority, highest first. */
export function validateConditionalRules(
  input: unknown,
  rows: number,
  columns: number,
  names = false,
): ConditionalRule[] {
  assert(
    Number.isInteger(rows) &&
      rows > 0 &&
      rows <= LIMITS.rows &&
      Number.isInteger(columns) &&
      columns > 0 &&
      columns <= LIMITS.columns,
    'INVALID_ARGUMENT',
    'Invalid conditional formatting dimensions',
  );
  assert(
    Array.isArray(input) && input.length <= MAX_RULES,
    'LIMIT_EXCEEDED',
    'Too many conditional formatting rules',
  );
  const seen = new Set<string>();
  const validated: ConditionalRule[] = [];
  const expressions = new Set<string>();
  let text = 0;
  for (const item of input) {
    const parsed = ruleSchema.safeParse(item);
    assert(parsed.success, 'INVALID_ARGUMENT', 'Invalid conditional formatting rule');
    const rule = parsed.data;
    assert(!seen.has(rule.id), 'INVALID_ARGUMENT', 'Duplicate conditional formatting rule');
    seen.add(rule.id);
    assert(
      rule.range.startRow < rule.range.endRow &&
        rule.range.startColumn < rule.range.endColumn &&
        rule.range.endRow <= rows &&
        rule.range.endColumn <= columns,
      'INVALID_ARGUMENT',
      'Invalid conditional formatting range',
    );
    assert(
      Object.keys(rule.style).length > 0 &&
        Object.values(rule.style).every((value) => value !== undefined),
      'INVALID_ARGUMENT',
      'Conditional formatting style must not be empty',
    );
    if (rule.condition.kind === 'text') text += rule.condition.value.length;
    if (rule.condition.kind === 'formula') {
      text += rule.condition.expression.length;
      if (!expressions.has(rule.condition.expression)) {
        try {
          (names ? parseNamedFormula : parseFormula)(rule.condition.expression);
        } catch {
          assert(false, 'INVALID_ARGUMENT', 'Invalid conditional formatting formula');
        }
        expressions.add(rule.condition.expression);
      }
    }
    assert(text <= MAX_TEXT, 'LIMIT_EXCEEDED', 'Conditional formatting text budget exceeded');
    validated.push(rule);
  }
  return structuredClone(validated);
}

function matches(rule: ConditionalRule, value: CellValue): boolean {
  const condition = rule.condition;
  assert(
    condition.kind !== 'formula',
    'UNSUPPORTED_FEATURE',
    'Conditional formatting formula reader required',
  );
  if (condition.kind === 'number') {
    if (typeof value !== 'number' || !Number.isFinite(value)) return false;
    switch (condition.operator) {
      case 'eq':
        return value === condition.first;
      case 'neq':
        return value !== condition.first;
      case 'lt':
        return value < condition.first;
      case 'lte':
        return value <= condition.first;
      case 'gt':
        return value > condition.first;
      case 'gte':
        return value >= condition.first;
      case 'between':
        return value >= condition.first && value <= condition.second!;
      case 'notBetween':
        return value < condition.first || value > condition.second!;
    }
  }
  if (typeof value !== 'string') return false;
  const left = condition.caseSensitive ? value : value.toLowerCase();
  const right = condition.caseSensitive ? condition.value : condition.value.toLowerCase();
  switch (condition.operator) {
    case 'equals':
      return left === right;
    case 'notEquals':
      return left !== right;
    case 'contains':
      return left.includes(right);
    case 'notContains':
      return !left.includes(right);
    case 'startsWith':
      return left.startsWith(right);
    case 'endsWith':
      return left.endsWith(right);
  }
}

function applyVisual(overlay: CellStyle, style: ConditionalRule['style']) {
  if (overlay.bold === undefined && style.bold !== undefined) overlay.bold = style.bold;
  if (overlay.italic === undefined && style.italic !== undefined) overlay.italic = style.italic;
  if (overlay.underline === undefined && style.underline !== undefined)
    overlay.underline = style.underline;
  if (overlay.strike === undefined && style.strike !== undefined) overlay.strike = style.strike;
  if (overlay.color === undefined && style.color !== undefined) overlay.color = style.color;
  if (overlay.background === undefined && style.background !== undefined)
    overlay.background = style.background;
}

/** Resolve only visual overrides without mutating the base style or rules. */
export function conditionalStyle(
  rules: readonly ConditionalRule[],
  row: number,
  column: number,
  value: CellValue,
  base: CellStyle,
): CellStyle {
  assert(
    !(value && typeof value === 'object' && value.error === '#LIMIT!'),
    'LIMIT_EXCEEDED',
    'Conditional formatting calculation exceeded its work budget',
  );
  assert(
    typeof value !== 'string' || value.length <= LIMITS.text,
    'LIMIT_EXCEEDED',
    'Conditional formatting value exceeds text budget',
  );
  assert(
    Number.isInteger(row) &&
      row >= 0 &&
      row < LIMITS.rows &&
      Number.isInteger(column) &&
      column >= 0 &&
      column < LIMITS.columns,
    'INVALID_ARGUMENT',
    'Invalid conditional formatting cell',
  );
  const overlay: CellStyle = {};
  for (const rule of rules) {
    const range = rule.range;
    if (
      row < range.startRow ||
      row >= range.endRow ||
      column < range.startColumn ||
      column >= range.endColumn ||
      !matches(rule, value)
    )
      continue;
    applyVisual(overlay, rule.style);
    if (rule.stopIfTrue) break;
  }
  return { ...base, ...overlay };
}

/** Evaluate a bounded set of already-loaded cells; callers supply calculated values. */
export function conditionalViewport(
  rules: readonly ConditionalRule[],
  cells: readonly { row: number; column: number; value: CellValue; base: CellStyle }[],
): CellStyle[] {
  const coverage = planConditionalCoverage(rules, cells);
  checkViewportWork(coverage, cells);
  assert(
    !rules.some((rule) => rule.condition.kind === 'formula'),
    'UNSUPPORTED_FEATURE',
    'Conditional formatting formula reader required',
  );
  return cells.map((cell, index) =>
    conditionalStyle(
      coverage.cells[index].ruleIndexes.map((ruleIndex) => rules[ruleIndex]),
      cell.row,
      cell.column,
      cell.value,
      cell.base,
    ),
  );
}

type ViewCell = { row: number; column: number; value: CellValue; base: CellStyle };

function lowerBound<T>(sorted: readonly T[], value: number, key: (entry: T) => number) {
  let start = 0;
  let end = sorted.length;
  while (start < end) {
    const middle = (start + end) >>> 1;
    if (key(sorted[middle]) < value) start = middle + 1;
    else end = middle;
  }
  return start;
}

export type ConditionalCoverage = {
  readonly cells: readonly {
    readonly ruleIndexes: readonly number[];
    readonly textRules: number;
  }[];
  readonly predicateText: number;
  readonly usesFormulas: boolean;
};

/** Index requested cells once and record their applicable rules in priority order. */
export function planConditionalCoverage(
  rules: readonly ConditionalRule[],
  positions: readonly { row: number; column: number }[],
): ConditionalCoverage {
  assert(
    Array.isArray(rules) &&
      rules.length <= MAX_RULES &&
      Array.isArray(positions) &&
      positions.length <= 10_000,
    'LIMIT_EXCEEDED',
    'Conditional formatting viewport exceeds work budget',
  );
  const cells = positions.map(() => ({ ruleIndexes: [] as number[], textRules: 0 }));
  if (!rules.length || !positions.length) return { cells, predicateText: 0, usesFormulas: false };
  const columnsByRow = new Map<number, { column: number; index: number }[]>();
  let firstColumn = Infinity;
  let lastColumn = -Infinity;
  for (const [index, { row, column }] of positions.entries()) {
    firstColumn = Math.min(firstColumn, column);
    lastColumn = Math.max(lastColumn, column);
    const columns = columnsByRow.get(row);
    if (columns) columns.push({ column, index });
    else columnsByRow.set(row, [{ column, index }]);
  }
  const rows = [...columnsByRow].sort(([left], [right]) => left - right);
  for (const columns of columnsByRow.values()) columns.sort((a, b) => a.column - b.column);
  const rowNumber = ([row]: (typeof rows)[number]) => row;
  const columnNumber = ({ column }: { column: number }) => column;
  let rowChecks = 0;
  let matches = 0;
  let predicateText = 0;
  let usesFormulas = false;
  for (const [ruleIndex, { range, condition }] of rules.entries()) {
    if (range.endColumn <= firstColumn || range.startColumn > lastColumn) continue;
    const text = condition.kind === 'text';
    const formula = condition.kind === 'formula';
    const length = text ? condition.value.length : formula ? condition.expression.length : 0;
    for (
      let i = lowerBound(rows, range.startRow, rowNumber);
      i < rows.length && rows[i][0] < range.endRow;
      i++
    ) {
      assert(
        ++rowChecks <= MAX_CONDITIONAL_WORK,
        'LIMIT_EXCEEDED',
        'Conditional formatting viewport exceeds work budget',
      );
      const columns = rows[i][1];
      for (
        let j = lowerBound(columns, range.startColumn, columnNumber);
        j < columns.length && columns[j].column < range.endColumn;
        j++
      ) {
        assert(
          ++matches <= MAX_CONDITIONAL_WORK,
          'LIMIT_EXCEEDED',
          'Conditional formatting viewport exceeds work budget',
        );
        const cell = cells[columns[j].index];
        cell.ruleIndexes.push(ruleIndex);
        if (text) cell.textRules++;
        if (formula) usesFormulas = true;
        predicateText += length;
        assert(
          predicateText <= 10_000_000,
          'LIMIT_EXCEEDED',
          'Conditional formatting viewport exceeds text work budget',
        );
      }
    }
  }
  return { cells, predicateText, usesFormulas };
}

type FormulaRequest = {
  row: number;
  column: number;
  expression: string;
  rowOffset: number;
  columnOffset: number;
};

function checkViewportWork(coverage: ConditionalCoverage, cells: readonly ViewCell[]) {
  assert(
    coverage.cells.length === cells.length,
    'INVALID_ARGUMENT',
    'Conditional coverage must match the cell positions',
  );
  let textWork = coverage.predicateText;
  let valueText = 0;
  for (const [index, cell] of cells.entries()) {
    assert(
      !(cell.value && typeof cell.value === 'object' && cell.value.error === '#LIMIT!'),
      'LIMIT_EXCEEDED',
      'Conditional formatting calculation exceeded its work budget',
    );
    if (typeof cell.value !== 'string') continue;
    assert(
      cell.value.length <= LIMITS.text,
      'LIMIT_EXCEEDED',
      'Conditional formatting value exceeds text budget',
    );
    valueText += cell.value.length;
    textWork += cell.value.length * coverage.cells[index].textRules;
    assert(
      valueText <= 10_000_000 && textWork <= 10_000_000,
      'LIMIT_EXCEEDED',
      'Conditional formatting viewport exceeds text work budget',
    );
  }
}

/** A supplied plan belongs to the caller's validated rules and stable cells. */
export async function conditionalViewportWithFormulas(
  input: readonly ConditionalRule[],
  inputCells: readonly ViewCell[],
  evaluate: (request: FormulaRequest) => Promise<CellValue>,
  signal?: AbortSignal,
  names = false,
  planned?: ConditionalCoverage,
): Promise<CellStyle[]> {
  signal?.throwIfAborted();
  assert(
    Array.isArray(inputCells) && inputCells.length <= 10_000,
    'LIMIT_EXCEEDED',
    'Conditional formatting viewport exceeds work budget',
  );
  const rules = planned
    ? input
    : validateConditionalRules(input, LIMITS.rows, LIMITS.columns, names);
  // Bound raw text before cloning caller-supplied records.
  const coverage = planned ?? planConditionalCoverage(rules, inputCells);
  checkViewportWork(coverage, inputCells);
  signal?.throwIfAborted();
  const cells = planned ? inputCells : structuredClone(inputCells);
  const snapshotCoverage = planned ?? planConditionalCoverage(rules, cells);
  if (!planned) checkViewportWork(snapshotCoverage, cells);
  const checkpoint = verificationYield(signal);
  const results: CellStyle[] = [];
  let checks = 0;
  for (const [index, cell] of cells.entries()) {
    assert(
      Number.isInteger(cell.row) &&
        cell.row >= 0 &&
        cell.row < LIMITS.rows &&
        Number.isInteger(cell.column) &&
        cell.column >= 0 &&
        cell.column < LIMITS.columns,
      'INVALID_ARGUMENT',
      'Invalid conditional formatting cell',
    );
    const overlay: CellStyle = {};
    for (const ruleIndex of snapshotCoverage.cells[index].ruleIndexes) {
      const rule = rules[ruleIndex];
      if (++checks % 1024 === 0) await checkpoint();
      signal?.throwIfAborted();
      const range = rule.range;
      let matched: boolean;
      if (rule.condition.kind === 'formula') {
        assert(
          typeof evaluate === 'function',
          'UNSUPPORTED_FEATURE',
          'Conditional formatting formula reader required',
        );
        const result = await abortable(
          evaluate({
            row: cell.row,
            column: cell.column,
            expression: rule.condition.expression,
            rowOffset: cell.row - range.startRow,
            columnOffset: cell.column - range.startColumn,
          }),
          signal,
        );
        signal?.throwIfAborted();
        assert(
          !(result && typeof result === 'object' && result.error === '#LIMIT!'),
          'LIMIT_EXCEEDED',
          'Conditional formatting calculation exceeded its work budget',
        );
        matched = result === true;
      } else matched = matches(rule, cell.value);
      if (!matched) continue;
      applyVisual(overlay, rule.style);
      if (rule.stopIfTrue) break;
    }
    results.push({ ...cell.base, ...overlay });
  }
  return results;
}

/** Adjust ranges for a structural edit; deleted ranges are removed. */
export function transformConditionalRules(
  input: unknown,
  rows: number,
  columns: number,
  axis: 'row' | 'column',
  operation: 'insert' | 'delete',
  index: number,
  count: number,
  sheetName?: string,
  editedSheet?: { name: string; axisLength: number },
  names = false,
): ConditionalRule[] {
  const rules = validateConditionalRules(input, rows, columns, names);
  if (rules.some((rule) => rule.condition.kind === 'formula') || editedSheet) {
    const entries = rules.map((rule) => ({
      id: rule.id,
      range: rule.range,
      rule:
        rule.condition.kind === 'formula'
          ? {
              kind: 'formula',
              expression: rule.condition.expression,
              allowBlank: false,
              policy: 'reject',
            }
          : { kind: 'number', operator: 'eq', first: 0, allowBlank: false, policy: 'reject' },
    }));
    const transformed = transformValidationEntries(
      entries,
      rows,
      columns,
      axis,
      operation,
      index,
      count,
      sheetName,
      editedSheet,
      names,
    );
    const byId = new Map(rules.map((rule) => [rule.id, rule]));
    const output = transformed.map((entry) => {
      const original = byId.get(entry.id)!;
      return {
        ...original,
        range: entry.range,
        condition:
          original.condition.kind === 'formula' && entry.rule.kind === 'formula'
            ? { kind: 'formula' as const, expression: entry.rule.expression }
            : original.condition,
      };
    });
    const local = !editedSheet || sheetName?.toLowerCase() === editedSheet.name.toLowerCase();
    const delta = local ? (operation === 'insert' ? count : -count) : 0;
    return validateConditionalRules(
      output,
      rows + (axis === 'row' ? delta : 0),
      columns + (axis === 'column' ? delta : 0),
      names,
    );
  }
  const axisLength = axis === 'row' ? rows : columns;
  // Check the operation even for an empty collection.
  transformValidationRange(
    { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
    axis,
    operation,
    index,
    count,
    axisLength,
  );
  const transformed = rules.flatMap((rule) => {
    const range: Rect | null = transformValidationRange(
      rule.range,
      axis,
      operation,
      index,
      count,
      axisLength,
    );
    return range ? [{ ...rule, range }] : [];
  });
  const delta = operation === 'insert' ? count : -count;
  return validateConditionalRules(
    transformed,
    rows + (axis === 'row' ? delta : 0),
    columns + (axis === 'column' ? delta : 0),
    names,
  );
}

/** Rewrite explicit worksheet references without changing rule order or visual styles. */
export function rewriteConditionalSheetReferences(
  input: unknown,
  rows: number,
  columns: number,
  oldName: string,
  newName: string | null,
  names = false,
): ConditionalRule[] {
  const rules = validateConditionalRules(input, rows, columns, names);
  const entries = rules.flatMap((rule) =>
    rule.condition.kind === 'formula'
      ? [
          {
            id: rule.id,
            range: rule.range,
            rule: {
              kind: 'formula',
              expression: rule.condition.expression,
              allowBlank: false,
              policy: 'reject',
            },
          },
        ]
      : [],
  );
  const rewritten = rewriteValidationSheetReferences(
    entries,
    rows,
    columns,
    oldName,
    newName,
    names,
  );
  const expressions = new Map(rewritten.map((entry) => [entry.id, entry.rule]));
  for (const rule of rules) {
    if (rule.condition.kind !== 'formula') continue;
    const rewrittenRule = expressions.get(rule.id);
    assert(rewrittenRule?.kind === 'formula', 'INVALID_ARGUMENT', 'Missing rewritten formula');
    rule.condition.expression = rewrittenRule.expression;
  }
  return validateConditionalRules(rules, rows, columns, names);
}
