import { assert, LIMITS, type CellValue } from './types.js';
import { matchesValidationRule } from './validation-rule.js';
import { validateValidationEntries, type ValidationEntry } from './validation-model.js';
import type { ValidationCoverage } from './validation-candidates.js';
import { abortable, verificationYield } from './verification-yield.js';

// Provisional internal bounds; not part of the public workbook contract.
const MAX_RULES = 1024;
const MAX_CELLS = 65536;
const MAX_WORK = 1_000_000;
const MAX_DETAILS = 32;
const CHECKPOINT = Symbol('validation checkpoint');
const CHECKPOINT_INTERVAL = 1024;

type Rule = ValidationEntry;
type Cell = { row: number; column: number; value: CellValue };
type Position = Pick<Cell, 'row' | 'column'>;
type Violation = { row: number; column: number; ruleId: string; policy: 'reject' | 'warn' };
type Report = { rejected: number; warnings: number; details: Violation[]; truncated: boolean };
type FormulaRequest = Position & { expression: string; rowOffset: number; columnOffset: number };
type Dimensions = { rows: number; columns: number; names?: boolean };
export type ValidationWarningCandidate = {
  position: Position;
  entry: Rule;
  value: CellValue;
};
export type ValidationWarningHooks = {
  mark: (index: number) => void;
  isExisting?: (candidate: ValidationWarningCandidate) => Promise<boolean>;
};

/** Pure, bounded prototype. This does not publish, approve warnings or enforce commands. */
function* checkPositions(
  rules: readonly Rule[],
  cells: readonly Position[],
  dimensions: Dimensions = { rows: LIMITS.rows, columns: LIMITS.columns },
  warning?: ValidationWarningHooks,
  coverage?: ValidationCoverage,
): Generator<
  number | FormulaRequest | { warning: ValidationWarningCandidate } | typeof CHECKPOINT,
  Report,
  CellValue
> {
  assert(
    rules.length <= MAX_RULES && cells.length <= MAX_CELLS,
    'LIMIT_EXCEEDED',
    'Validation batch exceeds limits',
  );
  assert(
    !coverage || coverage.ruleIndexes.length === cells.length,
    'INVALID_ARGUMENT',
    'Validation coverage must match the cell positions',
  );
  let work = coverage?.pairCount ?? rules.length * cells.length;
  assert(work <= MAX_WORK, 'LIMIT_EXCEEDED', 'Validation work budget exceeded');
  const checkedRules = validateValidationEntries(
    rules,
    dimensions.rows,
    dimensions.columns,
    dimensions.names,
  );
  const lists: Array<ReadonlySet<string | number | boolean> | undefined> = [];
  const bounds = { startRow: Infinity, endRow: 0, startColumn: Infinity, endColumn: 0 };
  for (const entry of checkedRules) {
    bounds.startRow = Math.min(bounds.startRow, entry.range.startRow);
    bounds.endRow = Math.max(bounds.endRow, entry.range.endRow);
    bounds.startColumn = Math.min(bounds.startColumn, entry.range.startColumn);
    bounds.endColumn = Math.max(bounds.endColumn, entry.range.endColumn);
    const weight =
      entry.rule.kind === 'list'
        ? entry.rule.values.reduce<number>(
            (sum, value) => sum + (typeof value === 'string' ? value.length + 1 : 1),
            0,
          )
        : entry.rule.kind === 'formula'
          ? entry.rule.expression.length
          : 1;
    work += weight;
    assert(work <= MAX_WORK, 'LIMIT_EXCEEDED', 'Validation work budget exceeded');
    lists.push(entry.rule.kind === 'list' ? new Set(entry.rule.values) : undefined);
  }
  for (const [index, cell] of cells.entries()) {
    if (index > 0 && index % CHECKPOINT_INTERVAL === 0) yield CHECKPOINT;
    assert(
      Number.isInteger(cell.row) &&
        cell.row >= 0 &&
        cell.row < dimensions.rows &&
        Number.isInteger(cell.column) &&
        cell.column >= 0 &&
        cell.column < dimensions.columns,
      'INVALID_ARGUMENT',
      'Invalid validation cell position',
    );
  }
  let rejected = 0,
    warnings = 0;
  const details: Violation[] = [];
  let scanned = 0;
  let pairIndex = 0;
  const allRuleIndexes = checkedRules.map((_rule, index) => index);
  for (const [cellIndex, cell] of cells.entries()) {
    if (
      !coverage &&
      (cell.row < bounds.startRow ||
        cell.row >= bounds.endRow ||
        cell.column < bounds.startColumn ||
        cell.column >= bounds.endColumn)
    ) {
      const previous = Math.floor(scanned / CHECKPOINT_INTERVAL);
      scanned += checkedRules.length;
      if (Math.floor(scanned / CHECKPOINT_INTERVAL) !== previous) yield CHECKPOINT;
      continue;
    }
    let value: CellValue | undefined;
    const ruleIndexes = coverage ? coverage.ruleIndexes[cellIndex] : allRuleIndexes;
    for (const index of ruleIndexes) {
      const entry = checkedRules[index];
      const { id, range, rule } = entry;
      if (++scanned % CHECKPOINT_INTERVAL === 0) yield CHECKPOINT;
      if (
        !coverage &&
        (cell.row < range.startRow ||
          cell.row >= range.endRow ||
          cell.column < range.startColumn ||
          cell.column >= range.endColumn)
      )
        continue;
      // Number every covered pair in cell and rule order, even when its value will pass.
      const warningIndex = pairIndex++;
      if (value === undefined) value = yield cellIndex;
      assert(
        !(value && typeof value === 'object' && value.error === '#LIMIT!'),
        'LIMIT_EXCEEDED',
        'Validation calculation exceeded its work budget',
      );
      if ((rule.kind === 'list' || rule.kind === 'textLength') && typeof value === 'string')
        work += value.length;
      assert(work <= MAX_WORK, 'LIMIT_EXCEEDED', 'Validation work budget exceeded');
      const list = lists[index];
      let matches: boolean;
      if (value !== null && typeof value === 'object') {
        // A rule cannot approve an error in the cell being validated.
        matches = false;
      } else if (rule.kind === 'formula') {
        if (value === null || value === '') matches = rule.allowBlank;
        else {
          work += rule.expression.length;
          assert(work <= MAX_WORK, 'LIMIT_EXCEEDED', 'Validation work budget exceeded');
          const result = yield {
            row: cell.row,
            column: cell.column,
            expression: rule.expression,
            rowOffset: cell.row - range.startRow,
            columnOffset: cell.column - range.startColumn,
          };
          assert(
            !(result && typeof result === 'object' && result.error === '#LIMIT!'),
            'LIMIT_EXCEEDED',
            'Validation calculation exceeded its work budget',
          );
          matches = result === true;
        }
      } else
        matches = list
          ? value === null || value === ''
            ? rule.allowBlank
            : typeof value !== 'object' && list.has(value)
          : matchesValidationRule(rule, value);
      if (matches) continue;
      if (rule.policy === 'reject') rejected++;
      else {
        if (warning?.isExisting && (yield { warning: { position: cell, entry, value } }) === true)
          continue;
        warnings++;
        warning?.mark(warningIndex);
      }
      if (details.length < MAX_DETAILS)
        details.push({ row: cell.row, column: cell.column, ruleId: id, policy: rule.policy });
    }
  }
  return { rejected, warnings, details, truncated: rejected + warnings > details.length };
}

export function checkValidationBatch(rules: readonly Rule[], cells: readonly Cell[]) {
  const checks = checkPositions(rules, cells);
  let step = checks.next();
  while (!step.done) {
    if (step.value === CHECKPOINT) {
      step = checks.next();
      continue;
    }
    assert(
      typeof step.value === 'number',
      'UNSUPPORTED_FEATURE',
      'Validation formula reader required',
    );
    step = checks.next(cells[step.value].value);
  }
  return step.value;
}

/** Read a stable staged revision using optional coverage from the caller-owned candidate plan. */
export async function checkStagedValidation(
  rules: readonly Rule[],
  positions: readonly Position[],
  read: (row: number, column: number) => Promise<CellValue>,
  signal?: AbortSignal,
  evaluateFormula?: (request: FormulaRequest) => Promise<CellValue>,
  dimensions?: Dimensions,
  warning?: ValidationWarningHooks,
  coverage?: ValidationCoverage,
): Promise<Report> {
  const checkpoint = verificationYield(signal);
  signal?.throwIfAborted();
  assert(positions.length <= MAX_CELLS, 'LIMIT_EXCEEDED', 'Validation batch exceeds limits');
  const snapshot = positions.map(({ row, column }) => ({ row, column }));
  const limits = dimensions ? { ...dimensions } : undefined;
  const checks = checkPositions(rules, snapshot, limits, warning, coverage);
  let step = checks.next();
  while (!step.done) {
    await checkpoint();
    signal?.throwIfAborted();
    if (step.value === CHECKPOINT) {
      step = checks.next();
      continue;
    }
    let value: CellValue;
    if (typeof step.value === 'number') {
      const { row, column } = snapshot[step.value];
      value = await abortable(read(row, column), signal);
    } else if ('warning' in step.value) {
      value = await abortable(warning!.isExisting!(step.value.warning), signal);
    } else {
      assert(evaluateFormula, 'UNSUPPORTED_FEATURE', 'Validation formula reader required');
      value = await abortable(evaluateFormula(step.value), signal);
    }
    signal?.throwIfAborted();
    step = checks.next(value);
  }
  return step.value;
}
