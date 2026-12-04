import { validateRect } from './address.js';
import { validateValidationEntries, type ValidationEntry } from './validation-model.js';
import { assert, type Rect } from './types.js';
import { verificationYield } from './verification-yield.js';

const MAX_RANGES = 65536;
const MAX_CANDIDATES = 65536;
const MAX_WORK = 1_000_000;

export type ValidationCoverage = {
  readonly ruleIndexes: readonly (readonly number[])[];
  readonly pairCount: number;
};

function* candidateRectangles(rules: readonly ValidationEntry[], ranges?: readonly Rect[]) {
  for (const [ruleIndex, { range: rule }] of rules.entries()) {
    if (!ranges) {
      yield { range: rule, ruleIndex };
      continue;
    }
    for (const range of ranges)
      yield {
        range: {
          startRow: Math.max(range.startRow, rule.startRow),
          endRow: Math.min(range.endRow, rule.endRow),
          startColumn: Math.max(range.startColumn, rule.startColumn),
          endColumn: Math.min(range.endColumn, rule.endColumn),
        },
        ruleIndex,
      };
  }
}

/** Collect direct intersections, or all covered cells for a full worksheet review. */
export async function validationCandidates(
  inputRules: readonly ValidationEntry[],
  inputRanges: readonly Rect[] | undefined,
  dimensions: { rows: number; columns: number; names?: boolean },
  signal?: AbortSignal,
) {
  signal?.throwIfAborted();
  assert((inputRanges?.length ?? 0) <= MAX_RANGES, 'LIMIT_EXCEEDED', 'Too many validation ranges');
  const { rows, columns, names } = dimensions;
  const rules = validateValidationEntries(inputRules, rows, columns, names);
  const ranges = inputRanges?.map((range) => {
    validateRect(range);
    assert(
      range.endRow <= rows && range.endColumn <= columns,
      'INVALID_RANGE',
      'Range exceeds sheet dimensions',
    );
    return { ...range };
  });
  let work = rules.length * (ranges?.length ?? 1);
  assert(work <= MAX_WORK, 'LIMIT_EXCEEDED', 'Validation candidate work exceeded');
  const checkpoint = verificationYield(signal);
  const positions = new Map<number, { row: number; column: number; ruleIndexes: number[] }>();
  let scanned = 0;
  let pairCount = 0;
  for (const { range, ruleIndex } of candidateRectangles(rules, ranges)) {
    if (++scanned % 1024 === 0) await checkpoint();
    const { startRow, endRow, startColumn, endColumn } = range;
    if (startColumn >= endColumn) continue;
    for (let row = startRow; row < endRow; row++) {
      for (let column = startColumn; column < endColumn; column++) {
        assert(++work <= MAX_WORK, 'LIMIT_EXCEEDED', 'Validation candidate work exceeded');
        if (++scanned % 1024 === 0) await checkpoint();
        const key = row * columns + column;
        let cell = positions.get(key);
        if (!cell) {
          assert(
            positions.size < MAX_CANDIDATES,
            'LIMIT_EXCEEDED',
            'Too many validation candidates',
          );
          cell = { row, column, ruleIndexes: [] };
          positions.set(key, cell);
        }
        // All intersections for one rule are consecutive, including overlapping ranges.
        if (cell.ruleIndexes.at(-1) === ruleIndex) continue;
        cell.ruleIndexes.push(ruleIndex);
        pairCount++;
      }
    }
  }
  signal?.throwIfAborted();
  const ordered = [...positions.values()].sort((a, b) => a.row - b.row || a.column - b.column);
  const coverage: ValidationCoverage = {
    ruleIndexes: ordered.map((cell) => cell.ruleIndexes),
    pairCount,
  };
  return {
    rules,
    positions: ordered.map(({ row, column }) => ({ row, column })),
    coverage,
  };
}
