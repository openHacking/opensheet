import {
  intersects,
  LIMITS,
  matchesValidationRule,
  parseAddress,
  scalarValue,
  type CellInput,
  type Rect,
  type ValidationEntry,
} from '@opensheetjs/core';
import { decimalOperators, isXlsxDecimalBound } from './validation-decimal.js';

export type XlsxValidationSource = { fields: Map<string, string>; body?: string };
export type XlsxValidationSheet = {
  rules: XlsxValidationSource[];
  formulaCells: string[];
  formulaRanges: string[];
};
type DecimalRule = Extract<ValidationEntry['rule'], { kind: 'number' | 'date' | 'textLength' }> & {
  kind: 'number';
};
type Candidate = {
  ranges: Rect[];
  rule: DecimalRule;
  area: number;
  nonblank: number;
  incompatible: boolean;
};

function parseTargets(sqref: string | undefined): Rect[] | undefined {
  const refs = sqref?.trim().split(/[\t\r\n ]+/);
  if (!refs?.length || refs.length > 1024) return;
  const ranges: Rect[] = [];
  for (const ref of refs) {
    const pair = /^(\$?[A-Z]{1,3}\$?[1-9]\d{0,6})(?::(\$?[A-Z]{1,3}\$?[1-9]\d{0,6}))?$/i.exec(ref);
    if (!pair) return;
    const start = parseAddress(pair[1]);
    const end = parseAddress(pair[2] ?? pair[1]);
    if (
      start.row > end.row ||
      start.column > end.column ||
      end.row >= 1048576 ||
      end.column >= 16384
    )
      return;
    ranges.push({
      startRow: start.row,
      endRow: end.row + 1,
      startColumn: start.column,
      endColumn: end.column + 1,
    });
  }
  return ranges;
}

function parseBound(formula: string): number | undefined {
  const match = /^[+-]?(\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.exec(formula.trim());
  if (!match) return;
  const significant = match[1].replace('.', '').replace(/^0+|0+$/g, '');
  const value = Number(formula);
  if (significant.length <= 15 && (value !== 0 || !significant) && isXlsxDecimalBound(value))
    return value;
}

const ruleFields = new Set([
  'type',
  'operator',
  'allowBlank',
  'showErrorMessage',
  'errorStyle',
  'sqref',
  'showInputMessage',
  'showDropDown',
  'imeMode',
]);
const falseSetting = (value: string | undefined) =>
  value === undefined || value === '0' || value === 'false';
const trueSetting = (value: string | undefined) => value === '1' || value === 'true';

function validationTargets(sources: XlsxValidationSource[]): Rect[][] | undefined {
  const targets: Rect[][] = [];
  let count = 0;
  for (const { fields } of sources) {
    const ranges = parseTargets(fields.get('sqref'));
    if (!ranges || (count += ranges.length) > 1024) return;
    targets.push(ranges);
  }
  return targets;
}

function parseDecimal({ fields, body }: XlsxValidationSource): DecimalRule | undefined {
  const operator = (Object.keys(decimalOperators) as DecimalRule['operator'][]).find(
    (key) => decimalOperators[key] === (fields.get('operator') ?? 'between'),
  );
  const errorStyle = fields.get('errorStyle') ?? 'stop';
  const blank = fields.get('allowBlank');
  if (
    !operator ||
    fields.get('type') !== 'decimal' ||
    !trueSetting(fields.get('showErrorMessage')) ||
    (!falseSetting(blank) && !trueSetting(blank)) ||
    !['stop', 'warning'].includes(errorStyle) ||
    !falseSetting(fields.get('showInputMessage')) ||
    !falseSetting(fields.get('showDropDown')) ||
    (fields.has('imeMode') && fields.get('imeMode') !== 'noControl') ||
    [...fields.keys()].some((field) => !ruleFields.has(field))
  )
    return;
  const formulas =
    /^\s*<formula1>([^<>]+)<\/formula1>\s*(?:<formula2>([^<>]+)<\/formula2>\s*)?$/.exec(body ?? '');
  if (!formulas) return;
  const first = parseBound(formulas[1]);
  const second = formulas[2] === undefined ? undefined : parseBound(formulas[2]);
  const needSecond = operator === 'between' || operator === 'notBetween';
  if (
    first === undefined ||
    (needSecond ? second === undefined || first > second : formulas[2] !== undefined)
  )
    return;
  return {
    kind: 'number',
    operator,
    first,
    ...(second === undefined ? {} : { second }),
    allowBlank: trueSetting(blank),
    policy: errorStyle === 'stop' ? 'reject' : 'warn',
  };
}

/** Plan range ownership and reserve work before inspecting imported cells. */
export function planValidationImport({
  rules: sources,
  formulaCells,
  formulaRanges,
}: XlsxValidationSheet) {
  const candidates: Candidate[] = [];
  const byCell = new Map<number, Candidate>();
  const targets = validationTargets(sources);
  let rangeCount = 0;
  if (targets) {
    const allRanges = targets.flat();
    for (const [index, source] of sources.entries()) {
      const rule = parseDecimal(source);
      const ranges = targets[index];
      if (
        !rule ||
        ranges.some(
          (range) =>
            range.endRow > LIMITS.rows ||
            range.endColumn > LIMITS.columns ||
            allRanges.some((other) => range !== other && intersects(range, other)),
        )
      )
        continue;
      const area = ranges.reduce(
        (sum, range) =>
          sum + (range.endRow - range.startRow) * (range.endColumn - range.startColumn),
        0,
      );
      const cells = byCell.size + area;
      const count = rangeCount + ranges.length;
      // Native restore checks every target including blank cells, against every
      // entry. Reserve both that work and the range-intersection work.
      if (cells > 65536 || count * (cells + count) > 1_000_000) continue;
      const candidate = { ranges, rule, area, nonblank: 0, incompatible: false };
      candidates.push(candidate);
      rangeCount = count;
      for (const range of ranges)
        for (let row = range.startRow; row < range.endRow; row++)
          for (let column = range.startColumn; column < range.endColumn; column++)
            byCell.set(row * LIMITS.columns + column, candidate);
    }
  }
  // Consult raw formula locations even if the SheetJS caller omitted cell stubs
  // or formula parsing. A range formula can also cover cells with no <f> tag.
  for (const address of byCell.size ? formulaCells : []) {
    const { row, column } = parseAddress(address);
    const candidate = column < LIMITS.columns && byCell.get(row * LIMITS.columns + column);
    if (candidate) candidate.incompatible = true;
  }
  for (const ref of formulaRanges) {
    const ranges = parseTargets(ref);
    for (const candidate of candidates)
      if (
        !ranges ||
        candidate.ranges.some((target) => ranges.some((range) => intersects(target, range)))
      )
        candidate.incompatible = true;
  }
  return {
    inspect(row: number, column: number, input: CellInput) {
      const candidate = byCell.get(row * LIMITS.columns + column);
      if (!candidate || candidate.incompatible) return;
      // Hard violations would abort native restore. A formula's foreign cache
      // cannot prove that OpenSheet's recalculated value will fit the rule.
      if (input.type === 'formula' || (input.type === 'error' && input.code === '#LIMIT!')) {
        candidate.incompatible = true;
        return;
      }
      const value = scalarValue(input);
      if (value !== null && value !== '') candidate.nonblank++;
      if (candidate.rule.policy === 'reject' && !matchesValidationRule(candidate.rule, value))
        candidate.incompatible = true;
    },
    finish() {
      const entries: ValidationEntry[] = [];
      let preserved = 0;
      let rows = 0;
      let columns = 0;
      for (const { ranges, rule, area, nonblank, incompatible } of candidates) {
        if (incompatible || (rule.policy === 'reject' && !rule.allowBlank && area !== nonblank))
          continue;
        preserved++;
        for (const range of ranges) {
          rows = Math.max(rows, range.endRow);
          columns = Math.max(columns, range.endColumn);
          entries.push({ id: `xlsx-decimal-${entries.length + 1}`, range, rule: { ...rule } });
        }
      }
      return { entries, preserved, rows, columns };
    },
  };
}
