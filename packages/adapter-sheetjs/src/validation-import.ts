import {
  intersects,
  LIMITS,
  matchesValidationRule,
  parseAddress,
  scalarValue,
  type CellInput,
  type Rect,
  type ValidationEntry,
  type WorkbookFile,
} from '@opensheetjs/core';
import {
  decimalOperators,
  isXlsxTextLengthBound,
  parseXlsxDecimalLiteral,
} from './validation-decimal.js';
import { parseXlsxDateBound } from './date-serial.js';
import {
  listSourceRange,
  parseInlineList,
  type ListRule,
  type ListValue,
} from './validation-list.js';
import { xmlAttribute } from './worksheet-losses.js';

export type XlsxValidationSource = { fields: Map<string, string>; body?: string };
export type XlsxValidationSheet = {
  rules: XlsxValidationSource[];
  formulaCells: string[];
  formulaRanges: string[];
  dateSystem?: WorkbookFile['dateSystem'];
};
type ComparableRule = Extract<ValidationEntry['rule'], { kind: 'number' | 'date' | 'textLength' }>;
type MappedRule = {
  rule: ComparableRule | ListRule;
  listSource?: 'inline' | 'range';
};
type Candidate = MappedRule & {
  ranges: Rect[];
  area: number;
  nonblank: number;
  textWork: number;
  ruleWork: number;
  choices?: Set<ListValue>;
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

function parseRule(
  { fields, body }: XlsxValidationSource,
  dateSystem: WorkbookFile['dateSystem'] | undefined,
  readListRange: (formula: string) => ListValue[] | undefined,
): MappedRule | undefined {
  const type = fields.get('type');
  const operator = (Object.keys(decimalOperators) as ComparableRule['operator'][]).find(
    (key) => decimalOperators[key] === (fields.get('operator') ?? 'between'),
  );
  const errorStyle = fields.get('errorStyle') ?? 'stop';
  const blank = fields.get('allowBlank');
  if (
    !operator ||
    (type !== 'decimal' && type !== 'date' && type !== 'list' && type !== 'textLength') ||
    (type === 'date' && dateSystem === undefined) ||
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
  const policy = errorStyle === 'stop' ? 'reject' : 'warn';
  const allowBlank = trueSetting(blank);
  if (type === 'list') {
    // Calc adds the otherwise unused defaults when it saves a list.
    if (operator !== 'between' || (formulas[2] !== undefined && formulas[2].trim() !== '0')) return;
    const formula = xmlAttribute(formulas[1]).trim();
    const inline = parseInlineList(formula);
    const values = inline ?? readListRange(formula);
    if (!values) return;
    return {
      rule: { kind: 'list', values, allowBlank, policy },
      listSource: inline ? 'inline' : 'range',
    };
  }
  const bound =
    type === 'date' && dateSystem !== undefined
      ? (value: string) => parseXlsxDateBound(value, dateSystem)
      : parseXlsxDecimalLiteral;
  const first = bound(formulas[1]);
  const needSecond = operator === 'between' || operator === 'notBetween';
  const second = needSecond && formulas[2] !== undefined ? bound(formulas[2]) : undefined;
  // Calc writes a zero placeholder for the unused operand of one-sided rules.
  if (
    first === undefined ||
    (type === 'textLength' &&
      (!isXlsxTextLengthBound(first) ||
        (second !== undefined && !isXlsxTextLengthBound(second)))) ||
    (needSecond
      ? second === undefined || first > second
      : formulas[2] !== undefined && formulas[2].trim() !== '0')
  )
    return;
  return {
    rule: {
      kind: type === 'decimal' ? 'number' : type,
      operator,
      first,
      ...(second === undefined ? {} : { second }),
      allowBlank,
      policy,
    },
  };
}

/** Plan range ownership and reserve work before inspecting imported cells. */
export function planValidationImport(
  { rules: sources, formulaCells, formulaRanges, dateSystem: rawDateSystem }: XlsxValidationSheet,
  dateSystem: WorkbookFile['dateSystem'],
  readChoice: (row: number, column: number) => ListValue | undefined,
) {
  const candidates: Candidate[] = [];
  const byCell = new Map<number, Candidate>();
  const targets = validationTargets(sources);
  const formulaAreas = formulaRanges.map((ref) => parseTargets(ref));
  const key = (row: number, column: number) => row * LIMITS.columns + column;
  let formulaPositions: Set<number> | undefined;
  let listReads = 0;
  const readListRange = (formula: string) => {
    const range = listSourceRange(formula);
    if (
      !range ||
      formulaAreas.some((areas) => !areas || areas.some((area) => intersects(range, area)))
    )
      return;
    formulaPositions ??= new Set(
      formulaCells
        .map((ref) => parseAddress(ref))
        .filter(({ column }) => column < LIMITS.columns)
        .map(({ row, column }) => key(row, column)),
    );
    const values: ListValue[] = [];
    let text = 0;
    for (let row = range.startRow; row < range.endRow; row++)
      for (let column = range.startColumn; column < range.endColumn; column++) {
        if (++listReads > 65536 || formulaPositions.has(key(row, column))) return;
        const value = readChoice(row, column);
        if (value === undefined || value === '') return;
        if (typeof value === 'string' && (text += value.length) > 32768) return;
        values.push(value);
      }
    return values;
  };
  let rangeCount = 0;
  let ruleWork = 0;
  if (targets) {
    const allRanges = targets.flat();
    for (const [index, source] of sources.entries()) {
      const ranges = targets[index];
      if (
        ranges.some(
          (range) =>
            range.endRow > LIMITS.rows ||
            range.endColumn > LIMITS.columns ||
            allRanges.some((other) => range !== other && intersects(range, other)),
        )
      )
        continue;
      const mapped = parseRule(
        source,
        rawDateSystem === dateSystem ? rawDateSystem : undefined,
        readListRange,
      );
      if (!mapped) continue;
      const { rule } = mapped;
      const area = ranges.reduce(
        (sum, range) =>
          sum + (range.endRow - range.startRow) * (range.endColumn - range.startColumn),
        0,
      );
      const cells = byCell.size + area;
      const count = rangeCount + ranges.length;
      const weight =
        ranges.length *
        (rule.kind === 'list'
          ? rule.values.reduce(
              (sum: number, value) => sum + (typeof value === 'string' ? value.length + 1 : 1),
              0,
            )
          : 1);
      // Native restore checks every target including blank cells, against every
      // entry. Reserve both that work and the range-intersection work.
      if (cells > 65536 || count * (cells + count) + ruleWork + weight > 1_000_000) continue;
      const candidate: Candidate = {
        ...mapped,
        ranges,
        area,
        ruleWork: weight,
        textWork: 0,
        nonblank: 0,
        choices: rule.kind === 'list' ? new Set(rule.values) : undefined,
        incompatible: false,
      };
      candidates.push(candidate);
      rangeCount = count;
      ruleWork += weight;
      for (const range of ranges)
        for (let row = range.startRow; row < range.endRow; row++)
          for (let column = range.startColumn; column < range.endColumn; column++)
            byCell.set(key(row, column), candidate);
    }
  }
  // Consult raw formula locations even if the SheetJS caller omitted cell stubs
  // or formula parsing. A range formula can also cover cells with no <f> tag.
  for (const address of byCell.size ? formulaCells : []) {
    const { row, column } = parseAddress(address);
    const candidate = column < LIMITS.columns && byCell.get(row * LIMITS.columns + column);
    if (candidate) candidate.incompatible = true;
  }
  for (const ranges of formulaAreas) {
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
      if (
        (candidate.choices || candidate.rule.kind === 'textLength') &&
        typeof value === 'string'
      ) {
        candidate.textWork += value.length;
        if (candidate.ruleWork + candidate.textWork > 1_000_000) {
          candidate.incompatible = true;
          return;
        }
      }
      if (candidate.rule.policy === 'warn') return;
      const matched =
        candidate.choices && value !== null && value !== ''
          ? typeof value !== 'object' && candidate.choices.has(value)
          : matchesValidationRule(candidate.rule, value);
      if (!matched) candidate.incompatible = true;
    },
    finish() {
      const entries: ValidationEntry[] = [];
      let preserved = 0;
      let dates = 0;
      let textLengths = 0;
      let inlineLists = 0;
      let rangeLists = 0;
      let rows = 0;
      let columns = 0;
      let cells = 0;
      let work = 0;
      for (const {
        ranges,
        rule,
        area,
        nonblank,
        incompatible,
        ruleWork,
        textWork,
        listSource,
      } of candidates) {
        if (incompatible || (rule.policy === 'reject' && !rule.allowBlank && area !== nonblank))
          continue;
        const count = entries.length + ranges.length;
        if (count * (cells + area + count) + work + ruleWork + textWork > 1_000_000) continue;
        cells += area;
        work += ruleWork + textWork;
        preserved++;
        if (rule.kind === 'date') dates++;
        if (rule.kind === 'textLength') textLengths++;
        if (listSource === 'inline') inlineLists++;
        if (listSource === 'range') rangeLists++;
        for (const range of ranges) {
          rows = Math.max(rows, range.endRow);
          columns = Math.max(columns, range.endColumn);
          const type = rule.kind === 'number' ? 'decimal' : rule.kind;
          entries.push({ id: `xlsx-${type}-${entries.length + 1}`, range, rule: { ...rule } });
        }
      }
      return { entries, preserved, dates, textLengths, inlineLists, rangeLists, rows, columns };
    },
  };
}
