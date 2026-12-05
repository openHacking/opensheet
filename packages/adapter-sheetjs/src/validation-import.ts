import {
  address,
  intersects,
  LIMITS,
  matchesValidationRule,
  parseAddress,
  scalarValue,
  type CellInput,
  type CellValue,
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
import { constantBooleanCall, validationFormula } from './validation-formula.js';
import { importReferencedValidation } from './validation-referenced.js';
import {
  isXlsxWholeBound,
  numericValidationFormula,
  parseXlsxTimeBound,
  type NumericValidationDomain,
} from './validation-numeric-formula.js';
import { xmlAttribute } from './worksheet-losses.js';
import { parseXlsxTargets, xlsxCellDependency, xlsxFormulaTarget } from './xlsx-targets.js';

export type XlsxValidationSource = { fields: Map<string, string>; body?: string };
export type XlsxValidationSheet = {
  rules: XlsxValidationSource[];
  formulaCells: { address: string; constant?: boolean }[];
  formulaRanges: string[];
  dateSystem?: WorkbookFile['dateSystem'];
};
type ComparableRule = Extract<ValidationEntry['rule'], { kind: 'number' | 'date' | 'textLength' }>;
type FormulaRule = Extract<ValidationEntry['rule'], { kind: 'formula' }>;
type MappedRule = {
  rule: ComparableRule | ListRule | FormulaRule;
  numericDomain?: NumericValidationDomain;
  listSource?: 'inline' | 'range';
  predicate?: NonNullable<ReturnType<typeof validationFormula>>;
  referenced?: NonNullable<ReturnType<typeof importReferencedValidation>>;
};
type Candidate = MappedRule & {
  ranges: Rect[];
  area: number;
  nonblank: number;
  textWork: number;
  ruleWork: number;
  choices?: Set<ListValue>;
  incompatible: boolean;
  dependencies: NonNullable<ReturnType<typeof xlsxCellDependency>>[];
  presentation: {
    customMessages: boolean;
    hiddenDropdown: boolean;
    informationAlert: boolean;
  };
};

const ruleFields = new Set([
  'type',
  'operator',
  'allowBlank',
  'showErrorMessage',
  'errorStyle',
  'sqref',
  'showInputMessage',
  'showDropDown',
  'promptTitle',
  'prompt',
  'errorTitle',
  'error',
  'imeMode',
]);
const falseSetting = (value: string | undefined) =>
  value === undefined || value === '0' || value === 'false';
const trueSetting = (value: string | undefined) => value === '1' || value === 'true';
const key = (row: number, column: number) => row * LIMITS.columns + column;
type ReadChoice = (row: number, column: number, constant?: boolean) => ListValue | undefined;

export function verifiedListSource(source: XlsxValidationSheet, readChoice: ReadChoice) {
  const formulaAreas = source.formulaRanges.map((ref) => parseXlsxTargets(ref));
  let positions: Map<number, boolean | undefined> | undefined;
  return {
    readChoice,
    formulaAreas,
    formulasByPosition() {
      if (positions) return positions;
      positions = new Map();
      for (const { address, constant } of source.formulaCells) {
        const { row, column } = parseAddress(address);
        if (row >= LIMITS.rows || column >= LIMITS.columns) continue;
        const position = key(row, column);
        positions.set(position, positions.has(position) ? undefined : constant);
      }
      return positions;
    },
  };
}

function validationTargets(sources: XlsxValidationSource[]): Rect[][] | undefined {
  const targets: Rect[][] = [];
  let count = 0;
  for (const { fields } of sources) {
    const ranges = parseXlsxTargets(fields.get('sqref'));
    if (!ranges || (count += ranges.length) > 1024) return;
    targets.push(ranges);
  }
  return targets;
}

function parseRule(
  { fields, body }: XlsxValidationSource,
  dateSystem: WorkbookFile['dateSystem'] | undefined,
  readListRange: (formula: string) => ListValue[] | undefined,
  targets: Rect[],
): MappedRule | undefined {
  const type = fields.get('type');
  const operator = (Object.keys(decimalOperators) as ComparableRule['operator'][]).find(
    (key) => decimalOperators[key] === (fields.get('operator') ?? 'between'),
  );
  const errorStyle = fields.get('errorStyle') ?? 'stop';
  const blank = fields.get('allowBlank');
  const inputMessage = fields.get('showInputMessage');
  const dropdown = fields.get('showDropDown');
  if (
    !operator ||
    !['decimal', 'whole', 'date', 'time', 'list', 'textLength', 'custom'].includes(type ?? '') ||
    (type === 'date' && dateSystem === undefined) ||
    !trueSetting(fields.get('showErrorMessage')) ||
    (!falseSetting(blank) && !trueSetting(blank)) ||
    !['stop', 'warning', 'information'].includes(errorStyle) ||
    (!falseSetting(inputMessage) && !trueSetting(inputMessage)) ||
    (!falseSetting(dropdown) && !(type === 'list' && trueSetting(dropdown))) ||
    (fields.has('imeMode') && fields.get('imeMode') !== 'noControl') ||
    [...fields.keys()].some((field) => !ruleFields.has(field))
  )
    return;
  const formulas =
    /^\s*<formula1>([^<>]+)<\/formula1>\s*(?:<formula2>([^<>]+)<\/formula2>\s*)?$/.exec(body ?? '');
  if (!formulas) return;
  const policy = errorStyle === 'stop' ? 'reject' : 'warn';
  const allowBlank = trueSetting(blank);
  if (type === 'custom') {
    if (operator !== 'between' || (formulas[2] !== undefined && formulas[2].trim() !== '0')) return;
    const predicate = validationFormula(xmlAttribute(formulas[1]), xlsxFormulaTarget(targets));
    if (predicate)
      return {
        rule: { kind: 'formula', expression: predicate.expression, allowBlank, policy },
        predicate,
      };
    return;
  }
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
      : type === 'time'
        ? parseXlsxTimeBound
        : parseXlsxDecimalLiteral;
  const first = bound(formulas[1]);
  const needSecond = operator === 'between' || operator === 'notBetween';
  const second = needSecond && formulas[2] !== undefined ? bound(formulas[2]) : undefined;
  const fits =
    type === 'textLength' ? isXlsxTextLengthBound : type === 'whole' ? isXlsxWholeBound : undefined;
  // Calc writes a zero placeholder for the unused operand of one-sided rules.
  if (
    needSecond ? formulas[2] === undefined : formulas[2] !== undefined && formulas[2].trim() !== '0'
  )
    return;
  if (
    (type === 'decimal' ||
      type === 'whole' ||
      type === 'time' ||
      type === 'date' ||
      type === 'textLength') &&
    (first === undefined || (needSecond && second === undefined))
  ) {
    const referenced = importReferencedValidation(
      type,
      operator,
      xmlAttribute(formulas[1]),
      needSecond ? xmlAttribute(formulas[2]) : undefined,
      xlsxFormulaTarget(targets),
      dateSystem,
    );
    if (referenced) {
      const origin = targets[0];
      return {
        rule: {
          kind: 'formula',
          expression: referenced.expression(address(origin.startRow, origin.startColumn)),
          allowBlank,
          policy,
        },
        referenced,
      };
    }
    return;
  }
  if (
    first === undefined ||
    (fits && (!fits(first) || (second !== undefined && !fits(second)))) ||
    (needSecond && (second === undefined || first > second))
  )
    return;
  return {
    ...(type === 'whole' || type === 'time' ? { numericDomain: type } : {}),
    rule: {
      kind: type === 'date' || type === 'textLength' ? type : 'number',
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
  source: XlsxValidationSheet,
  dateSystem: WorkbookFile['dateSystem'],
  readChoice: ReadChoice,
  merges: readonly Rect[],
  resolveSheet?: (name: string) => ReturnType<typeof verifiedListSource> | undefined,
  resolveName?: (formula: string) => ReturnType<typeof listSourceRange>,
) {
  const { rules: sources, dateSystem: rawDateSystem } = source;
  const candidates: Candidate[] = [];
  const byCell = new Map<number, Candidate>();
  const targets = validationTargets(sources);
  const local = verifiedListSource(source, readChoice);
  const formulaInputs = new Map<number, CellValue>();
  const unverifiable = { error: '#LIMIT!' };
  let listReads = 0;
  const readListRange = (formula: string) => {
    const target = listSourceRange(formula) ?? resolveName?.(formula);
    if (!target) return;
    const { sheet, range } = target;
    const source = sheet === undefined ? local : resolveSheet?.(sheet);
    if (
      !source ||
      source.formulaAreas.some((areas) => !areas || areas.some((area) => intersects(range, area)))
    )
      return;
    const positions = source.formulasByPosition();
    const values: ListValue[] = [];
    let text = 0;
    for (let row = range.startRow; row < range.endRow; row++)
      for (let column = range.startColumn; column < range.endColumn; column++) {
        const position = key(row, column);
        const constant = positions.get(position);
        if (++listReads > 65536 || (constant === undefined && positions.has(position))) return;
        const value = source.readChoice(row, column, constant);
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
        ranges,
      );
      if (!mapped) continue;
      const { rule } = mapped;
      const dependency = mapped.predicate?.dependency;
      const dependencies = mapped.referenced?.dependencies ?? (dependency ? [dependency] : []);
      if (
        (mapped.predicate || mapped.numericDomain || mapped.referenced) &&
        merges.some(
          (merge) =>
            ranges.some((range) => intersects(merge, range)) ||
            dependencies.some(({ range }) => intersects(merge, range)),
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
      const domain = mapped.numericDomain;
      const referenced = mapped.referenced;
      const expressionAt =
        referenced?.expression ??
        (domain && rule.kind === 'number'
          ? (origin: string) => numericValidationFormula(domain, origin, rule)
          : undefined);
      const weight = expressionAt
        ? ranges.reduce((total, range) => {
            const origin = address(range.startRow, range.startColumn);
            const cells = (range.endRow - range.startRow) * (range.endColumn - range.startColumn);
            return total + (cells + 1) * expressionAt(origin).length;
          }, 0)
        : rule.kind === 'formula'
          ? (area + ranges.length) * rule.expression.length
          : ranges.length *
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
        dependencies,
        presentation: {
          customMessages:
            trueSetting(source.fields.get('showInputMessage')) ||
            ['promptTitle', 'prompt', 'errorTitle', 'error'].some(
              (key) => !!source.fields.get(key),
            ),
          hiddenDropdown: rule.kind === 'list' && trueSetting(source.fields.get('showDropDown')),
          informationAlert: source.fields.get('errorStyle') === 'information',
        },
      };
      candidates.push(candidate);
      rangeCount = count;
      ruleWork += weight;
      for (const range of ranges)
        for (let row = range.startRow; row < range.endRow; row++)
          for (let column = range.startColumn; column < range.endColumn; column++) {
            byCell.set(key(row, column), candidate);
            if (mapped.predicate || referenced) formulaInputs.set(key(row, column), null);
          }
      for (const { range } of dependencies)
        for (let row = range.startRow; row < range.endRow; row++)
          for (let column = range.startColumn; column < range.endColumn; column++)
            formulaInputs.set(key(row, column), null);
    }
  }
  // Consult raw formula locations even if the SheetJS caller omitted cell stubs
  // or formula parsing. A range formula can also cover cells with no <f> tag.
  const listTargets = new Map<number, boolean>();
  for (const [position, constant] of byCell.size ? local.formulasByPosition() : []) {
    const candidate = byCell.get(position);
    if (candidate) {
      if (
        candidate.rule.kind === 'list' &&
        constant !== undefined &&
        readChoice(Math.floor(position / LIMITS.columns), position % LIMITS.columns, constant) ===
          constant
      )
        listTargets.set(position, constant);
      else candidate.incompatible = true;
    }
    if (formulaInputs.has(position)) formulaInputs.set(position, unverifiable);
  }
  for (const ranges of local.formulaAreas) {
    for (const candidate of candidates) {
      if (
        !ranges ||
        ranges.some(
          (range) =>
            candidate.ranges.some((target) => intersects(target, range)) ||
            candidate.dependencies.some((dependency) => intersects(dependency.range, range)),
        )
      )
        candidate.incompatible = true;
    }
  }
  return {
    inspect(row: number, column: number, input: CellInput) {
      const index = key(row, column);
      const unverified =
        input.type === 'formula' || (input.type === 'error' && input.code === '#LIMIT!');
      if (formulaInputs.has(index) && formulaInputs.get(index) !== unverifiable)
        formulaInputs.set(index, unverified ? unverifiable : scalarValue(input));
      const candidate = byCell.get(index);
      if (!candidate || candidate.incompatible) return;
      // Hard violations would abort native restore. A formula's foreign cache
      // cannot prove that OpenSheet's recalculated value will fit the rule.
      const listConstant = listTargets.get(index);
      if (
        unverified &&
        (input.type !== 'formula' ||
          listConstant === undefined ||
          constantBooleanCall(input.expression) !== listConstant)
      ) {
        candidate.incompatible = true;
        return;
      }
      const value = input.type === 'formula' ? listConstant! : scalarValue(input);
      if (value !== null && value !== '') candidate.nonblank++;
      const lengthRule =
        candidate.referenced?.domain === 'textLength' ? candidate.referenced : undefined;
      if (
        (candidate.choices || candidate.rule.kind === 'textLength' || lengthRule) &&
        typeof value === 'string'
      ) {
        // A referenced interval uses LEN in both comparisons of the native predicate.
        candidate.textWork += value.length * (lengthRule?.second === undefined ? 1 : 2);
        if (candidate.ruleWork + candidate.textWork > 1_000_000) {
          candidate.incompatible = true;
          return;
        }
      }
      if (candidate.predicate || candidate.referenced || candidate.rule.policy === 'warn') return;
      const matched =
        candidate.choices && value !== null && value !== ''
          ? typeof value !== 'object' && candidate.choices.has(value)
          : matchesValidationRule(candidate.rule, value);
      const fitsDomain =
        !candidate.numericDomain ||
        value === null ||
        value === '' ||
        (typeof value === 'number' &&
          (candidate.numericDomain === 'whole'
            ? Number.isInteger(value)
            : value >= 0 && value < 1));
      if (!matched || !fitsDomain) candidate.incompatible = true;
    },
    finish() {
      const entries: ValidationEntry[] = [];
      let preserved = 0;
      let wholeRules = 0;
      let timeRules = 0;
      let dates = 0;
      let textLengths = 0;
      let formulas = 0;
      const referencedRules = { decimal: 0, whole: 0, time: 0, date: 0, textLength: 0 };
      let inlineLists = 0;
      let rangeLists = 0;
      const presentation = { customMessages: 0, hiddenDropdown: 0, informationAlert: 0 };
      let rows = 0;
      let columns = 0;
      let cells = 0;
      let work = 0;
      for (const {
        ranges,
        rule,
        numericDomain,
        area,
        nonblank,
        incompatible,
        ruleWork,
        textWork,
        listSource,
        predicate,
        referenced,
        dependencies,
        presentation: sourcePresentation,
      } of candidates) {
        if (incompatible || (rule.policy === 'reject' && !rule.allowBlank && area !== nonblank))
          continue;
        const count = entries.length + ranges.length;
        let candidateWork = ruleWork + textWork;
        const budget = 1_000_000 - count * (cells + area + count) - work;
        if (candidateWork > budget) continue;
        if (predicate || referenced) {
          let safe = true;
          for (const target of ranges) {
            for (let row = target.startRow; safe && row < target.endRow; row++)
              for (let column = target.startColumn; safe && column < target.endColumn; column++) {
                const read = (dependency: (typeof dependencies)[number]) => {
                  const position = dependency.position(row, column);
                  return formulaInputs.get(key(position.row, position.column))!;
                };
                for (const dependency of dependencies) {
                  const value = read(dependency);
                  if (typeof value === 'string') candidateWork += value.length;
                  if (value === unverifiable || candidateWork > budget) safe = false;
                }
                if (safe && rule.policy === 'reject') {
                  const input = formulaInputs.get(key(row, column))!;
                  if (input !== null && input !== '')
                    safe =
                      typeof input !== 'object' &&
                      (referenced
                        ? referenced.matches(input, read)
                        : predicate!.matches(dependencies.length ? read(dependencies[0]) : null));
                }
              }
            if (!safe) break;
          }
          if (!safe) continue;
          for (const { range } of dependencies) {
            rows = Math.max(rows, range.endRow);
            columns = Math.max(columns, range.endColumn);
          }
          if (referenced) referencedRules[referenced.domain]++;
          else formulas++;
        }
        cells += area;
        work += candidateWork;
        preserved++;
        if (sourcePresentation.customMessages) presentation.customMessages++;
        if (sourcePresentation.hiddenDropdown) presentation.hiddenDropdown++;
        if (sourcePresentation.informationAlert) presentation.informationAlert++;
        if (numericDomain === 'whole') wholeRules++;
        if (numericDomain === 'time') timeRules++;
        if (rule.kind === 'date') dates++;
        if (rule.kind === 'textLength') textLengths++;
        if (listSource === 'inline') inlineLists++;
        if (listSource === 'range') rangeLists++;
        for (const range of ranges) {
          rows = Math.max(rows, range.endRow);
          columns = Math.max(columns, range.endColumn);
          if (referenced && rule.kind === 'formula') {
            entries.push({
              id: `xlsx-referenced-${referenced.domain}-${entries.length + 1}`,
              range,
              rule: {
                ...rule,
                expression: referenced.expression(address(range.startRow, range.startColumn)),
              },
            });
          } else if (numericDomain && rule.kind === 'number') {
            entries.push({
              id: `xlsx-${numericDomain}-${entries.length + 1}`,
              range,
              rule: {
                kind: 'formula',
                expression: numericValidationFormula(
                  numericDomain,
                  address(range.startRow, range.startColumn),
                  rule,
                ),
                allowBlank: rule.allowBlank,
                policy: rule.policy,
              },
            });
          } else {
            const type = rule.kind === 'number' ? 'decimal' : rule.kind;
            entries.push({ id: `xlsx-${type}-${entries.length + 1}`, range, rule: { ...rule } });
          }
        }
      }
      return {
        entries,
        preserved,
        wholeRules,
        timeRules,
        dates,
        textLengths,
        formulas,
        referencedRules,
        inlineLists,
        rangeLists,
        presentation,
        rows,
        columns,
      };
    },
  };
}
