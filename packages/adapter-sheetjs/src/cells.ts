import {
  address,
  isSafeLinkTarget,
  isSupportedNumberFormat,
  formulaHelp,
  LIMITS,
  type CellRecord,
  OpenSheetError,
  type Scalar,
  type CellStyle,
} from '@opensheetjs/core';
import { parseNamedFormula, type AST } from '@opensheetjs/formula';
import { add } from './report.js';
import {
  createPrecedenceNormalizer,
  mayDifferInPowerPrecedence,
  toXlsxFormula,
} from './formula.js';
import type { CompatibilityReport, Issue } from './types.js';
import { serialFromUtc } from './date-serial.js';
const functionSupport = new Map<string, boolean>();
export const XLSX_CELL_TEXT_LIMIT = 32767;
/** SheetJS interprets literal OOXML escape-shaped text while reading XLSX. */
export function hasXlsxEscapeText(value: unknown): boolean {
  return typeof value === 'string' && /_x[0-9a-f]{4}_/i.test(value);
}
export function hasXlsxControlText(value: unknown): boolean {
  return typeof value === 'string' && /[\u0000-\u0008\u000b-\u001f\ufffe\uffff]/.test(value);
}
export function hasXlsxUnpairedSurrogate(value: unknown): boolean {
  return (
    typeof value === 'string' &&
    /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(value)
  );
}
// SheetJS also attaches escaped HTML and a single XML text element to plain strings.
const plainSharedText =
  /^\s*<((?:[\w.-]+:)?t)(?:\s+xml:space\s*=\s*(?:"(?:default|preserve)"|'(?:default|preserve)'))?\s*(?:\/>|>[^<]*<\/\1\s*>)\s*$/;

function hasRichText(raw: unknown, html: unknown): boolean {
  if (raw && (typeof raw !== 'string' || !plainSharedText.test(raw))) return true;
  return typeof html === 'string' && /<(?!br\/>)/.test(html);
}

function hasBracketedReference(expression: string): boolean {
  if (!expression.includes('[')) return false;
  let quoted = false;
  let open = false;
  let content = false;
  for (let i = 0; i < expression.length; i++) {
    const char = expression[i];
    if (char === '"') {
      if (quoted && expression[i + 1] === '"') i++;
      else quoted = !quoted;
    } else if (!quoted) {
      if (char === '[') {
        if (open) content = true;
        else open = true;
      } else if (char === ']') {
        if (open && content) return true;
        open = false;
        content = false;
      } else if (open) content = true;
    }
  }
  return false;
}
function* functionNames(expression: string): Generator<{ name: string; start: number }> {
  const identifier = /[A-Za-z_][A-Za-z0-9_.]*/y;
  for (let i = 0; i < expression.length; ) {
    const char = expression[i];
    if (char === '"' || char === "'") {
      i++;
      while (i < expression.length) {
        const end = expression.indexOf(char, i);
        if (end < 0) {
          i = expression.length;
          break;
        }
        i = end + 1;
        if (expression[i] !== char) break;
        i++;
      }
      continue;
    }
    identifier.lastIndex = i;
    const match = identifier.exec(expression);
    if (!match) {
      i++;
      continue;
    }
    i = identifier.lastIndex;
    while (i < expression.length && /\s/.test(expression[i])) i++;
    if (expression[i] !== '(') continue;
    yield { name: match[0].toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, ''), start: match.index };
  }
}
function unsupportedFunction(expression: string): string | undefined {
  for (const { name } of functionNames(expression)) {
    let supported = functionSupport.get(name);
    if (supported === undefined) {
      supported = formulaHelp(`=${name}(`).call?.definition.name === name;
      if (name.length <= 128 && functionSupport.size < 256) functionSupport.set(name, supported);
    }
    if (!supported) return name;
  }
}
function isStandaloneFunction(expression: string, start: number): boolean {
  if (start === 0) return true;
  const previous = expression.codePointAt(start - 1)!;
  const code =
    previous >= 0xdc00 && previous <= 0xdfff && start > 1
      ? expression.codePointAt(start - 2)!
      : previous;
  return !/[\p{L}\p{N}\p{M}_.\\]/u.test(String.fromCodePoint(code));
}
function lookupInteropRisk(expression: string): boolean {
  if (!/(?:MATCH|[VHX]LOOKUP)\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression)) {
    if (
      ['MATCH', 'VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'XMATCH'].includes(name) &&
      isStandaloneFunction(expression, start)
    )
      return true;
  }
  return false;
}
const lookupInteropMessage =
  'MATCH, VLOOKUP, HLOOKUP, XLOOKUP and XMATCH may handle mixed types, duplicate keys, lookup errors, blanks or wildcards differently across spreadsheet applications';

function combinaInteropRisk(expression: string): boolean {
  if (!/COMBINA\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'COMBINA' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const combinaInteropMessage =
  'Some spreadsheet applications calculate COMBINA differently when choosing from zero items or choosing more items than there are types.';

function typeInteropRisk(expression: string): boolean {
  if (!/TYPE\s*\(/i.test(expression)) return false;
  if (
    ![...functionNames(expression)].some(
      ({ name, start }) =>
        (name === 'TYPE' || name === 'ERROR.TYPE') && isStandaloneFunction(expression, start),
    )
  )
    return false;
  let root: AST;
  try {
    root = parseNamedFormula(expression);
  } catch {
    return true;
  }
  const pending = [root];
  while (pending.length) {
    const node = pending.pop()!;
    if (node.kind === 'call') {
      const [argument] = node.args;
      if (
        argument &&
        (node.name === 'TYPE' || node.name === 'ERROR.TYPE') &&
        (argument.kind !== 'literal' ||
          (node.name === 'TYPE' && typeof argument.value === 'boolean') ||
          (node.name === 'ERROR.TYPE' &&
            argument.value !== null &&
            typeof argument.value === 'object'))
      )
        return true;
      pending.push(...node.args);
    } else if (node.kind === 'binary') pending.push(node.left, node.right);
    else if (node.kind === 'unary') pending.push(node.value);
  }
  return false;
}
const typeInteropMessage =
  'Calc may classify a referenced formula as type 8, treat logical results as numbers, or map error codes differently. OpenSheet evaluates scalar arguments in TYPE and ERROR.TYPE.';

function mayYieldArray(node: AST): boolean {
  if (node.kind === 'range' || node.kind === 'name') return true;
  if (node.kind === 'binary') return mayYieldArray(node.left) || mayYieldArray(node.right);
  if (node.kind === 'unary') return mayYieldArray(node.value);
  return (
    node.kind === 'call' &&
    ['IF', 'IFS', 'IFERROR', 'IFNA', 'SWITCH', 'CHOOSE'].includes(node.name) &&
    node.args.some(mayYieldArray)
  );
}

function sumProductInteropRisk(expression: string): boolean {
  if (!/SUMPRODUCT\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression)) {
    if (name !== 'SUMPRODUCT' || !isStandaloneFunction(expression, start)) continue;
    let root: AST;
    try {
      root = parseNamedFormula(expression);
    } catch {
      return true;
    }
    const pending = [root];
    while (pending.length) {
      const node = pending.pop()!;
      if (node.kind === 'call') {
        if (
          node.name === 'SUMPRODUCT' &&
          node.args.some((arg) => arg.kind !== 'range' && arg.kind !== 'name' && mayYieldArray(arg))
        )
          return true;
        pending.push(...node.args);
      } else if (node.kind === 'binary') pending.push(node.left, node.right);
      else if (node.kind === 'unary') pending.push(node.value);
    }
    return false;
  }
  return false;
}
const sumProductInteropMessage =
  'OpenSheet SUMPRODUCT accepts direct ranges and scalar calculations. This formula may require array expressions.';

function switchInteropRisk(expression: string): boolean {
  if (!/SWITCH\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'SWITCH' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const switchInteropMessage =
  'SWITCH may compare mixed types and blanks or handle errors in case values differently across spreadsheet applications';

function callInteropRisk(
  expression: string,
  names: readonly string[],
  risky: (args: AST[], name: string) => boolean,
): boolean {
  if (
    ![...functionNames(expression)].some(
      ({ name, start }) => names.includes(name) && isStandaloneFunction(expression, start),
    )
  )
    return false;
  let root: AST;
  try {
    root = parseNamedFormula(expression);
  } catch {
    return true;
  }
  const pending = [root];
  while (pending.length) {
    const node = pending.pop()!;
    if (node.kind === 'call') {
      if (names.includes(node.name) && risky(node.args, node.name)) return true;
      pending.push(...node.args);
    } else if (node.kind === 'binary') pending.push(node.left, node.right);
    else if (node.kind === 'unary') pending.push(node.value);
  }
  return false;
}

function chooseInteropRisk(expression: string): boolean {
  return (
    /CHOOSE\s*\(/i.test(expression) &&
    callInteropRisk(expression, ['CHOOSE'], (args) => args.some(mayYieldArray))
  );
}
const chooseInteropMessage =
  'OpenSheet CHOOSE requires a scalar index and returns a scalar. This formula may select or use a range.';

function addressInteropRisk(expression: string): boolean {
  return (
    /ADDRESS\s*\(/i.test(expression) &&
    callInteropRisk(expression, ['ADDRESS'], ([row, column, mode, style, sheet]) => {
      if ((row && mayYieldArray(row)) || (column && mayYieldArray(column))) return true;
      if (sheet && (sheet.kind !== 'literal' || (sheet.value !== null && sheet.value !== '')))
        return true;
      if (mode && mode.kind !== 'literal') return true;
      const anchoring = mode?.value == null ? 1 : Math.trunc(Number(mode.value));
      if (anchoring < 1 || anchoring > 4) return true;
      if (style?.kind === 'call' && style.args.length === 0) {
        if (style.name === 'TRUE') return false;
        if (style.name === 'FALSE') return anchoring > 1;
      }
      if (style && style.kind !== 'literal') return true;
      return (
        anchoring > 1 &&
        (style?.value === false ||
          style?.value === 0 ||
          (typeof style?.value === 'string' && style.value.toUpperCase() === 'FALSE'))
      );
    })
  );
}
const addressInteropMessage =
  'Spreadsheet applications may differ on ADDRESS qualifiers, relative R1C1 offsets, anchor modes, blank options or range arguments.';

function rankInteropRisk(expression: string): boolean {
  return (
    /RANK(?:\.(?:EQ|AVG))?\s*\(/i.test(expression) &&
    callInteropRisk(expression, ['RANK', 'RANK.EQ', 'RANK.AVG'], ([, source]) => {
      if (!source || ['range', 'ref', 'name'].includes(source.kind)) return false;
      return (
        (source.kind === 'literal' && typeof source.value === 'boolean') ||
        (source.kind === 'call' && ['TRUE', 'FALSE'].includes(source.name)) ||
        mayYieldArray(source)
      );
    })
  );
}
const rankInteropMessage =
  'Spreadsheet applications may rank logical values or evaluate array operands differently.';

function orderStatisticInteropRisk(expression: string): boolean {
  if (!/(?:MEDIAN|LARGE|SMALL)\s*\(/i.test(expression)) return false;
  return callInteropRisk(expression, ['MEDIAN', 'LARGE', 'SMALL'], (args, name) => {
    const inputs = name === 'MEDIAN' ? args : args.slice(0, 1);
    const rank = args[1];
    if (
      name !== 'MEDIAN' &&
      rank?.kind === 'literal' &&
      (typeof rank.value === 'string' ||
        (typeof rank.value === 'number' && (!Number.isInteger(rank.value) || rank.value < 1)))
    )
      return true;
    return inputs.some((input) => {
      if (input.kind === 'range' || input.kind === 'name') return false;
      if (input.kind === 'literal')
        return (
          typeof input.value === 'string' || (name !== 'MEDIAN' && typeof input.value === 'boolean')
        );
      if (name !== 'MEDIAN' && input.kind === 'call' && ['TRUE', 'FALSE'].includes(input.name))
        return true;
      return mayYieldArray(input);
    });
  });
}
const orderStatisticInteropMessage =
  'Spreadsheet applications may handle text, logical values, rank arguments or array expressions differently in MEDIAN, LARGE and SMALL.';

const percentileNames = [
  'PERCENTILE',
  'PERCENTILE.INC',
  'PERCENTILE.EXC',
  'QUARTILE',
  'QUARTILE.INC',
  'QUARTILE.EXC',
];
function percentileInteropRisk(expression: string): boolean {
  if (!/(?:PERCENTILE|QUARTILE)(?:\.(?:INC|EXC))?\s*\(/i.test(expression)) return false;
  return callInteropRisk(expression, percentileNames, ([source, position], name) => {
    // The exclusive endpoints depend on the number of numeric observations,
    // which can change when a referenced value changes type.
    if (name.endsWith('.EXC')) return true;
    if (source && !['range', 'ref', 'name'].includes(source.kind)) {
      if (
        (source.kind === 'literal' &&
          (typeof source.value === 'boolean' || typeof source.value === 'string')) ||
        (source.kind === 'call' && (source.name === 'TRUE' || source.name === 'FALSE')) ||
        mayYieldArray(source)
      )
        return true;
    }
    const literal = position?.kind === 'unary' ? position.value : position;
    if (literal?.kind !== 'literal' || typeof literal.value !== 'number')
      return position !== undefined && mayYieldArray(position);
    const value =
      position?.kind === 'unary' && position.op === '-' ? -literal.value : literal.value;
    return value < 0 || value > (name.startsWith('QUARTILE') ? 4 : 1);
  });
}
const percentileInteropMessage =
  'Spreadsheet applications may handle exclusive endpoints, logical values, text inputs, invalid positions or array expressions differently in percentile and quartile formulas.';

const dispersionNames = ['VAR.P', 'VAR.S', 'VARP', 'VAR', 'STDEV.P', 'STDEV.S', 'STDEVP', 'STDEV'];
function dispersionInteropRisk(expression: string): boolean {
  if (!/(?:VAR(?:\.[PS]|P)?|STDEV(?:\.[PS]|P)?)\s*\(/i.test(expression)) return false;
  return callInteropRisk(expression, dispersionNames, (args, name) =>
    args.some((argument) => {
      if (argument.kind === 'range' || argument.kind === 'name') return false;
      const arg = argument.kind === 'unary' ? argument.value : argument;
      if (arg.kind === 'literal') {
        if (typeof arg.value === 'string' || typeof arg.value === 'boolean') return true;
        if (!name.startsWith('STDEV') || typeof arg.value !== 'number') return false;
        const magnitude = Math.abs(arg.value);
        return (
          magnitude > Math.sqrt(Number.MAX_VALUE) ||
          (magnitude > 0 && magnitude < Math.sqrt(Number.MIN_VALUE))
        );
      }
      if (arg.kind === 'call' && (arg.name === 'TRUE' || arg.name === 'FALSE')) return true;
      return mayYieldArray(argument);
    }),
  );
}
const dispersionInteropMessage =
  'Spreadsheet applications may handle text, logical values, array expressions or extreme magnitudes differently in variance and standard deviation formulas.';

function fixedTextInteropRisk(expression: string): boolean {
  if (!/(?:FIXED|DOLLAR)\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if ((name === 'FIXED' || name === 'DOLLAR') && isStandaloneFunction(expression, start))
      return true;
  return false;
}
const fixedTextInteropMessage =
  'FIXED and DOLLAR produce US-formatted text in OpenSheet. Other spreadsheet applications may use different separators, currency symbols or rounding rules.';

function textDelimiterInteropRisk(expression: string): boolean {
  if (!/TEXT(?:BEFORE|AFTER)\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression)) {
    if ((name === 'TEXTBEFORE' || name === 'TEXTAFTER') && isStandaloneFunction(expression, start))
      return true;
  }
  return false;
}
const textDelimiterInteropMessage =
  'TEXTBEFORE and TEXTAFTER may handle empty delimiters, end matching or fallback values differently across spreadsheet applications';

function properInteropRisk(expression: string): boolean {
  if (!/PROPER\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'PROPER' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const properInteropMessage =
  'Other readers can capitalize or convert logical input differently in PROPER.';

function numberValueInteropRisk(expression: string): boolean {
  if (!/NUMBERVALUE\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'NUMBERVALUE' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const numberValueInteropMessage =
  'NUMBERVALUE defaults to a decimal point and comma grouping in OpenSheet. Other spreadsheet applications can use locale defaults and accept different numeric text.';

function days360InteropRisk(expression: string): boolean {
  if (!/DAYS360\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'DAYS360' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const days360InteropMessage =
  'DAYS360 uses OpenFormula month-end rules and the workbook date system. Other readers can differ on February, reversed dates or invalid inputs.';

function yearFractionInteropRisk(expression: string): boolean {
  if (!/YEARFRAC\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'YEARFRAC' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const yearFractionInteropMessage =
  'YEARFRAC uses OpenFormula day-count rules and the workbook date system. Other readers can differ on month-end adjustments, leap years or date text.';

function dateDifferenceInteropRisk(expression: string): boolean {
  if (!/DATEDIF\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression))
    if (name === 'DATEDIF' && isStandaloneFunction(expression, start)) return true;
  return false;
}
const dateDifferenceInteropMessage =
  'Other readers can calculate DATEDIF differently for date text, leap days or partial months and years.';

function dateValueInteropRisk(expression: string): boolean {
  if (!/DATEVALUE\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression)) {
    if (name === 'DATEVALUE' && isStandaloneFunction(expression, start)) return true;
  }
  return false;
}
const dateValueInteropMessage =
  'DATEVALUE uses ISO date text in OpenSheet. Other readers can accept locale-dependent dates or interpret date-system boundaries differently.';

function mayYieldLogicalText(node: AST): boolean {
  if (node.kind === 'literal') return typeof node.value === 'boolean';
  if (node.kind === 'binary') return ['=', '<>', '<', '>', '<=', '>='].includes(node.op);
  return node.kind !== 'unary';
}

function textJoinInteropRisk(expression: string): boolean {
  if (!/(?:CONCAT|TEXTJOIN)\s*\(/i.test(expression)) return false;
  const joins = (name: string) => name === 'CONCAT' || name === 'TEXTJOIN';
  if (
    ![...functionNames(expression)].some(
      ({ name, start }) => joins(name) && isStandaloneFunction(expression, start),
    )
  )
    return false;
  let root: AST;
  try {
    root = parseNamedFormula(expression);
  } catch {
    return true;
  }
  const pending = [root];
  while (pending.length) {
    const node = pending.pop()!;
    if (node.kind === 'call') {
      if (
        joins(node.name) &&
        node.args.some(
          (arg, index) =>
            // TEXTJOIN's ignore-empty argument controls selection and contributes no text.
            (node.name === 'CONCAT' || index !== 1) && mayYieldLogicalText(arg),
        )
      )
        return true;
      pending.push(...node.args);
    } else if (node.kind === 'binary') pending.push(node.left, node.right);
    else if (node.kind === 'unary') pending.push(node.value);
  }
  return false;
}
const textJoinInteropMessage =
  'CONCAT and TEXTJOIN may convert logical values differently across spreadsheet applications';

function countInteropRisk(expression: string): boolean {
  if (!/COUNT\s*\(/i.test(expression)) return false;
  for (const { name, start } of functionNames(expression)) {
    if (name !== 'COUNT' || !isStandaloneFunction(expression, start)) continue;
    let root: AST;
    try {
      root = parseNamedFormula(expression);
    } catch {
      // A detected COUNT may use references in syntax outside the native parser.
      return true;
    }
    const pending = [root];
    while (pending.length) {
      const node = pending.pop()!;
      if (node.kind === 'call') {
        if (
          node.name === 'COUNT' &&
          node.args.some((arg) => arg.kind === 'ref' || arg.kind === 'range' || arg.kind === 'name')
        )
          return true;
        pending.push(...node.args);
      } else if (node.kind === 'binary') pending.push(node.left, node.right);
      else if (node.kind === 'unary') pending.push(node.value);
    }
    return false;
  }
  return false;
}
const countInteropMessage =
  'COUNT may include referenced Boolean cells in some spreadsheet applications';

export const errors: Record<number, string> = {
  0: '#NULL!',
  7: '#DIV/0!',
  15: '#VALUE!',
  23: '#REF!',
  29: '#NAME?',
  36: '#NUM!',
  42: '#N/A',
  43: '#GETTING_DATA',
};
function dateSerial(value: Date | string, system: '1900' | '1904'): number {
  let local: number;
  if (value instanceof Date) {
    if (!Number.isFinite(value.getTime()))
      throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid date');
    const wall = new Date(0);
    wall.setUTCFullYear(value.getUTCFullYear(), value.getUTCMonth(), value.getUTCDate());
    wall.setUTCHours(
      value.getUTCHours(),
      value.getUTCMinutes(),
      value.getUTCSeconds(),
      value.getUTCMilliseconds(),
    );
    local = wall.getTime();
  } else {
    const match =
      typeof value === 'string' &&
      /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?(Z|[+-]\d{2}:\d{2})?)?$/.exec(
        value,
      );
    if (!match) throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid ISO date');
    const [, y, m, day, h = '0', minute = '0', second = '0', fraction = '', zone] = match;
    const year = Number(y),
      month = Number(m),
      date = Number(day),
      hours = Number(h),
      minutes = Number(minute),
      seconds = Number(second);
    const wall = new Date(0);
    wall.setUTCFullYear(year, month - 1, date);
    wall.setUTCHours(hours, minutes, seconds, Number(fraction.padEnd(3, '0')));
    if (
      month < 1 ||
      month > 12 ||
      date < 1 ||
      wall.getUTCFullYear() !== year ||
      wall.getUTCMonth() !== month - 1 ||
      wall.getUTCDate() !== date ||
      hours > 23 ||
      minutes > 59 ||
      seconds > 59
    )
      throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid ISO date');
    local = wall.getTime();
    if (zone && zone !== 'Z') {
      const offsetHours = Number(zone.slice(1, 3)),
        offsetMinutes = Number(zone.slice(4, 6));
      if (offsetHours > 23 || offsetMinutes > 59)
        throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid ISO date offset');
      local -= (zone[0] === '+' ? 1 : -1) * (offsetHours * 60 + offsetMinutes) * 60000;
    }
  }
  return serialFromUtc(local, system);
}

export type CellIssue = (
  code: string,
  feature: string,
  message: string,
  action?: Issue['action'],
  address?: string,
) => void;
export function importCell(
  c: any,
  row: number,
  col: number,
  dateSystem: '1900' | '1904',
  issue: CellIssue,
  normalize: ReturnType<typeof createPrecedenceNormalizer>,
  trustedLinkTarget?: string,
  auditParsedStyle = true,
  verifiedInlineRuns = false,
) {
  let formula = c.f ? String(c.f) : undefined;
  if (formula && formula.length > LIMITS.text)
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Formula exceeds text limit');
  if (formula && mayDifferInPowerPrecedence(formula)) {
    const normalized = normalize(formula, 'spreadsheet');
    if (normalized) {
      issue(
        'IMPORT_FORMULA_PRECEDENCE_NORMALIZED',
        'formula-precedence',
        'Formula parentheses preserve spreadsheet exponent precedence',
        'preserved',
        address(row, col),
      );
      formula = normalized;
    } else
      issue(
        'IMPORT_FORMULA_POWER_PRECEDENCE',
        'formula-precedence',
        'Exponentiation and negation may calculate differently in OpenSheet',
        'approximated',
        address(row, col),
      );
  }
  let readOnly = false;
  let value: Scalar;
  switch (c.t) {
    case 'n':
      if (c.v === undefined && c.f) {
        value = { type: 'blank' };
        break;
      }
      if (typeof c.v !== 'number' || !Number.isFinite(c.v))
        throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid numeric cell');
      value = { type: 'number', value: c.v };
      break;
    case 'b':
      if (c.v === undefined && c.f) {
        value = { type: 'blank' };
        break;
      }
      if (typeof c.v !== 'boolean')
        throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid boolean cell');
      value = { type: 'boolean', value: c.v };
      break;
    case 'e':
      if (c.v === undefined && c.f) {
        value = { type: 'blank' };
        break;
      }
      if (!Number.isSafeInteger(c.v))
        throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid error cell');
      if (!Object.hasOwn(errors, c.v))
        issue(
          'ERROR_CODE_APPROXIMATED',
          'error',
          'Unknown spreadsheet error converted to #VALUE!',
          'approximated',
          address(row, col),
        );
      value = { type: 'error', code: Object.hasOwn(errors, c.v) ? errors[c.v] : '#VALUE!' };
      break;
    case 'd':
      if (c.v === undefined && c.f) {
        value = { type: 'blank' };
        break;
      }
      value = { type: 'number', value: dateSerial(c.v, dateSystem) };
      issue(
        'DATE_NORMALIZED',
        'date',
        'Date converted to spreadsheet serial',
        'approximated',
        address(row, col),
      );
      break;
    case 'z':
      value = { type: 'blank' };
      break;
    default:
      value = c.v === undefined ? { type: 'blank' } : { type: 'string', value: String(c.v) };
  }
  const record: CellRecord = {
    rowId: row,
    columnId: col,
    input: formula ? { type: 'formula', expression: formula } : value,
  };
  if (formula && hasBracketedReference(formula))
    issue(
      'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
      'formula-reference',
      'External workbook and structured table references are not evaluated',
      'dropped',
      address(row, col),
    );
  if (formula && lookupInteropRisk(formula))
    issue(
      'XLSX_LOOKUP_IMPORT_INTEROP',
      'lookup-semantics',
      lookupInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && sumProductInteropRisk(formula))
    issue(
      'XLSX_SUMPRODUCT_IMPORT_INTEROP',
      'array-expressions',
      sumProductInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && combinaInteropRisk(formula))
    issue(
      'XLSX_COMBINA_IMPORT_INTEROP',
      'combinations-with-repetition',
      combinaInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && typeInteropRisk(formula))
    issue(
      'XLSX_TYPE_IMPORT_INTEROP',
      'scalar-type-semantics',
      typeInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && switchInteropRisk(formula))
    issue(
      'XLSX_SWITCH_IMPORT_INTEROP',
      'switch-semantics',
      switchInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && chooseInteropRisk(formula))
    issue(
      'XLSX_CHOOSE_IMPORT_INTEROP',
      'scalar-choice-semantics',
      chooseInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && addressInteropRisk(formula))
    issue(
      'XLSX_ADDRESS_IMPORT_INTEROP',
      'address-text-semantics',
      addressInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && rankInteropRisk(formula))
    issue(
      'XLSX_RANK_IMPORT_INTEROP',
      'numeric-ranking-semantics',
      rankInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && orderStatisticInteropRisk(formula))
    issue(
      'XLSX_ORDER_STATISTIC_IMPORT_INTEROP',
      'order-statistic-semantics',
      orderStatisticInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && percentileInteropRisk(formula))
    issue(
      'XLSX_PERCENTILE_IMPORT_INTEROP',
      'percentile-and-quartile-semantics',
      percentileInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && dispersionInteropRisk(formula))
    issue(
      'XLSX_DISPERSION_IMPORT_INTEROP',
      'statistical-dispersion-semantics',
      dispersionInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && fixedTextInteropRisk(formula))
    issue(
      'XLSX_FIXED_TEXT_IMPORT_INTEROP',
      'fixed-decimal-text-semantics',
      fixedTextInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && textDelimiterInteropRisk(formula))
    issue(
      'XLSX_TEXT_DELIMITER_IMPORT_INTEROP',
      'text-delimiter-semantics',
      textDelimiterInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && textJoinInteropRisk(formula))
    issue(
      'XLSX_TEXT_JOIN_IMPORT_INTEROP',
      'text-join-semantics',
      textJoinInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && properInteropRisk(formula))
    issue(
      'XLSX_PROPER_IMPORT_INTEROP',
      'text-case-semantics',
      properInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && numberValueInteropRisk(formula))
    issue(
      'XLSX_NUMBERVALUE_IMPORT_INTEROP',
      'numeric-text-semantics',
      numberValueInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && days360InteropRisk(formula))
    issue(
      'XLSX_DAYS360_IMPORT_INTEROP',
      'day-count-semantics',
      days360InteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && yearFractionInteropRisk(formula))
    issue(
      'XLSX_YEARFRAC_IMPORT_INTEROP',
      'day-count-semantics',
      yearFractionInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && dateDifferenceInteropRisk(formula))
    issue(
      'XLSX_DATEDIF_IMPORT_INTEROP',
      'day-count-semantics',
      dateDifferenceInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && dateValueInteropRisk(formula))
    issue(
      'XLSX_DATEVALUE_IMPORT_INTEROP',
      'date-text-semantics',
      dateValueInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula && countInteropRisk(formula))
    issue(
      'XLSX_COUNT_IMPORT_INTEROP',
      'count-semantics',
      countInteropMessage,
      'approximated',
      address(row, col),
    );
  if (formula) {
    const name = unsupportedFunction(formula);
    if (name)
      issue(
        'UNSUPPORTED_FORMULA_FUNCTION',
        'formula-function',
        'Formula uses a function that OpenSheet does not support',
        'dropped',
        address(row, col),
      );
  }
  // SheetJS uses a stub with a synthetic zero for formulas lacking a cached value.
  if (c.f && c.t !== 'z' && c.v !== undefined) record.cached = value;
  if (c.z) {
    record.numberFormat = String(c.z);
    if ((c.t === 'n' || c.t === 'd' || c.f) && !isSupportedNumberFormat(record.numberFormat))
      issue(
        'NUMBER_FORMAT_APPROXIMATED',
        'number-format',
        'Number format is retained but may display approximately',
        'approximated',
        address(row, col),
      );
  } else if (c.t === 'd') record.numberFormat = 'yyyy-mm-dd';
  if (c.l?.Target) {
    const target = trustedLinkTarget ?? c.l.Target;
    if (isSafeLinkTarget(target)) {
      record.link = {
        target,
        ...(c.l.Tooltip !== undefined ? { tooltip: String(c.l.Tooltip) } : {}),
      };
      if (trustedLinkTarget === undefined && /[^\x00-\x7f]/.test(target))
        issue(
          'XLSX_LINK_URL_IMPORT_UNCERTAIN',
          'link',
          'A non-ASCII hyperlink target may have been decoded incorrectly; verify its destination',
          'approximated',
          address(row, col),
        );
    } else
      issue(
        'UNSAFE_LINK',
        'link',
        'Unsafe or malformed hyperlink omitted',
        'dropped',
        address(row, col),
      );
  }
  if (Array.isArray(c.c)) record.note = c.c.map((x: any) => String(x.t ?? '')).join('\n');
  // SheetJS exposes the default no-fill style even on unstyled XLSX cells.
  if (
    auditParsedStyle &&
    c.s &&
    Object.keys(c.s).some((key) => key !== 'patternType' || c.s.patternType !== 'none')
  )
    issue(
      'STYLE_NOT_IMPORTED',
      'style',
      'Base cell styles are not imported',
      'dropped',
      address(row, col),
    );
  if (verifiedInlineRuns || hasRichText(c.r, c.h))
    issue(
      'RICH_TEXT_FLATTENED',
      'rich-text',
      'Rich text flattened to plain text',
      'approximated',
      address(row, col),
    );
  if (c.F || c.D) {
    issue(
      'ARRAY_FORMULA',
      'array-formula',
      'Array formula workbook is read-only in this release',
      'blocked',
    );
    readOnly = true;
  }
  return { record, readOnly };
}

export function exportCell(
  c: CellRecord,
  styles: Record<string, CellStyle>,
  r: CompatibilityReport,
  id: string,
  row: number,
  col: number,
  normalize: ReturnType<typeof createPrecedenceNormalizer>,
  deferVisualStyle = false,
): Record<string, any> {
  const x: Record<string, any> = {};
  const v = c.input;
  if (v.type === 'formula') {
    const risky = mayDifferInPowerPrecedence(v.expression);
    const normalized = risky ? normalize(v.expression, 'native') : undefined;
    x.f = toXlsxFormula(normalized ?? v.expression);
    x.t = 'n';
    if (lookupInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_LOOKUP_EXPORT_INTEROP',
        feature: 'lookup-semantics',
        message: lookupInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (sumProductInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_SUMPRODUCT_EXPORT_INTEROP',
        feature: 'array-expressions',
        message: sumProductInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (combinaInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_COMBINA_EXPORT_INTEROP',
        feature: 'combinations-with-repetition',
        message: combinaInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (typeInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_TYPE_EXPORT_INTEROP',
        feature: 'scalar-type-semantics',
        message: typeInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (switchInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_SWITCH_EXPORT_INTEROP',
        feature: 'switch-semantics',
        message: switchInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (chooseInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_CHOOSE_EXPORT_INTEROP',
        feature: 'scalar-choice-semantics',
        message: chooseInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (addressInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_ADDRESS_EXPORT_INTEROP',
        feature: 'address-text-semantics',
        message: addressInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (rankInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_RANK_EXPORT_INTEROP',
        feature: 'numeric-ranking-semantics',
        message: rankInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (orderStatisticInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_ORDER_STATISTIC_EXPORT_INTEROP',
        feature: 'order-statistic-semantics',
        message: orderStatisticInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (percentileInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_PERCENTILE_EXPORT_INTEROP',
        feature: 'percentile-and-quartile-semantics',
        message: percentileInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (dispersionInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_DISPERSION_EXPORT_INTEROP',
        feature: 'statistical-dispersion-semantics',
        message: dispersionInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (fixedTextInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_FIXED_TEXT_EXPORT_INTEROP',
        feature: 'fixed-decimal-text-semantics',
        message: fixedTextInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (textDelimiterInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_TEXT_DELIMITER_EXPORT_INTEROP',
        feature: 'text-delimiter-semantics',
        message: textDelimiterInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (textJoinInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_TEXT_JOIN_EXPORT_INTEROP',
        feature: 'text-join-semantics',
        message: textJoinInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (properInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_PROPER_EXPORT_INTEROP',
        feature: 'text-case-semantics',
        message: properInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (numberValueInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_NUMBERVALUE_EXPORT_INTEROP',
        feature: 'numeric-text-semantics',
        message:
          'XLSX export writes omitted NUMBERVALUE separators explicitly when possible. Other spreadsheet applications may still parse numeric text differently.',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (days360InteropRisk(v.expression))
      add(r, {
        code: 'XLSX_DAYS360_EXPORT_INTEROP',
        feature: 'day-count-semantics',
        message: days360InteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (yearFractionInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_YEARFRAC_EXPORT_INTEROP',
        feature: 'day-count-semantics',
        message: yearFractionInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (dateDifferenceInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_DATEDIF_EXPORT_INTEROP',
        feature: 'day-count-semantics',
        message: dateDifferenceInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (dateValueInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_DATEVALUE_EXPORT_INTEROP',
        feature: 'date-text-semantics',
        message: dateValueInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (countInteropRisk(v.expression))
      add(r, {
        code: 'XLSX_COUNT_EXPORT_INTEROP',
        feature: 'count-semantics',
        message: countInteropMessage,
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (x.f.length >= 8192)
      add(r, {
        code: 'XLSX_FORMULA_LENGTH_INTEROP',
        feature: 'formula',
        message:
          'Formulas of 8,192 or more UTF-16 code units (excluding the leading equals sign) may fail in some spreadsheet applications',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (risky)
      add(r, {
        code: normalized
          ? 'EXPORT_FORMULA_PRECEDENCE_NORMALIZED'
          : 'EXPORT_FORMULA_POWER_PRECEDENCE',
        feature: 'formula-precedence',
        message: normalized
          ? 'Formula parentheses preserve OpenSheet exponent precedence'
          : 'Exponentiation and negation may calculate differently in the target application',
        action: normalized ? 'preserved' : 'approximated',
        severity: normalized ? 'info' : 'warning',
        sheetId: id,
        address: address(row, col),
      });
    add(r, {
      code: 'RECALC_REQUIRED',
      feature: 'formula',
      message: 'Formula result requires recalculation in the target application',
      action: 'approximated',
      severity: 'warning',
      sheetId: id,
      address: address(row, col),
    });
  } else if (v.type === 'blank') x.t = 'z';
  else if (v.type === 'error') {
    x.t = 'e';
    const mapped = Object.entries(errors).find(([, name]) => name === v.code);
    if (!mapped)
      add(r, {
        code: 'ERROR_CODE_APPROXIMATED',
        feature: 'error',
        message: 'Unsupported spreadsheet error converted to #VALUE!',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    x.v = Number(mapped?.[0] ?? 15);
  } else {
    x.t = v.type === 'number' ? 'n' : v.type === 'boolean' ? 'b' : 's';
    x.v = v.value;
    if (v.type === 'boolean')
      add(r, {
        code: 'BOOLEAN_LITERAL_INTEROP',
        feature: 'boolean-input',
        message: 'LibreOffice may save literal booleans as TRUE() or FALSE() formulas',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    if (v.type === 'string' && v.value.length > XLSX_CELL_TEXT_LIMIT)
      add(r, {
        code: 'XLSX_TEXT_LENGTH_BLOCKED',
        feature: 'text',
        message: 'XLSX text cells must not exceed 32,767 UTF-16 code units',
        action: 'blocked',
        severity: 'error',
        sheetId: id,
        address: address(row, col),
      });
    if (v.type === 'string' && v.value === '')
      add(r, {
        code: 'EMPTY_TEXT_INTEROP',
        feature: 'empty-text',
        message: 'Empty text may be lost when another spreadsheet application saves the file',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
  }
  if (c.numberFormat) x.z = c.numberFormat;
  if (c.link && isSafeLinkTarget(c.link.target)) {
    let target = c.link.target;
    if (/[^\x00-\x7f]/.test(target)) {
      // The pinned SheetJS reader decodes non-ASCII relationship targets as
      // bytes. URL canonicalization yields the same browser destination in ASCII.
      const normalized = new URL(target).href;
      if (normalized.length <= 4096) {
        target = normalized;
        add(r, {
          code: 'XLSX_LINK_URL_NORMALIZED',
          feature: 'link',
          message:
            'Unicode link targets are normalized to URL-encoded ASCII for XLSX; their text form changes',
          action: 'approximated',
          severity: 'warning',
          sheetId: id,
          address: address(row, col),
        });
      } else {
        add(r, {
          code: 'XLSX_LINK_URL_UNSAFE_LENGTH',
          feature: 'link',
          message:
            'Unicode link target cannot be normalized within the supported length and may be corrupted on import',
          action: 'approximated',
          severity: 'warning',
          sheetId: id,
          address: address(row, col),
        });
      }
    }
    x.l = { Target: target, Tooltip: c.link.tooltip };
    // SheetJS otherwise omits a blank cell before collecting its hyperlink.
    // Explicit General emits a blank cell without converting it to empty text.
    if (v.type === 'blank') {
      if (x.z === undefined) x.z = 'General';
      add(r, {
        code: 'BLANK_LINK_INTEROP',
        feature: 'link',
        message:
          'Hyperlinks on blank cells may be lost when another spreadsheet application saves the file; some readers may expose the target as the cell value',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    }
    if (c.link.tooltip === '')
      add(r, {
        code: 'EMPTY_LINK_TOOLTIP_DROPPED',
        feature: 'link',
        message: 'An explicitly empty link tooltip is omitted by the XLSX writer',
        action: 'dropped',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
    else if (c.link.tooltip !== undefined)
      add(r, {
        code: 'LINK_TOOLTIP_INTEROP',
        feature: 'link',
        message: 'Link tooltips may be removed when another spreadsheet application saves the file',
        action: 'approximated',
        severity: 'warning',
        sheetId: id,
        address: address(row, col),
      });
  }
  if (c.note !== undefined) x.c = [{ a: 'OpenSheet', t: c.note }];
  if (c.styleId) {
    const style = styles[c.styleId];
    if (style.numberFormat && c.numberFormat === undefined) x.z = style.numberFormat;
    if (!deferVisualStyle && Object.keys(style).some((k) => k !== 'numberFormat'))
      add(r, {
        code: 'STYLE_NOT_EXPORTED',
        feature: 'style',
        message:
          'SheetJS CE export does not guarantee visual styles; use OpenSheet JSON to preserve styles',
        action: 'dropped',
        severity: 'warning',
        sheetId: id,
      });
  }
  if (
    hasXlsxEscapeText(x.v) ||
    hasXlsxEscapeText(x.f) ||
    hasXlsxEscapeText(x.z) ||
    hasXlsxEscapeText(c.note) ||
    hasXlsxEscapeText(c.link?.target)
  )
    add(r, {
      code: 'XLSX_ESCAPE_TEXT_INTEROP',
      feature: 'text',
      message:
        'Literal _xHHHH_ sequences may change when this XLSX is read, including in formulas, notes or link targets',
      action: 'approximated',
      severity: 'warning',
      sheetId: id,
      address: address(row, col),
    });
  if (
    hasXlsxUnpairedSurrogate(x.v) ||
    hasXlsxUnpairedSurrogate(x.f) ||
    hasXlsxUnpairedSurrogate(x.z) ||
    hasXlsxUnpairedSurrogate(c.note) ||
    hasXlsxUnpairedSurrogate(c.link?.target) ||
    hasXlsxUnpairedSurrogate(c.link?.tooltip)
  )
    add(r, {
      code: 'XLSX_UNPAIRED_SURROGATE_TEXT',
      feature: 'text',
      message: 'Unpaired UTF-16 surrogates may be replaced when written to XLSX',
      action: 'approximated',
      severity: 'warning',
      sheetId: id,
      address: address(row, col),
    });
  if (
    hasXlsxControlText(x.v) ||
    hasXlsxControlText(x.f) ||
    hasXlsxControlText(x.z) ||
    hasXlsxControlText(c.note) ||
    hasXlsxControlText(c.link?.target) ||
    hasXlsxControlText(c.link?.tooltip)
  )
    add(r, {
      code: 'XLSX_CONTROL_TEXT_INTEROP',
      feature: 'text',
      message:
        'Some spreadsheet applications may display control characters as escape sequences or replace Unicode noncharacters',
      action: 'approximated',
      severity: 'warning',
      sheetId: id,
      address: address(row, col),
    });
  return x;
}
