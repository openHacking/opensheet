import { checked, number, truth } from './coercion.js';
import { columnIndex, columnName } from './address.js';
import { wildcardTokens } from './criteria.js';
import { fail, FormulaError } from './errors.js';
import { fixedDecimalParts } from './numeric.js';
import { FORMULA_COLUMNS, FORMULA_ROWS } from './reference-bounds.js';
import type { AST, FormulaValue } from './types.js';

export const FORMULA_TEXT_LIMIT = 32767;
export function formulaText(value: FormulaValue): string {
  checked(value);
  return value === null
    ? ''
    : typeof value === 'boolean'
      ? value
        ? 'TRUE'
        : 'FALSE'
      : String(value);
}

export function parseNumberText(values: FormulaValue[], work: { remaining: number }): number {
  const [input, decimalInput = null, groupInput = null] = values;
  const decimalText = decimalInput === null ? '.' : formulaText(decimalInput);
  const groupText = groupInput === null ? ',' : formulaText(groupInput);
  for (const text of [decimalText, groupText]) {
    work.remaining -= text.length;
    if (text.length > FORMULA_TEXT_LIMIT || work.remaining < 0) fail('#LIMIT!');
  }
  const firstCharacter = (text: string) => String.fromCodePoint(text.codePointAt(0) ?? 0);
  const decimal = firstCharacter(decimalText);
  const group = firstCharacter(groupText);
  if (!decimalText || decimal === group || /[0-9eE+%\-\s]/.test(decimal)) fail();
  if (groupText && /[0-9eE+%\-]/.test(group)) fail();
  if (typeof input === 'number') return input;

  const raw = formulaText(input);
  work.remaining -= raw.length;
  if (raw.length > FORMULA_TEXT_LIMIT || work.remaining < 0) fail('#LIMIT!');
  const text = raw.replaceAll(' ', '');
  if (!text) return 0;
  const percentageStart = text.search(/%/);
  const numberText = percentageStart < 0 ? text : text.slice(0, percentageStart);
  const percent = percentageStart < 0 ? '' : text.slice(percentageStart);
  if (/[^%]/.test(percent)) fail();

  const [mantissa, exponent = '0', extraExponent] = numberText.split(/[eE]/);
  const [whole, fraction, extraDecimal] = mantissa.split(decimal);
  if (extraExponent !== undefined || extraDecimal !== undefined || !/^[+-]?\d+$/.test(exponent))
    fail();
  const integer = groupText ? whole.replaceAll(group, '') : whole;
  if (!/^[+-]?\d*$/.test(integer) || (fraction !== undefined && !/^\d*$/.test(fraction))) fail();
  if (!/\d/.test(integer) && !fraction) fail();
  // Apply percent scaling before conversion so a large intermediate does not overflow.
  const power = Math.max(-100_000, Math.min(100_000, Number(exponent))) - 2 * percent.length;
  const result = Number(`${integer}.${fraction ?? ''}e${power}`);
  if (!Number.isFinite(result)) fail('#NUM!');
  return result || 0;
}

const bounded = (value: string) => (value.length <= FORMULA_TEXT_LIMIT ? value : fail());
function addressAxis(index: number, limit: number, relative: boolean) {
  if (relative ? Math.abs(index) >= limit : index < 1 || index > limit) fail();
  return relative ? (index === 0 ? '' : `[${index}]`) : String(index);
}

function addressQualifier(sheet: string) {
  if (!sheet) return '';
  if (sheet.length > FORMULA_TEXT_LIMIT) fail();
  const a1 = /^([A-Z]{1,3})([1-9]\d{0,6})$/i.exec(sheet);
  const looksLikeA1 = a1 && columnIndex(a1[1]) < FORMULA_COLUMNS && Number(a1[2]) <= FORMULA_ROWS;
  const looksLikeR1C1 = /^(?:R|C|R\d*C\d*)$/i.test(sheet);
  // The tokenizer would split a cell-shaped prefix from the rest of an unquoted name.
  const splitsAtA1Prefix = /^[A-Za-z]+[1-9]\d*\D/.test(sheet);
  return !looksLikeA1 &&
    !looksLikeR1C1 &&
    !splitsAtA1Prefix &&
    /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet)
    ? `${sheet}!`
    : `'${sheet.replace(/'/g, "''")}'!`;
}

function addressText(values: FormulaValue[]): string {
  const [rowInput, columnInput, modeInput = null, styleInput = null, sheetInput = null] = values;
  const row = Math.trunc(number(rowInput));
  const column = Math.trunc(number(columnInput));
  const mode = modeInput === null ? 1 : Math.trunc(number(modeInput));
  if (mode < 1 || mode > 4) fail();
  const absoluteRow = mode <= 2;
  const absoluteColumn = mode % 2 === 1;
  let address: string;
  if (styleInput === null || truth(styleInput)) {
    if (row < 1 || row > FORMULA_ROWS || column < 1 || column > FORMULA_COLUMNS) fail();
    address = `${absoluteColumn ? '$' : ''}${columnName(column - 1)}${absoluteRow ? '$' : ''}${row}`;
  } else {
    address = `R${addressAxis(row, FORMULA_ROWS, !absoluteRow)}C${addressAxis(column, FORMULA_COLUMNS, !absoluteColumn)}`;
  }
  return bounded(addressQualifier(formulaText(sheetInput)) + address);
}

function length(value: string) {
  let count = 0;
  for (const _point of value) count++;
  return count;
}
function advance(value: string, offset: number, count: number) {
  while (offset < value.length && count > 0) {
    offset += value.codePointAt(offset)! > 0xffff ? 2 : 1;
    count--;
  }
  return offset;
}
function slice(value: string, start: number, count: number) {
  if (!count) return '';
  const begin = advance(value, 0, start);
  return bounded(value.slice(begin, advance(value, begin, count)));
}
const characters = (value: FormulaValue) => {
  const count = number(value);
  if (count < 0) fail();
  return Math.trunc(count);
};

function substitute(value: string, values: FormulaValue[]): string {
  const oldText = formulaText(values[1]);
  const newText = formulaText(values[2]);
  const instance = values.length === 4 ? Math.trunc(number(values[3])) : undefined;
  if (instance !== undefined && instance < 1) fail();
  if (!oldText) return bounded(value);

  // Count literal, non-overlapping matches before allocating any expanded result.
  let count = 0;
  const growth = newText.length - oldText.length;
  for (
    let match = value.indexOf(oldText);
    match !== -1;
    match = value.indexOf(oldText, match + oldText.length)
  ) {
    count++;
    if (count === instance) {
      if (value.length + growth > FORMULA_TEXT_LIMIT) fail();
      return value.slice(0, match) + newText + value.slice(match + oldText.length);
    }
    if (instance === undefined && growth > 0 && value.length + count * growth > FORMULA_TEXT_LIMIT)
      fail();
  }
  if (instance !== undefined || !count) return bounded(value);
  if (value.length + count * growth > FORMULA_TEXT_LIMIT) fail();
  return value.replaceAll(oldText, () => newText);
}

/** Find the first matching prefix at or after a source code-point position. */
export function findText(
  values: FormulaValue[],
  insensitive: boolean,
  work: { remaining: number },
) {
  const needle = formulaText(values[0]);
  const haystack = formulaText(values[1]);
  const start = values.length > 2 ? Math.trunc(number(values[2])) - 1 : 0;
  if (start < 0) fail();
  work.remaining -= needle.length + haystack.length;
  if (
    needle.length > FORMULA_TEXT_LIMIT ||
    haystack.length > FORMULA_TEXT_LIMIT ||
    work.remaining < 0
  )
    fail('#LIMIT!');
  // Fold code points individually so case expansion cannot shift source positions or widen '?'.
  const text = Array.from(haystack, (point) => (insensitive ? point.toLowerCase() : point));
  const tokens = insensitive
    ? wildcardTokens(needle).map((token) =>
        token.kind === 'literal' ? { ...token, value: token.value.toLowerCase() } : token,
      )
    : Array.from(needle, (point) => ({ kind: 'literal' as const, value: point }));
  if (start >= text.length) fail();
  const minimum = tokens.reduce((count, token) => count + Number(token.kind !== 'star'), 0);
  const last = Math.min(text.length - minimum, text.length - 1);
  for (let position = start; position <= last; position++) {
    let cursor = position,
      tokenIndex = 0,
      star = -1,
      retry = position;
    while (tokenIndex < tokens.length) {
      if (--work.remaining < 0) fail('#LIMIT!');
      const token = tokens[tokenIndex];
      if (token.kind === 'star') {
        star = tokenIndex++;
        retry = cursor;
      } else if (cursor < text.length && (token.kind === 'one' || token.value === text[cursor])) {
        cursor++;
        tokenIndex++;
      } else if (star >= 0 && retry < text.length) {
        cursor = ++retry;
        tokenIndex = star + 1;
      } else break;
    }
    if (tokenIndex === tokens.length) return position + 1;
    // A leading star already tried the remaining positions during backtracking.
    if (tokens[0]?.kind === 'star') break;
  }
  return fail();
}

function delimiterEnd(
  text: string[],
  pattern: string[],
  instance: number,
  matchEnd: boolean,
  work: { remaining: number },
): number {
  // Prefix links bound comparisons on repeated prefixes in either direction.
  const prefix = new Uint32Array(pattern.length);
  const next = (matched: number, point: string) => {
    while (true) {
      if (--work.remaining < 0) fail('#LIMIT!');
      if (point === pattern[matched]) return matched + 1;
      if (!matched) return 0;
      matched = prefix[matched - 1];
    }
  };
  for (let i = 1; i < pattern.length; i++) prefix[i] = next(prefix[i - 1], pattern[i]);
  let matched = 0;
  for (let i = 0; i < text.length; i++) {
    matched = next(matched, text[i]);
    if (matched !== pattern.length) continue;
    if (--instance === 0) return i;
    matched = 0;
  }
  return matchEnd && instance === 1 ? text.length : -1;
}

export function* extractText(
  name: string,
  args: AST[],
  work: { remaining: number },
): Generator<AST, FormulaValue, FormulaValue> {
  const text = formulaText(yield args[0]);
  const delimiter = formulaText(yield args[1]);
  const occurrence = args[2] ? yield args[2] : null;
  const instance = occurrence === null ? 1 : Math.trunc(number(occurrence));
  const matchMode = args[3] ? number(yield args[3]) : 0;
  const matchEnd = args[4] ? number(yield args[4]) : 0;
  if (instance === 0 || ![0, 1].includes(matchMode) || ![0, 1].includes(matchEnd)) return fail();
  work.remaining -= text.length + delimiter.length;
  if (
    text.length > FORMULA_TEXT_LIMIT ||
    delimiter.length > FORMULA_TEXT_LIMIT ||
    work.remaining < 0
  )
    return fail('#LIMIT!');
  if (!text) return '';
  const reverse = instance < 0;
  const before = name === 'TEXTBEFORE';
  if (!delimiter) return before === reverse ? text : '';

  const fold = (point: string) => (matchMode ? point.toLowerCase() : point);
  const points = Array.from(text, fold);
  if (Math.abs(instance) > points.length) return fail();
  const pattern = Array.from(delimiter, fold);
  if (reverse) {
    points.reverse();
    pattern.reverse();
  }
  const end = delimiterEnd(points, pattern, Math.abs(instance), matchEnd === 1, work);
  if (end === points.length) return before === reverse ? '' : text;
  if (end >= 0) {
    const index = reverse ? points.length - 1 - end : end - pattern.length + 1;
    const start = advance(text, 0, index);
    return before ? text.slice(0, start) : text.slice(advance(text, start, pattern.length));
  }
  if (!args[5]) return fail('#N/A');
  const fallback = yield args[5];
  return typeof fallback === 'string' ? bounded(fallback) : fallback;
}

function fixedText(values: FormulaValue[], currency: boolean): string {
  const [input, decimals = 2, noCommas = false] = values;
  const { integer, fraction, negative } = fixedDecimalParts(number(input), number(decimals));
  const whole = truth(noCommas) ? integer : integer.replace(/\B(?=(\d{3})+$)/g, ',');
  const amount = fraction ? `${whole}.${fraction}` : whole;
  if (currency) return negative ? `($${amount})` : `$${amount}`;
  return negative ? `-${amount}` : amount;
}

export function evaluateText(name: string, values: FormulaValue[]): FormulaValue | undefined {
  if (name === 'ADDRESS') return addressText(values);
  if (name === 'FIXED' || name === 'DOLLAR') return fixedText(values, name === 'DOLLAR');
  if (name === 'T') return typeof values[0] === 'string' ? bounded(values[0]) : '';
  if (name === 'UNICHAR') {
    const point = Math.trunc(number(values[0]));
    if (point < 1 || point > 0x10ffff) fail();
    if (point >= 0xd800 && point <= 0xdfff) fail('#N/A');
    return String.fromCodePoint(point);
  }
  if (
    ![
      'LEFT',
      'RIGHT',
      'MID',
      'LEN',
      'TRIM',
      'UPPER',
      'LOWER',
      'PROPER',
      'EXACT',
      'UNICODE',
      'CLEAN',
      'SUBSTITUTE',
      'REPLACE',
      'REPT',
    ].includes(name)
  )
    return undefined;
  const value = formulaText(values[0]);
  if (name === 'EXACT') return value === formulaText(values[1]);
  if (name === 'UNICODE') {
    if (!value || /[\uD800-\uDFFF]/u.test(value)) fail();
    return value.codePointAt(0)!;
  }
  if (name === 'LEN') return length(value);
  if (name === 'TRIM') return bounded(value.replace(/ +/g, ' ').replace(/^ | $/g, ''));
  if (name === 'UPPER') return bounded(value.toUpperCase());
  if (name === 'LOWER') return bounded(value.toLowerCase());
  if (name === 'PROPER') {
    return bounded(
      bounded(value).replace(/(\p{L})[\p{L}\p{M}]*/gu, (word, initial: string) => {
        // Lowercase the word together to retain context-sensitive mappings such as final sigma.
        return initial.toUpperCase() + word.toLowerCase().slice(initial.toLowerCase().length);
      }),
    );
  }
  if (name === 'CLEAN') return bounded(value.replace(/[\x00-\x1f]/g, ''));
  if (name === 'SUBSTITUTE') return substitute(value, values);
  if (name === 'REPT') {
    const count = characters(values[1]);
    if (value.length * count > FORMULA_TEXT_LIMIT) fail();
    return value ? value.repeat(count) : '';
  }
  if (name === 'REPLACE') {
    const start = number(values[1]);
    if (start < 1) fail();
    const begin = advance(value, 0, Math.trunc(start) - 1);
    const end = advance(value, begin, characters(values[2]));
    const replacement = formulaText(values[3]);
    if (value.length - (end - begin) + replacement.length > FORMULA_TEXT_LIMIT) fail();
    return value.slice(0, begin) + replacement + value.slice(end);
  }
  if (name === 'MID') {
    const start = number(values[1]);
    if (start < 1) fail();
    return slice(value, Math.trunc(start) - 1, characters(values[2]));
  }
  const count = values.length > 1 ? characters(values[1]) : 1;
  return slice(value, name === 'LEFT' ? 0 : Math.max(0, length(value) - count), count);
}

/** Streaming text aggregation with bounded output, shared by both evaluator paths. */
export class TextJoin {
  private value = '';
  private hasValue = false;
  private size = 0;
  private delimiter = '';
  private ignoreEmpty = false;
  private error?: { error: string };
  constructor(delimiter: FormulaValue = '', ignoreEmpty: FormulaValue = false) {
    const internal = [delimiter, ignoreEmpty].find(
      (value) => value && typeof value === 'object' && ['#LIMIT!', '#CYCLE!'].includes(value.error),
    );
    if (internal && typeof internal === 'object') {
      this.error = internal;
      return;
    }
    try {
      this.delimiter = formulaText(delimiter);
      this.ignoreEmpty = truth(ignoreEmpty);
    } catch (error) {
      if (!(error instanceof FormulaError)) throw error;
      this.error = { error: error.code };
    }
  }
  add(value: FormulaValue, _referenced = false) {
    // Internal failures must not be hidden by an earlier ordinary error.
    if (value && typeof value === 'object' && ['#LIMIT!', '#CYCLE!'].includes(value.error)) {
      if (!this.error || !['#LIMIT!', '#CYCLE!'].includes(this.error.error)) this.error = value;
      this.value = '';
      return;
    }
    if (this.error) return;
    try {
      const text = formulaText(value);
      if (this.ignoreEmpty && !text) return;
      const size = this.size + text.length + (this.hasValue ? this.delimiter.length : 0);
      if (size > FORMULA_TEXT_LIMIT) fail();
      if (this.hasValue && this.delimiter) this.value += this.delimiter;
      if (text) this.value += text;
      this.hasValue = true;
      this.size = size;
    } catch (error) {
      if (!(error instanceof FormulaError)) throw error;
      this.error = { error: error.code };
      this.value = '';
    }
  }
  result(): FormulaValue {
    return this.error ?? this.value;
  }
}
