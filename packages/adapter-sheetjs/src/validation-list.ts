import { parseAddress, LIMITS, type Rect, type ValidationEntry } from '@opensheetjs/core';
import {
  hasXlsxControlText,
  hasXlsxEscapeText,
  hasXlsxUnpairedSurrogate,
  XLSX_CELL_TEXT_LIMIT,
} from './cells.js';

export type ListRule = Extract<ValidationEntry['rule'], { kind: 'list' }>;
export type ListValue = ListRule['values'][number];

function inlineChoice(value: ListValue): value is string {
  return (
    typeof value === 'string' &&
    value.length > 0 &&
    value === value.trim() &&
    !/[,;\u0000-\u001f\u007f\u2028\u2029\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value) &&
    !hasXlsxEscapeText(value)
  );
}

export function inlineListFormula(values: ListRule['values']) {
  if (!values.length || !values.every(inlineChoice)) return;
  const choices = values.map((value) => value.replaceAll('"', '""')).join(',');
  if (choices.length > 255) return;
  return `"${choices.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')}"`;
}

/** Parse decoded formula text without evaluating formulas or interpreting option types. */
export function parseInlineList(formula: string) {
  const wrapped = /^"((?:[^"]|"")*)"$/u.exec(formula);
  if (!wrapped || wrapped[1].length > 255) return;
  const choices = wrapped[1].split(',').map((choice) => choice.replaceAll('""', '"'));
  if (choices.every(inlineChoice)) return choices;
}

/** Verify a fixed vector, optionally qualified with an internal worksheet name. */
export function listSourceRange(formula: string): { sheet?: string; range: Rect } | undefined {
  const ref =
    /^=?(?:(?:'((?:[^']|'')+)'|([\w.]+))!)?(\$[A-Z]{1,3}\$[1-9]\d{0,6})(?::(\$[A-Z]{1,3}\$[1-9]\d{0,6}))?$/i.exec(
      formula,
    );
  if (!ref) return;
  const sheet = ref[1]?.replaceAll("''", "'") ?? ref[2];
  if (sheet && (sheet.length > 31 || /[\[\]:]/.test(sheet))) return;
  const first = parseAddress(ref[3]);
  const last = parseAddress(ref[4] ?? ref[3]);
  if (
    last.row < first.row ||
    last.column < first.column ||
    last.row >= LIMITS.rows ||
    last.column >= LIMITS.columns ||
    (last.row !== first.row && last.column !== first.column) ||
    last.row - first.row + last.column - first.column >= 1000
  )
    return;
  return {
    sheet,
    range: {
      startRow: first.row,
      endRow: last.row + 1,
      startColumn: first.column,
      endColumn: last.column + 1,
    },
  };
}

export function canWriteRangeChoice(value: ListValue) {
  return typeof value === 'string'
    ? value.length > 0 &&
        value.length <= XLSX_CELL_TEXT_LIMIT &&
        !hasXlsxControlText(value) &&
        !hasXlsxEscapeText(value) &&
        !hasXlsxUnpairedSurrogate(value)
    : typeof value === 'boolean' || Number.isFinite(value);
}
