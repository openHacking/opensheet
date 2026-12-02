import type { ConditionalRule } from '@opensheetjs/core';
import { hasXlsxEscapeText } from './cells.js';
import { xmlAttribute } from './worksheet-losses.js';

type TextCondition = Extract<ConditionalRule['condition'], { kind: 'text' }>;
const operators = [
  'equals',
  'notEquals',
  'contains',
  'notContains',
  'startsWith',
  'endsWith',
] as const;

function formulaLiteral(value: string) {
  // Bound formula literals to Excel's string-argument limit and exclude XML
  // controls and SpreadsheetML escape sequences that can change on readback.
  if (
    value.length > 255 ||
    /[\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value) ||
    hasXlsxEscapeText(value)
  )
    return;
  return `"${value.replaceAll('"', '""')}"`;
}

export function textConditionalFormula(cell: string, condition: TextCondition) {
  const { caseSensitive, operator } = condition;
  const literal = formulaLiteral(condition.value);
  if (literal === undefined) return;
  const needle = caseSensitive ? literal : `LOWER(${literal})`;
  const haystack = caseSensitive ? cell : `LOWER(${cell})`;
  let test: string;
  switch (operator) {
    case 'contains':
    case 'notContains':
      test = `ISNUMBER(FIND(${needle},${haystack}))`;
      break;
    case 'startsWith':
    case 'endsWith': {
      const side = operator === 'startsWith' ? 'LEFT' : 'RIGHT';
      test = `EXACT(${side}(${haystack},LEN(${needle})),${needle})`;
      break;
    }
    default:
      test = `EXACT(${haystack},${needle})`;
  }
  if (operator === 'notEquals' || operator === 'notContains') test = `NOT(${test})`;
  return `IF(ISTEXT(${cell}),${test},FALSE())`;
}

function normalizedFormula(formula: string) {
  return xmlAttribute(formula)
    .trim()
    .replace(/"(?:[^"]|"")*"|[a-z]+/gi, (token) =>
      token.startsWith('"') ? token : token.toUpperCase(),
    );
}

/** Recognize only a type guard and a literal predicate with the verified cell anchor. */
export function guardedTextConditional(formula: string, cell: string): TextCondition | undefined {
  const source = normalizedFormula(formula);
  if (!source.startsWith(`IF(ISTEXT(${cell}),`)) return;
  const literal = /"(?:[^"]|"")*"/.exec(source)?.[0];
  if (!literal) return;
  const value = literal.slice(1, -1).replaceAll('""', '"');
  for (const operator of operators)
    for (const caseSensitive of [true, false]) {
      const condition: TextCondition = { kind: 'text', operator, value, caseSensitive };
      if (textConditionalFormula(cell, condition) === source) return condition;
    }
}

export const literalTextTypes = {
  containsText: ['containsText', 'contains'],
  notContainsText: ['notContains', 'notContains'],
  beginsWith: ['beginsWith', 'startsWith'],
  endsWith: ['endsWith', 'endsWith'],
} as const;

export function literalTextConditional(
  type: keyof typeof literalTextTypes,
  fields: Map<string, string>,
  formula: string,
  cell: string,
): TextCondition | undefined {
  const [expectedOperator, operator] = literalTextTypes[type];
  const value = fields.get('text');
  const literal = value === undefined ? undefined : formulaLiteral(value);
  if (value === undefined || literal === undefined || fields.get('operator') !== expectedOperator)
    return;
  const source = normalizedFormula(formula);
  if (operator === 'contains' || operator === 'notContains') {
    // SEARCH treats these as wildcard patterns. Native text rules are literal.
    if (/[~*?]/.test(value)) return;
    const predicate = `ISERROR(SEARCH(${literal},${cell}))`;
    if (source !== (operator === 'contains' ? `NOT(${predicate})` : predicate)) return;
  } else {
    const side = operator === 'startsWith' ? 'LEFT' : 'RIGHT';
    if (source !== `${side}(${cell},LEN(${literal}))=${literal}`) return;
  }
  return { kind: 'text', operator, value, caseSensitive: false };
}
