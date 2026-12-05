import type { FilterCriterion } from '@opensheetjs/core';
import { hasXlsxUnpairedSurrogate } from './cells.js';

const filterNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const unsafeFilterText = /[\u0000-\u001f\ufffe\uffff]|_x[\da-f]{4}_/i;

const numericFilterOperators = {
  eq: 'equal',
  neq: 'notEqual',
  gt: 'greaterThan',
  gte: 'greaterThanOrEqual',
  lt: 'lessThan',
  lte: 'lessThanOrEqual',
} as const;
type NumericFilterOperator = keyof typeof numericFilterOperators;
const importedNumericOperators = new Map<string, NumericFilterOperator>(
  Object.entries(numericFilterOperators).map(([native, xlsx]) => [
    xlsx,
    native as NumericFilterOperator,
  ]),
);

export function isXlsxFilterText(value: string) {
  const trimmed = value.trim();
  return (
    isSafePatternLiteral(value) &&
    !!trimmed &&
    !filterNumber.test(trimmed) &&
    !/^(?:true|false)$/i.test(trimmed)
  );
}

const textPatterns = {
  contains: { operator: 'equal', before: '*', after: '*' },
  notContains: { operator: 'notEqual', before: '*', after: '*' },
  startsWith: { operator: 'equal', before: '', after: '*' },
  endsWith: { operator: 'equal', before: '*', after: '' },
} as const;
type TextFilterOperator = keyof typeof textPatterns;

function isSafePatternLiteral(value: string) {
  return (
    value.length > 0 &&
    value.length <= 1000 &&
    !unsafeFilterText.test(value) &&
    !hasXlsxUnpairedSurrogate(value)
  );
}

export function xlsxCustomFilter(criterion: FilterCriterion) {
  const { operator } = criterion;
  if (!('value' in criterion)) return;
  if (typeof criterion.value === 'number' && Object.hasOwn(numericFilterOperators, operator))
    return {
      operator: numericFilterOperators[operator as NumericFilterOperator],
      value: String(criterion.value),
    };
  if (typeof criterion.value !== 'string' || !isSafePatternLiteral(criterion.value)) return;
  const literal = criterion.value.replace(/[~*?]/g, '~$&');
  if ((operator === 'eq' || operator === 'neq') && isXlsxFilterText(criterion.value))
    return { operator: numericFilterOperators[operator], value: literal };
  if (!Object.hasOwn(textPatterns, operator)) return;
  const pattern = textPatterns[operator as TextFilterOperator];
  return { operator: pattern.operator, value: pattern.before + literal + pattern.after };
}

function parseXlsxTextFilter(operator: 'equal' | 'notEqual', pattern: string) {
  // Each native character can take two characters after Excel wildcard escaping.
  if (pattern.length > 2002 || unsafeFilterText.test(pattern)) return;
  const parsed = /^(\*)?((?:[^*?~]|~[~*?])+)(\*)?$/.exec(pattern);
  if (!parsed) return;
  const [, before, escaped, after] = parsed;
  const value = escaped.replace(/~([~*?])/g, '$1');
  if (!isSafePatternLiteral(value)) return;
  if (!before && !after) {
    if (!isXlsxFilterText(value)) return;
    return { operator: operator === 'equal' ? ('eq' as const) : ('neq' as const), value };
  }
  if (operator === 'notEqual' && !(before && after)) return;
  const nativeOperator: TextFilterOperator =
    operator === 'notEqual'
      ? 'notContains'
      : before && after
        ? 'contains'
        : before
          ? 'endsWith'
          : 'startsWith';
  return { operator: nativeOperator, value };
}

export function parseXlsxCustomFilter(operator: string, value: string) {
  const numericOperator = importedNumericOperators.get(operator);
  if (!numericOperator) return;
  if (value.length <= 1000 && filterNumber.test(value)) {
    const number = Number(value);
    if (Number.isFinite(number)) return { operator: numericOperator, value: number };
    return;
  }
  if (operator === 'equal' || operator === 'notEqual') return parseXlsxTextFilter(operator, value);
}
