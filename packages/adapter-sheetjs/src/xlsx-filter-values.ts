import type { FilterCriterion } from '@opensheetjs/core';
import { hasXlsxUnpairedSurrogate } from './cells.js';

export const filterNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const unsafeFilterText = /[\u0000-\u001f\ufffe\uffff]|_x[\da-f]{4}_/i;

export const orderedFilterOperators = {
  gt: 'greaterThan',
  gte: 'greaterThanOrEqual',
  lt: 'lessThan',
  lte: 'lessThanOrEqual',
} as const;

export function isXlsxFilterText(value: string) {
  const trimmed = value.trim();
  return (
    value.length <= 1000 &&
    !!trimmed &&
    !filterNumber.test(trimmed) &&
    !/^(?:true|false)$/i.test(trimmed) &&
    !unsafeFilterText.test(value)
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

export function xlsxTextFilter(criterion: FilterCriterion) {
  const { operator } = criterion;
  if (
    !Object.hasOwn(textPatterns, operator) ||
    !('value' in criterion) ||
    typeof criterion.value !== 'string' ||
    !isSafePatternLiteral(criterion.value)
  )
    return;
  const pattern = textPatterns[operator as TextFilterOperator];
  const literal = criterion.value.replace(/[~*?]/g, '~$&');
  return { operator: pattern.operator, value: pattern.before + literal + pattern.after };
}

export function parseXlsxTextFilter(operator: string, pattern: string) {
  // Each native character can take two characters after Excel wildcard escaping.
  if (
    pattern.length > 2002 ||
    unsafeFilterText.test(pattern) ||
    (operator !== 'equal' && operator !== 'notEqual')
  )
    return;
  const parsed = /^(\*)?((?:[^*?~]|~[~*?])+)(\*)?$/.exec(pattern);
  if (!parsed) return;
  const [, before, escaped, after] = parsed;
  if ((!before && !after) || (operator === 'notEqual' && !(before && after))) return;
  const value = escaped.replace(/~([~*?])/g, '$1');
  if (!isSafePatternLiteral(value)) return;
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
