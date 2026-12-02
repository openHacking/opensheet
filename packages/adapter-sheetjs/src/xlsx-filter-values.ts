export const filterNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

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
    !/[\u0000-\u001f\ufffe\uffff]|_x[\da-f]{4}_/i.test(value)
  );
}
