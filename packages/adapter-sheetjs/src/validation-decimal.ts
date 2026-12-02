export const decimalOperators = {
  eq: 'equal',
  neq: 'notEqual',
  lt: 'lessThan',
  lte: 'lessThanOrEqual',
  gt: 'greaterThan',
  gte: 'greaterThanOrEqual',
  between: 'between',
  notBetween: 'notBetween',
} as const;

export function isXlsxDecimalBound(value: number): boolean {
  const magnitude = Math.abs(value);
  return (
    (value === 0 || (magnitude >= 2.2251e-308 && magnitude <= 9.99999999999999e307)) &&
    Number(value.toPrecision(15)) === value
  );
}
