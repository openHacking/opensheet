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

export function isXlsxTextLengthBound(value: number): boolean {
  return Number.isSafeInteger(value) && value >= 0 && isXlsxDecimalBound(value);
}

/** Read a literal without rounding extra precision or underflowing a nonzero value to zero. */
export function parseXlsxDecimalLiteral(formula: string): number | undefined {
  const match = /^[+-]?(\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.exec(formula.trim());
  if (!match) return;
  const significant = match[1].replace('.', '').replace(/^0+|0+$/g, '');
  const value = Number(formula);
  if (significant.length <= 15 && (value !== 0 || !significant) && isXlsxDecimalBound(value))
    return value;
}
