import { checked, number } from './coercion.js';
import { fail } from './errors.js';
import { area, cell } from './ranges.js';
import type { AST, FormulaValue } from './types.js';

const maximumNumericValues = 100_000;

export function* orderStatistic(
  name: 'MEDIAN' | 'LARGE' | 'SMALL',
  args: AST[],
): Generator<AST, FormulaValue, FormulaValue> {
  const median = name === 'MEDIAN';
  const rank = median ? 0 : Math.trunc(number(yield args[1]));
  if (!median && rank < 1) return fail('#NUM!');

  const values: number[] = [];
  const append = (value: FormulaValue, coerce: boolean) => {
    checked(value);
    if (typeof value !== 'number') {
      if (!coerce || value === null) return;
      if (typeof value === 'string' && !value.trim()) fail();
      value = number(value);
    }
    if (values.length === maximumNumericValues) fail('#LIMIT!');
    values.push(value);
  };
  for (const source of median ? args : [args[0]]) {
    if (source.kind !== 'range') {
      append(yield source, median && source.kind !== 'ref');
      continue;
    }
    const range = area(source);
    for (let row = 0; row < range.rows; row++)
      for (let column = 0; column < range.columns; column++)
        append(yield cell(range, row, column), false);
  }
  if (!values.length || rank > values.length) return fail('#NUM!');
  values.sort((a, b) => a - b);
  if (!median) return values[name === 'LARGE' ? values.length - rank : rank - 1] || 0;
  const middle = Math.floor(values.length / 2);
  if (values.length % 2) return values[middle] || 0;

  const left = values[middle - 1];
  const right = values[middle];
  // Add before halving unless the sum overflows, so subnormal inputs round only once.
  const sum = left + right;
  return (Number.isFinite(sum) ? sum / 2 : left / 2 + right / 2) || 0;
}
