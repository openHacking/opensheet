import { checked, number } from './coercion.js';
import { fail } from './errors.js';
import { area, cell } from './ranges.js';
import type { AST, FormulaValue } from './types.js';

const maximumNumericValues = 100_000;

type OrderStatistic =
  | 'MEDIAN'
  | 'LARGE'
  | 'SMALL'
  | 'PERCENTILE'
  | 'PERCENTILE.INC'
  | 'PERCENTILE.EXC'
  | 'QUARTILE'
  | 'QUARTILE.INC'
  | 'QUARTILE.EXC';

export function* orderStatistic(
  name: OrderStatistic,
  args: AST[],
): Generator<AST, FormulaValue, FormulaValue> {
  const median = name === 'MEDIAN';
  const ranked = name === 'LARGE' || name === 'SMALL';
  const exclusive = name.endsWith('.EXC');
  const parameter = median ? 0.5 : number(yield args[1]);
  const rank = ranked ? Math.trunc(parameter) : 0;
  const fraction = name.startsWith('QUARTILE') ? Math.trunc(parameter) / 4 : parameter;
  if (
    ranked
      ? rank < 1
      : fraction < 0 || fraction > 1 || (exclusive && (fraction === 0 || fraction === 1))
  )
    return fail('#NUM!');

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
  const span = values.length + 1;
  const firstFraction = 1 / span;
  const lastFraction = values.length / span;
  if (exclusive && (fraction < firstFraction || fraction > lastFraction)) return fail('#NUM!');
  values.sort((a, b) => a - b);
  if (ranked) return values[name === 'LARGE' ? values.length - rank : rank - 1] || 0;
  const last = values.length - 1;
  if (!exclusive) return interpolate(values, fraction * last);
  // Recognize the representable endpoint fractions before multiplying and rounding.
  if (fraction === firstFraction) return values[0] || 0;
  if (fraction === lastFraction) return values[last] || 0;
  return interpolate(values, Math.max(0, Math.min(last, fraction * span - 1)));
}

function interpolate(values: number[], index: number): number {
  const lower = Math.floor(index);
  const fraction = index - lower;
  const left = values[lower];
  if (!fraction) return left || 0;
  const right = values[lower + 1];
  if (fraction === 0.5) {
    // Add before halving unless the sum overflows, so subnormal inputs round only once.
    const sum = left + right;
    return (Number.isFinite(sum) ? sum / 2 : left / 2 + right / 2) || 0;
  }
  const difference = right - left;
  // Opposite-signed finite endpoints can span more than binary64 can represent.
  return (
    (Number.isFinite(difference)
      ? left + difference * fraction
      : left * (1 - fraction) + right * fraction) || 0
  );
}
