import { checked, compareTypedScalars, number } from './coercion.js';
import { fail } from './errors.js';
import type { AST, FormulaValue } from './types.js';

export function* switchValue(
  _name: string,
  args: AST[],
  textWork: { remaining: number },
): Generator<AST, FormulaValue, FormulaValue> {
  if (_name === 'CHOOSE') {
    const index = Math.trunc(number(yield args[0]));
    if (index < 1 || index >= args.length) return fail();
    return (yield args[index]) ?? 0;
  }
  const expression = checked(yield args[0]);
  for (let index = 1; index + 1 < args.length; index += 2) {
    const candidate = yield args[index];
    if (compareTypedScalars(expression, candidate, textWork) === 0)
      return (yield args[index + 1]) ?? 0;
  }
  return args.length % 2 === 0 ? ((yield args[args.length - 1]) ?? 0) : fail('#N/A');
}
