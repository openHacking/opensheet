import { checked } from './coercion.js';
import { criterion } from './criteria.js';
import { fail } from './errors.js';
import { acceptsFunctionArity, functionDefinition } from './functions.js';
import { area, cell, type Area } from './ranges.js';
import type { AST, FormulaValue } from './types.js';

export function conditionalPlan(name: string, args: AST[]) {
  const definition = functionDefinition(name);
  if (definition?.evaluation === 'conditional' && !acceptsFunctionArity(definition, args.length))
    fail();
  if (name === 'COUNTBLANK') {
    const [argument] = args;
    if (argument.kind === 'literal') checked(argument.value);
    return { ranges: [area(argument)], tests: [], values: undefined, count: true, average: false };
  }
  const count = name.startsWith('COUNT');
  const multiple = name.endsWith('IFS');
  const ranges: Area[] = [],
    tests: AST[] = [];
  let values: Area | undefined;
  if (!multiple) {
    ranges.push(area(args[0]));
    tests.push(args[1]);
    if (!count) {
      values = args[2] ? area(args[2]) : ranges[0];
      // SUMIF/AVERAGEIF extend the value range from its top-left to the criteria shape.
      values = { ...values, rows: ranges[0].rows, columns: ranges[0].columns };
    }
  } else {
    const offset = count ? 0 : 1;
    if (!count) values = area(args[0]);
    for (let i = offset; i < args.length; i += 2) {
      ranges.push(area(args[i]));
      tests.push(args[i + 1]);
    }
    const shape = values ?? ranges[0];
    if (ranges.some((r) => r.rows !== shape.rows || r.columns !== shape.columns)) fail();
  }
  return { ranges, tests, values, count, average: name.startsWith('AVERAGE') };
}
export function* sumProduct(args: AST[]): Generator<AST, FormulaValue, FormulaValue> {
  if (!acceptsFunctionArity(functionDefinition('SUMPRODUCT')!, args.length)) return fail();
  const operands = args.map((arg) => ({
    arg,
    range: arg.kind === 'range' ? area(arg) : undefined,
  }));
  const rows = operands[0].range?.rows ?? 1;
  const columns = operands[0].range?.columns ?? 1;
  if (
    operands.some(({ range }) => (range?.rows ?? 1) !== rows || (range?.columns ?? 1) !== columns)
  )
    return fail();

  let total = 0;
  for (let row = 0; row < rows; row++) {
    for (let column = 0; column < columns; column++) {
      let product = 1;
      for (const { arg, range } of operands) {
        const value = checked(yield range ? cell(range, row, column) : arg);
        // Zero absorbs the product, but every operand can still return an error.
        product = typeof value === 'number' && value !== 0 && product !== 0 ? product * value : 0;
      }
      total += product;
    }
  }
  return Number.isFinite(total) ? total : { error: '#NUM!' };
}

/** Shared synchronous/asynchronous execution plan: only one cell result is retained. */
export function* conditional(
  name: string,
  args: AST[],
  work = { remaining: 1_000_000 },
): Generator<AST, FormulaValue, FormulaValue> {
  const plan = conditionalPlan(name, args);
  const predicates: Array<(value: FormulaValue) => boolean> = [];
  if (name === 'COUNTBLANK')
    predicates.push((value) => {
      if (
        value &&
        typeof value === 'object' &&
        (value.error === '#LIMIT!' || value.error === '#CYCLE!')
      )
        fail(value.error);
      return value === null || value === '';
    });
  for (const test of plan.tests) predicates.push(criterion(yield test, work));
  const extremum = name === 'MINIFS' ? Math.min : name === 'MAXIFS' ? Math.max : undefined;
  let aggregate: number | undefined;
  let count = 0;
  const shape = plan.ranges[0];
  for (let row = 0; row < shape.rows; row++)
    for (let column = 0; column < shape.columns; column++) {
      let matches = true;
      for (let i = 0; i < plan.ranges.length; i++) {
        const value = yield cell(plan.ranges[i], row, column);
        if (!predicates[i](value)) {
          matches = false;
          break;
        }
      }
      if (!matches) continue;
      if (plan.count) {
        count++;
        continue;
      }
      const value = checked(yield cell(plan.values!, row, column));
      if (typeof value === 'number') {
        aggregate = extremum ? extremum(aggregate ?? value, value) : (aggregate ?? 0) + value;
        count++;
      }
    }
  if (plan.count) return count;
  if (plan.average && !count) return { error: '#DIV/0!' };
  const result = plan.average ? (aggregate ?? 0) / count : (aggregate ?? 0);
  return Number.isFinite(result) ? result : { error: '#NUM!' };
}
