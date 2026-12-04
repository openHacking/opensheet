import type { ValidationEntry } from '@opensheetjs/core';
import { parseFormula, printFormula, type AST } from '@opensheetjs/formula';
import { isXlsxDecimalBound } from './validation-decimal.js';

type ComparableRule = Extract<ValidationEntry['rule'], { kind: 'number' | 'date' | 'textLength' }>;
type Bounds = Pick<ComparableRule, 'operator' | 'first' | 'second'>;
const comparisons = { eq: '=', neq: '<>', lt: '<', lte: '<=', gt: '>', gte: '>=' } as const;

export function isXlsxWholeBound(value: number) {
  return Number.isInteger(value) && isXlsxDecimalBound(value);
}

function wholeGuard(cell: string) {
  return `AND(ISNUMBER(${cell}),NOT(ISLOGICAL(${cell})),${cell}=INT(${cell}),`;
}

export function wholeValidationFormula(cell: string, bounds: Bounds) {
  const { operator, first, second } = bounds;
  const test =
    operator === 'between'
      ? `AND(${cell}>=${first},${cell}<=${second})`
      : operator === 'notBetween'
        ? `OR(${cell}<${first},${cell}>${second})`
        : `${cell}${comparisons[operator]}${first}`;
  return `${wholeGuard(cell)}${test})`;
}

function comparisonBound(node: AST) {
  if (node.kind !== 'binary') return;
  const operand = node.right;
  const literal = operand.kind === 'unary' && operand.op === '-' ? operand.value : operand;
  if (literal.kind !== 'literal' || typeof literal.value !== 'number') return;
  const value = operand === literal ? literal.value : -literal.value;
  if (isXlsxWholeBound(value)) return value;
}

function readBounds(test: AST): Bounds | undefined {
  if (
    test.kind === 'call' &&
    (test.name === 'AND' || test.name === 'OR') &&
    test.args.length === 2
  ) {
    const first = comparisonBound(test.args[0]);
    const second = comparisonBound(test.args[1]);
    if (first !== undefined && second !== undefined && first <= second)
      return { operator: test.name === 'AND' ? 'between' : 'notBetween', first, second };
  } else if (test.kind === 'binary') {
    const operator = (Object.keys(comparisons) as Array<keyof typeof comparisons>).find(
      (kind) => comparisons[kind] === test.op,
    );
    const first = comparisonBound(test);
    if (operator && first !== undefined) return { operator, first };
  }
}

/** Match the generated predicate and its relative origin, including after structure edits. */
export function wholeValidationBounds(expression: string, cell: string): Bounds | undefined {
  if (expression.length > 255 || !/ISNUMBER\s*\(/i.test(expression)) return;
  try {
    const formula = parseFormula(expression);
    if (formula.kind !== 'call' || formula.name !== 'AND' || formula.args.length !== 4) return;
    const bounds = readBounds(formula.args[3]);
    if (
      bounds &&
      printFormula(parseFormula(wholeValidationFormula(cell, bounds))) === printFormula(formula)
    )
      return bounds;
  } catch {
    return;
  }
}
