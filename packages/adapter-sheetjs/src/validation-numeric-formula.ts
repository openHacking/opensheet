import type { ValidationEntry } from '@opensheetjs/core';
import { parseFormula, printFormula, type AST } from '@opensheetjs/formula';
import { isXlsxDecimalBound, parseXlsxDecimalLiteral } from './validation-decimal.js';

type ComparableRule = Extract<ValidationEntry['rule'], { kind: 'number' | 'date' | 'textLength' }>;
type Bounds = Pick<ComparableRule, 'operator' | 'first' | 'second'>;
const comparisons = { eq: '=', neq: '<>', lt: '<', lte: '<=', gt: '>', gte: '>=' } as const;
export type NumericValidationDomain = 'whole' | 'time';
const secondsPerDay = 86400;

export function isXlsxWholeBound(value: number) {
  return Number.isInteger(value) && isXlsxDecimalBound(value);
}

export function parseXlsxTimeBound(input: string): number | undefined {
  const literal = parseXlsxDecimalLiteral(input);
  if (literal !== undefined) return literal >= 0 && literal < 1 ? literal : undefined;
  const parts = /^(?:=\s*)?TIME\s*\(\s*(\d{1,5})\s*,\s*(\d{1,5})\s*,\s*(\d{1,5})\s*\)$/i.exec(
    input.trim(),
  );
  if (parts) return timeFromParts(parts.slice(1).map(Number));
}

function timeFromParts(parts: readonly number[]) {
  if (parts.some((value) => !Number.isInteger(value) || value < 0 || value > 32767)) return;
  const [hour, minute, second] = parts;
  return ((hour * 3600 + minute * 60 + second) % secondsPerDay) / secondsPerDay;
}

export function timeBoundFormula(value: number) {
  if (value < 0 || value >= 1) return;
  if (isXlsxDecimalBound(value)) return String(value);
  const seconds = Math.round(value * secondsPerDay);
  if (seconds / secondsPerDay === value)
    return `TIME(${Math.floor(seconds / 3600)},${Math.floor(seconds / 60) % 60},${seconds % 60})`;
}

export function numericValidationFormula(
  domain: NumericValidationDomain,
  cell: string,
  bounds: Bounds,
) {
  const { operator } = bounds;
  const { first, second } = numericValidationOperands(domain, bounds);
  const test =
    operator === 'between'
      ? `AND(${cell}>=${first},${cell}<=${second})`
      : operator === 'notBetween'
        ? `OR(${cell}<${first},${cell}>${second})`
        : `${cell}${comparisons[operator]}${first}`;
  const check = domain === 'whole' ? `${cell}=INT(${cell})` : `${cell}>=0,${cell}<1`;
  return `AND(ISNUMBER(${cell}),NOT(ISLOGICAL(${cell})),${check},${test})`;
}

export function numericValidationOperands(
  domain: NumericValidationDomain,
  { first, second }: Bounds,
) {
  const operand = (value: number) => (domain === 'time' ? timeBoundFormula(value)! : String(value));
  return { first: operand(first), second: second === undefined ? undefined : operand(second) };
}

export function numericValidationBound(operand: AST, domain: NumericValidationDomain) {
  if (domain === 'time' && operand.kind === 'call' && operand.name === 'TIME') {
    if (operand.args.length !== 3) return;
    const parts: number[] = [];
    for (const argument of operand.args) {
      if (argument.kind !== 'literal' || typeof argument.value !== 'number') return;
      parts.push(argument.value);
    }
    return timeFromParts(parts);
  }
  const literal = operand.kind === 'unary' && operand.op === '-' ? operand.value : operand;
  if (literal.kind !== 'literal' || typeof literal.value !== 'number') return;
  const value = operand === literal ? literal.value : -literal.value;
  if (domain === 'whole' ? isXlsxWholeBound(value) : timeBoundFormula(value) !== undefined)
    return value;
}

function comparisonBound(node: AST, domain: NumericValidationDomain) {
  if (node.kind === 'binary') return numericValidationBound(node.right, domain);
}

function readBounds(test: AST, domain: NumericValidationDomain): Bounds | undefined {
  if (
    test.kind === 'call' &&
    (test.name === 'AND' || test.name === 'OR') &&
    test.args.length === 2
  ) {
    const first = comparisonBound(test.args[0], domain);
    const second = comparisonBound(test.args[1], domain);
    if (first !== undefined && second !== undefined && first <= second)
      return { operator: test.name === 'AND' ? 'between' : 'notBetween', first, second };
  } else if (test.kind === 'binary') {
    const operator = (Object.keys(comparisons) as Array<keyof typeof comparisons>).find(
      (kind) => comparisons[kind] === test.op,
    );
    const first = comparisonBound(test, domain);
    if (operator && first !== undefined) return { operator, first };
  }
}

/** Match the generated predicate and its relative origin, including after structure edits. */
export function numericValidationBounds(
  expression: string,
  cell: string,
): { domain: NumericValidationDomain; bounds: Bounds } | undefined {
  if (expression.length > 255 || !/ISNUMBER\s*\(/i.test(expression)) return;
  try {
    const formula = parseFormula(expression);
    if (formula.kind !== 'call' || formula.name !== 'AND') return;
    const domain =
      formula.args.length === 4 ? 'whole' : formula.args.length === 5 ? 'time' : undefined;
    if (!domain) return;
    const bounds = readBounds(formula.args.at(-1)!, domain);
    if (
      bounds &&
      printFormula(parseFormula(numericValidationFormula(domain, cell, bounds))) ===
        printFormula(formula)
    )
      return { domain, bounds };
  } catch {
    return;
  }
}
