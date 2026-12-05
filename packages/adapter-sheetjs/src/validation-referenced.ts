import { matchesValidationRule, type CellValue } from '@opensheetjs/core';
import { parseFormula, printFormula, type AST } from '@opensheetjs/formula';
import {
  decimalOperators,
  isXlsxDecimalBound,
  parseXlsxDecimalLiteral,
} from './validation-decimal.js';
import { isXlsxWholeBound } from './validation-numeric-formula.js';
import { xlsxCellDependency, type XlsxFormulaTarget } from './xlsx-targets.js';

type Operator = keyof typeof decimalOperators;
type Dependency = NonNullable<ReturnType<typeof xlsxCellDependency>>;
type Operand = number | string;
type Domain = 'decimal' | 'whole';
const comparisons = { eq: '=', neq: '<>', lt: '<', lte: '<=', gt: '>', gte: '>=' } as const;

function isInterval(operator: Operator) {
  return operator === 'between' || operator === 'notBetween';
}

function referencedNumeric(
  domain: Domain,
  operator: Operator,
  first: Operand,
  second: Operand | undefined,
  target: XlsxFormulaTarget,
) {
  if (isInterval(operator) !== (second !== undefined)) return;
  const operands = [first, ...(second === undefined ? [] : [second])];
  const dependencies = new Map<string, Dependency>();
  for (const operand of operands) {
    if (domain === 'whole' && typeof operand === 'number' && !isXlsxWholeBound(operand)) return;
    if (typeof operand !== 'string' || dependencies.has(operand)) continue;
    const dependency = xlsxCellDependency(operand, target);
    if (!dependency) return;
    dependencies.set(operand, dependency);
  }
  if (!dependencies.size) return;
  return {
    domain,
    operator,
    first,
    second,
    dependencies: [...dependencies.values()],
    expression(cell: string) {
      const tests = [cell, ...dependencies.keys()].flatMap((ref) => [
        `ISNUMBER(${ref})`,
        `NOT(ISLOGICAL(${ref}))`,
      ]);
      if (domain === 'whole') tests.push(`${cell}=INT(${cell})`);
      if (operator === 'between') {
        tests.push(`MIN(${first},${second})<=${cell}`, `${cell}<=MAX(${first},${second})`);
      } else if (operator === 'notBetween') {
        tests.push(`OR(${cell}<MIN(${first},${second}),${cell}>MAX(${first},${second}))`);
      } else tests.push(`${cell}${comparisons[operator]}${first}`);
      return `AND(${tests.join(',')})`;
    },
    matches(value: CellValue, read: (dependency: Dependency) => CellValue) {
      if (domain === 'whole' && (typeof value !== 'number' || !Number.isInteger(value)))
        return false;
      const left = typeof first === 'number' ? first : read(dependencies.get(first)!);
      const right = typeof second === 'string' ? read(dependencies.get(second)!) : second;
      if (typeof left !== 'number' || (right !== undefined && typeof right !== 'number'))
        return false;
      return matchesValidationRule(
        {
          kind: 'number',
          operator,
          first: right === undefined ? left : Math.min(left, right),
          ...(right === undefined ? {} : { second: Math.max(left, right) }),
          allowBlank: false,
          policy: 'reject',
        },
        value,
      );
    },
  };
}

export function importReferencedNumeric(
  domain: Domain,
  operator: Operator,
  first: string,
  second: string | undefined,
  target: XlsxFormulaTarget,
) {
  const read = (input: string): Operand | undefined => {
    const value = input.trim().replace(/^=\s*/, '').toUpperCase();
    return /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/.test(value) ? value : parseXlsxDecimalLiteral(value);
  };
  const left = read(first);
  const right = second === undefined ? undefined : read(second);
  if (left !== undefined && (second === undefined || right !== undefined))
    return referencedNumeric(domain, operator, left, right, target);
}

function readOperand(node: AST): Operand | undefined {
  if (node.kind === 'ref' && node.sheet === undefined) return printFormula(node);
  const literal = node.kind === 'unary' && node.op === '-' ? node.value : node;
  if (literal.kind !== 'literal' || typeof literal.value !== 'number') return;
  const value = literal === node ? literal.value : -literal.value;
  if (isXlsxDecimalBound(value)) return value;
}

/** Restore a numeric validation only when the native predicate matches the generated form. */
export function exportReferencedNumeric(
  expression: string,
  cell: string,
  target: XlsxFormulaTarget,
) {
  if (expression.length > 255 || !/^\s*=?\s*AND\s*\(\s*ISNUMBER\s*\(/i.test(expression)) return;
  try {
    const tree = parseFormula(expression);
    if (tree.kind !== 'call' || tree.name !== 'AND') return;
    const last = tree.args.at(-1);
    if (!last) return;
    const firstComparison = last.kind === 'call' && last.name === 'OR' ? last.args[0] : last;
    if (firstComparison?.kind !== 'binary') return;
    const domain = tree.args.some(
      (test) => test.kind === 'binary' && test.right.kind === 'call' && test.right.name === 'INT',
    )
      ? 'whole'
      : 'decimal';
    const limit = firstComparison.right;
    let rule;
    if (
      limit.kind === 'call' &&
      limit.args.length === 2 &&
      (limit.name === 'MIN' || limit.name === 'MAX')
    ) {
      const left = readOperand(limit.args[0]);
      const right = readOperand(limit.args[1]);
      if (left !== undefined && right !== undefined)
        rule = referencedNumeric(
          domain,
          limit.name === 'MIN' ? 'notBetween' : 'between',
          left,
          right,
          target,
        );
    } else {
      const operand = readOperand(limit);
      const operator = (Object.keys(comparisons) as Array<keyof typeof comparisons>).find(
        (key) => comparisons[key] === firstComparison.op,
      );
      if (operator && operand !== undefined)
        rule = referencedNumeric(domain, operator, operand, undefined, target);
    }
    if (rule && printFormula(tree) === printFormula(parseFormula(rule.expression(cell))))
      return rule;
  } catch {
    return;
  }
}
