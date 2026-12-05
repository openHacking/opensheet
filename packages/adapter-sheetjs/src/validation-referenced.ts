import { matchesValidationRule, type CellValue, type WorkbookFile } from '@opensheetjs/core';
import { parseFormula, printFormula, type AST } from '@opensheetjs/formula';
import { isXlsxDateBound, parseXlsxDateBound, xlsxDateEnd } from './date-serial.js';
import {
  decimalOperators,
  isXlsxDecimalBound,
  isXlsxTextLengthBound,
  parseXlsxDecimalLiteral,
} from './validation-decimal.js';
import {
  isXlsxWholeBound,
  numericValidationBound,
  parseXlsxTimeBound,
  timeBoundFormula,
} from './validation-numeric-formula.js';
import { xlsxCellDependency, type XlsxFormulaTarget } from './xlsx-targets.js';

type Operator = keyof typeof decimalOperators;
type Dependency = NonNullable<ReturnType<typeof xlsxCellDependency>>;
type Operand = number | string;
type Domain = 'decimal' | 'whole' | 'time' | 'date' | 'textLength';
type DateSystem = WorkbookFile['dateSystem'];
export const referencedValidationLabels: Record<Domain, string> = {
  decimal: 'Decimal',
  whole: 'Whole-number',
  time: 'Time',
  date: 'Date',
  textLength: 'Text length',
};
const comparisons = { eq: '=', neq: '<>', lt: '<', lte: '<=', gt: '>', gte: '>=' } as const;

function isSerialInRange(value: CellValue, end: number) {
  return typeof value === 'number' && value >= 0 && value < end;
}

function isInterval(operator: Operator) {
  return operator === 'between' || operator === 'notBetween';
}

function isLengthBound(value: number) {
  return Number.isSafeInteger(value) && value >= 0;
}

function referencedValidation(
  domain: Domain,
  operator: Operator,
  first: Operand,
  second: Operand | undefined,
  target: XlsxFormulaTarget,
  dateSystem?: DateSystem,
) {
  if (isInterval(operator) !== (second !== undefined)) return;
  const serialEnd =
    domain === 'time'
      ? 1
      : domain === 'date' && dateSystem !== undefined
        ? xlsxDateEnd(dateSystem)
        : undefined;
  if (domain === 'date' && serialEnd === undefined) return;
  const operands = [first, ...(second === undefined ? [] : [second])];
  const dependencies = new Map<string, Dependency>();
  for (const operand of operands) {
    if (domain === 'whole' && typeof operand === 'number' && !isXlsxWholeBound(operand)) return;
    if (domain === 'textLength' && typeof operand === 'number' && !isXlsxTextLengthBound(operand))
      return;
    if (typeof operand !== 'string' || dependencies.has(operand)) continue;
    const dependency = xlsxCellDependency(operand, target);
    if (!dependency) return;
    dependencies.set(operand, dependency);
  }
  if (!dependencies.size) return;
  const encode = (operand: Operand) =>
    domain === 'time' && typeof operand === 'number' ? timeBoundFormula(operand)! : operand;
  const firstFormula = encode(first);
  const secondFormula = second === undefined ? undefined : encode(second);
  return {
    domain,
    operator,
    first: firstFormula,
    second: secondFormula,
    dependencies: [...dependencies.values()],
    expression(cell: string) {
      const references = [cell, ...dependencies.keys()];
      const textLength = domain === 'textLength';
      const actual = textLength ? `LEN(${cell})` : cell;
      const tests = textLength ? [`ISTEXT(${cell})`] : [];
      for (const ref of textLength ? dependencies.keys() : references)
        tests.push(`ISNUMBER(${ref})`, `NOT(ISLOGICAL(${ref}))`);
      if (domain === 'whole') tests.push(`${cell}=INT(${cell})`);
      if (serialEnd !== undefined) {
        for (const ref of references) tests.push(`${ref}>=0`, `${ref}<${serialEnd}`);
        if (secondFormula !== undefined) tests.push(`${firstFormula}<=${secondFormula}`);
      }
      if (textLength) {
        for (const ref of dependencies.keys())
          tests.push(`${ref}>=0`, `${ref}<=${Number.MAX_SAFE_INTEGER}`, `${ref}=INT(${ref})`);
        if (secondFormula !== undefined) tests.push(`${firstFormula}<=${secondFormula}`);
      }
      if (operator === 'between') {
        tests.push(
          `MIN(${firstFormula},${secondFormula})<=${actual}`,
          `${actual}<=MAX(${firstFormula},${secondFormula})`,
        );
      } else if (operator === 'notBetween') {
        tests.push(
          `OR(${actual}<MIN(${firstFormula},${secondFormula}),${actual}>MAX(${firstFormula},${secondFormula}))`,
        );
      } else tests.push(`${actual}${comparisons[operator]}${firstFormula}`);
      return `AND(${tests.join(',')})`;
    },
    matches(value: CellValue, read: (dependency: Dependency) => CellValue) {
      if (domain === 'whole' && (typeof value !== 'number' || !Number.isInteger(value)))
        return false;
      const left = typeof first === 'number' ? first : read(dependencies.get(first)!);
      const right = typeof second === 'string' ? read(dependencies.get(second)!) : second;
      if (typeof left !== 'number' || (right !== undefined && typeof right !== 'number'))
        return false;
      if (
        serialEnd !== undefined &&
        (!isSerialInRange(value, serialEnd) ||
          !isSerialInRange(left, serialEnd) ||
          (right !== undefined && (!isSerialInRange(right, serialEnd) || left > right)))
      )
        return false;
      if (
        domain === 'textLength' &&
        (!isLengthBound(left) || (right !== undefined && (!isLengthBound(right) || left > right)))
      )
        return false;
      return matchesValidationRule(
        {
          kind: domain === 'textLength' ? 'textLength' : 'number',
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

export function importReferencedValidation(
  domain: Domain,
  operator: Operator,
  first: string,
  second: string | undefined,
  target: XlsxFormulaTarget,
  dateSystem?: DateSystem,
) {
  const read = (input: string): Operand | undefined => {
    const value = input.trim().replace(/^=\s*/, '').toUpperCase();
    if (/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/.test(value)) return value;
    if (domain === 'date')
      return dateSystem === undefined ? undefined : parseXlsxDateBound(value, dateSystem);
    return domain === 'time' ? parseXlsxTimeBound(value) : parseXlsxDecimalLiteral(value);
  };
  const left = read(first);
  const right = second === undefined ? undefined : read(second);
  if (left !== undefined && (second === undefined || right !== undefined))
    return referencedValidation(domain, operator, left, right, target, dateSystem);
}

function readOperand(node: AST, domain: Domain, dateSystem: DateSystem): Operand | undefined {
  if (node.kind === 'ref' && node.sheet === undefined) return printFormula(node);
  if (domain === 'time') return numericValidationBound(node, 'time');
  const literal = node.kind === 'unary' && node.op === '-' ? node.value : node;
  if (literal.kind !== 'literal' || typeof literal.value !== 'number') return;
  const value = literal === node ? literal.value : -literal.value;
  if (domain === 'date' ? isXlsxDateBound(value, dateSystem) : isXlsxDecimalBound(value))
    return value;
}

/** Restore an XLSX validation only when the native predicate matches the generated form. */
export function exportReferencedValidation(
  expression: string,
  cell: string,
  target: XlsxFormulaTarget,
  dateSystem: DateSystem,
) {
  if (expression.length > 384 || !/^\s*=?\s*AND\s*\(\s*(?:ISNUMBER|ISTEXT)\s*\(/i.test(expression))
    return;
  try {
    const tree = parseFormula(expression);
    if (tree.kind !== 'call' || tree.name !== 'AND') return;
    const last = tree.args.at(-1);
    if (!last) return;
    const firstComparison = last.kind === 'call' && last.name === 'OR' ? last.args[0] : last;
    if (firstComparison?.kind !== 'binary') return;
    const limit = firstComparison.right;
    const decode = (domain: Domain) => {
      if (
        limit.kind === 'call' &&
        limit.args.length === 2 &&
        (limit.name === 'MIN' || limit.name === 'MAX')
      ) {
        const left = readOperand(limit.args[0], domain, dateSystem);
        const right = readOperand(limit.args[1], domain, dateSystem);
        if (left !== undefined && right !== undefined)
          return referencedValidation(
            domain,
            limit.name === 'MIN' ? 'notBetween' : 'between',
            left,
            right,
            target,
            dateSystem,
          );
      } else {
        const operand = readOperand(limit, domain, dateSystem);
        const operator = (Object.keys(comparisons) as Array<keyof typeof comparisons>).find(
          (key) => comparisons[key] === firstComparison.op,
        );
        if (operator && operand !== undefined)
          return referencedValidation(domain, operator, operand, undefined, target, dateSystem);
      }
    };
    const printed = printFormula(tree);
    for (const domain of ['decimal', 'whole', 'time', 'date', 'textLength'] as const) {
      const rule = decode(domain);
      if (rule && printed === printFormula(parseFormula(rule.expression(cell)))) return rule;
    }
  } catch {
    return;
  }
}
