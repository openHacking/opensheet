import { parseFormula, printFormula, type AST } from '@opensheetjs/formula';
import { parseXlsxDecimalLiteral } from './validation-decimal.js';

const formulas = {
  containsBlanks: (cell: string) => `LEN(TRIM(${cell}))=0`,
  notContainsBlanks: (cell: string) => `LEN(TRIM(${cell}))>0`,
  containsErrors: (cell: string) => `ISERROR(${cell})`,
  notContainsErrors: (cell: string) => `NOT(ISERROR(${cell}))`,
} as const;

export type PresenceConditionalType = keyof typeof formulas;

export function isPresenceConditional(type: string | undefined): type is PresenceConditionalType {
  return type !== undefined && Object.hasOwn(formulas, type);
}

export function presenceConditionalFormula(type: PresenceConditionalType, cell: string) {
  return formulas[type](cell);
}

/** Match only a standard predicate testing the condition's own relative cell. */
export function presenceConditionalType(expression: string, cell: string) {
  if (expression.length > 256 || !/ISERROR\s*\(|TRIM\s*\(/i.test(expression)) return;
  // The only scalar literal in these predicates is zero. Check its spelling
  // before parsing can underflow a nonzero operand to zero.
  const tokens = /\$?[A-Z]+\$?[1-9]\d*|((?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)/gi;
  for (const [, literal] of expression.matchAll(tokens))
    if (literal !== undefined && parseXlsxDecimalLiteral(literal) !== 0) return;
  let node: AST;
  try {
    node = parseFormula(expression);
  } catch {
    return;
  }
  const printed = printFormula(node);
  const predicate = node.kind === 'binary' ? printed.slice(1, -1) : printed;
  return (Object.keys(formulas) as PresenceConditionalType[]).find(
    (type) => presenceConditionalFormula(type, cell) === predicate,
  );
}
