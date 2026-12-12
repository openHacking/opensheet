import { LIMITS } from '@opensheetjs/core';
import {
  functionDefinition,
  normalizeFormulaPrecedence,
  parseFormula,
  type AST,
  type Reference,
} from '@opensheetjs/formula';
import { hasXlsxEscapeText } from './cells.js';
import { parseXlsxDecimalLiteral } from './validation-decimal.js';
import type { XlsxFormulaTarget } from './xlsx-targets.js';

const comparisons = new Set(['=', '<>', '<', '<=', '>', '>=']);
const logic = new Set(['TRUE', 'FALSE', 'AND', 'OR', 'XOR', 'NOT']);
const aggregates = new Set([
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'COUNT',
  'COUNTA',
  'COUNTIF',
  'COUNTBLANK',
]);
const numeric = new Set(['ABS', 'INT', 'ROUND', 'MOD', 'LEN', ...aggregates]);
const choices = new Set(['IF', 'IFERROR', 'IFNA']);
const arithmetic = new Set(['+', '-', '*', '/', '^']);

function resultKind(node: AST): 'boolean' | 'number' | undefined {
  if (node.kind === 'literal') {
    if (typeof node.value === 'number') return 'number';
    if (typeof node.value === 'boolean') return 'boolean';
  }
  if (node.kind === 'unary') return 'number';
  if (node.kind === 'binary') {
    if (comparisons.has(node.op)) return 'boolean';
    if (arithmetic.has(node.op)) return 'number';
  }
  if (node.kind === 'call') {
    if (logic.has(node.name) || functionDefinition(node.name)?.evaluation === 'predicate')
      return 'boolean';
    if (numeric.has(node.name)) return 'number';
    if (choices.has(node.name)) {
      const fallback = node.args.at(-1)!;
      const branch = resultKind(node.args[node.name === 'IF' ? 1 : 0]);
      if (branch === resultKind(fallback)) return branch;
    }
  }
}

/** Translate an expression with a bounded, same-sheet dependency footprint. */
export function conditionalFormula(
  expression: string,
  source: 'native' | 'spreadsheet',
  target: XlsxFormulaTarget,
) {
  if (
    expression.length > 4096 ||
    /[\u0000-\u0008\u000b-\u001f\ud800-\udfff\ufffe\uffff]/u.test(expression)
  )
    return;
  // Check numeric spelling before either parser can round it or underflow it.
  const literals = /"(?:[^"]|"")*"|\$?[A-Z]+\$?[1-9]\d*|((?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)/gi;
  for (const [token, number] of expression.matchAll(literals)) {
    if (number !== undefined && parseXlsxDecimalLiteral(number) === undefined) return;
    if (
      token.startsWith('"') &&
      (token.slice(1, -1).replaceAll('""', '"').length > 255 || hasXlsxEscapeText(token))
    )
      return;
  }
  const normalized = normalizeFormulaPrecedence(expression.trim(), source);
  if (!normalized || normalized.length > 4090) return;
  // Both precedence profiles parse the explicitly parenthesized expression identically.
  const tree = parseFormula(normalized);
  let rows = target.endRow;
  let columns = target.endColumn;
  let referenceWork = 0;
  const checkRef = (ref: Reference) => {
    if (
      ref.sheet !== undefined ||
      (!ref.absoluteRow && target.sharedStartRow === false) ||
      (!ref.absoluteColumn && target.sharedStartColumn === false)
    )
      return false;
    rows = Math.max(
      rows,
      ref.row + 1 + (ref.absoluteRow ? 0 : target.endRow - target.startRow - 1),
    );
    columns = Math.max(
      columns,
      ref.column + 1 + (ref.absoluteColumn ? 0 : target.endColumn - target.startColumn - 1),
    );
    return rows <= LIMITS.rows && columns <= LIMITS.columns;
  };
  const nodes = [{ node: tree, rangeAllowed: false }];
  let count = 0;
  while (nodes.length) {
    const { node, rangeAllowed } = nodes.pop()!;
    if (++count > 128) return;
    switch (node.kind) {
      case 'name':
        return;
      case 'literal':
        if (node.value === null || typeof node.value === 'object') return;
        break;
      case 'ref':
        if (!checkRef(node)) return;
        referenceWork++;
        break;
      case 'range': {
        const { start, end } = node;
        if (
          !rangeAllowed ||
          start.absoluteRow !== end.absoluteRow ||
          start.absoluteColumn !== end.absoluteColumn ||
          !checkRef(start) ||
          !checkRef(end)
        )
          return;
        referenceWork +=
          (Math.abs(end.row - start.row) + 1) * (Math.abs(end.column - start.column) + 1);
        break;
      }
      case 'unary':
        nodes.push({ node: node.value, rangeAllowed: false });
        break;
      case 'binary':
        nodes.push(
          { node: node.left, rangeAllowed: false },
          { node: node.right, rangeAllowed: false },
        );
        break;
      case 'call': {
        const { name, args } = node;
        const definition = functionDefinition(name);
        if (!definition) return;
        if (definition.evaluation === 'predicate') {
          if (args[0].kind !== 'ref') return;
        } else if (!logic.has(name) && !numeric.has(name) && !choices.has(name)) return;
        if (name === 'IF' && args.length !== 3) return;
        if (
          (name === 'COUNTIF' || name === 'COUNTBLANK') &&
          args[0].kind !== 'range' &&
          args[0].kind !== 'ref'
        )
          return;
        for (const [index, argument] of args.entries())
          nodes.push({
            node: argument,
            rangeAllowed: name === 'COUNTIF' ? index === 0 : aggregates.has(name),
          });
        break;
      }
    }
    if (referenceWork > 256) return;
  }
  const kind = resultKind(tree);
  if (kind === 'boolean') return { expression: normalized, rows, columns };
  if (source === 'spreadsheet' && kind === 'number')
    return { expression: `(${normalized}<>0)`, rows, columns };
}
