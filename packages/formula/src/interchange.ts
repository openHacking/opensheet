import { acceptsFunctionArity, functionDefinition } from './functions.js';
import { parseFormula, parseNamedFormula, parseSpreadsheetFormula } from './parser.js';
import { printFormulaExplicit } from './printer.js';
import type { AST } from './types.js';

/** Parenthesize supported expressions while preserving one precedence profile in the other. */
export function normalizeFormulaPrecedence(
  expression: string,
  source: 'native' | 'spreadsheet',
  names = false,
): string | undefined {
  if (typeof expression !== 'string' || (source !== 'native' && source !== 'spreadsheet'))
    return undefined;
  try {
    const native = names ? parseNamedFormula : parseFormula;
    const spreadsheet = (input: string) => parseSpreadsheetFormula(input, names);
    const tree = (source === 'native' ? native : spreadsheet)(expression);
    const nodes: AST[] = [tree];
    while (nodes.length) {
      const node = nodes.pop()!;
      // A numeric error may have originated as an overflowing literal. Its
      // explicit spelling preserves the same expression in the other parser.
      if (
        node.kind === 'literal' &&
        typeof node.value === 'object' &&
        node.value !== null &&
        node.value.error !== '#NUM!'
      )
        return undefined;
      if (node.kind === 'call') {
        // Unknown function names may require an OOXML prefix we cannot recreate.
        const definition = functionDefinition(node.name);
        if (!definition || !acceptsFunctionArity(definition, node.args.length)) return undefined;
        nodes.push(...node.args);
      } else if (node.kind === 'unary') nodes.push(node.value);
      else if (node.kind === 'binary') nodes.push(node.left, node.right);
    }
    const result = printFormulaExplicit(tree);
    if (result.length > 32768) return undefined;
    const roundTrip = (source === 'native' ? spreadsheet : native)(result);
    return JSON.stringify(roundTrip) === JSON.stringify(tree) ? result : undefined;
  } catch {
    // Preserve unsupported input unchanged and let the caller report the risk.
    return undefined;
  }
}
