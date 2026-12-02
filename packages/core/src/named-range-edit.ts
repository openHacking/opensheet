import {
  parseNamedFormula,
  printFormula,
  transformReferences,
  type AST,
} from '@opensheetjs/formula';
import { indexNamedRanges, type FormulaSheet, type NamedRange } from './named-range-model.js';
import { assert, LIMITS } from './types.js';

/** Rewrite a qualified name when its worksheet is renamed or removed. */
export function rewriteNameQualifier(
  node: Extract<AST, { kind: 'name' }>,
  foldedSheetName: string,
  newSheetName: string | null,
): AST {
  if (node.sheet?.toLowerCase() !== foldedSheetName) return node;
  return newSheetName === null
    ? { kind: 'literal', value: { error: '#REF!' } }
    : { ...node, sheet: newSheetName };
}

/** Rewrite references by their binding in the pre-edit revision. */
export function namedRangeReferenceEdit(
  edited: NamedRange,
  newName: string | null,
  before: readonly NamedRange[],
  after: readonly NamedRange[],
  sheets: readonly FormulaSheet[],
) {
  const previous = indexNamedRanges(before, sheets);
  const updated = indexNamedRanges(after, sheets);
  const sheetIds = new Map(sheets.map(({ id, name }) => [name.toLowerCase(), id]));
  const oldKey = edited.name.toUpperCase();
  const newKey = newName?.toUpperCase();
  return (sheetId: string, expression: string): string | undefined => {
    const upper = expression.toUpperCase();
    if (!upper.includes(oldKey) && (newKey === undefined || !upper.includes(newKey)))
      return undefined;
    let ast: AST;
    try {
      ast = parseNamedFormula(expression);
    } catch {
      // An invalid expression has no name bindings to preserve.
      return undefined;
    }
    let changed = false;
    const result = transformReferences(
      ast,
      (ref) => ref,
      undefined,
      (node) => {
        const key = node.name.toUpperCase();
        if (key !== oldKey && key !== newKey) return node;
        const explicit = node.sheet !== undefined;
        const context = explicit ? sheetIds.get(node.sheet!.toLowerCase()) : sheetId;
        if (context === undefined) return node;
        const priorId = previous.resolveId(node.name, context, explicit);
        if (priorId === edited.id) {
          if (newName === null) {
            changed = true;
            return { kind: 'literal', value: { error: '#REF!' } };
          }
          assert(
            updated.resolveId(newName, context, explicit) === edited.id,
            'INVALID_ARGUMENT',
            'The new name is shadowed where it is referenced',
          );
          changed ||= node.name !== newName;
          return { ...node, name: newName };
        }
        if (newName !== null && priorId !== undefined && key === newKey) {
          assert(
            updated.resolveId(node.name, context, explicit) === priorId,
            'INVALID_ARGUMENT',
            'The new name would change an existing reference',
          );
        }
        return node;
      },
    );
    if (!changed) return undefined;
    const text = printFormula(result);
    assert(
      text.length <= LIMITS.text,
      'LIMIT_EXCEEDED',
      'Rewritten formula exceeds the text limit',
    );
    return text;
  };
}
