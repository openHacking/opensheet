import { assert, LIMITS, rectSchema, type Rect } from './types.js';
import { validationRuleSchema, type ValidationRule } from './validation-rule.js';
import { transformValidationRange } from './validation-range.js';
import { transformDeletedFormulaRange } from './deleted-formula-range.js';
import { rewriteNameQualifier } from './named-range-edit.js';
import {
  offsetFormula,
  parseFormula,
  parseNamedFormula,
  printFormula,
  transformReferences,
} from '@opensheetjs/formula';

/** A worksheet validation rule and its zero-based, half-open range. */
export type ValidationEntry = { id: string; range: Rect; rule: ValidationRule };
export const MAX_VALIDATION_RULES = 1024;
export const validationEntriesSchema = z
  .array(
    z
      .object({
        id: z.string().min(1).max(100),
        range: rectSchema.strict(),
        rule: validationRuleSchema,
      })
      .strict(),
  )
  .max(MAX_VALIDATION_RULES);
const MAX_METADATA_WORK = 1_000_000;

export function validateValidationEntries(
  input: unknown,
  rows: number,
  columns: number,
  names = false,
): ValidationEntry[] {
  assert(
    Number.isInteger(rows) &&
      rows > 0 &&
      rows <= LIMITS.rows &&
      Number.isInteger(columns) &&
      columns > 0 &&
      columns <= LIMITS.columns,
    'INVALID_ARGUMENT',
    'Invalid validation dimensions',
  );
  assert(
    Array.isArray(input) && input.length <= MAX_VALIDATION_RULES,
    'LIMIT_EXCEEDED',
    'Too many validation rules',
  );
  const ids = new Set<string>();
  const parsedFormulas = new Set<string>();
  let work = input.length;
  for (const item of input) {
    assert(
      item &&
        typeof item === 'object' &&
        !Array.isArray(item) &&
        Object.keys(item).every((key) => ['id', 'range', 'rule'].includes(key)),
      'INVALID_ARGUMENT',
      'Invalid validation entry',
    );
    const { id, range, rule } = item as Record<string, any>;
    assert(
      typeof id === 'string' && id.length > 0 && id.length <= 100 && !ids.has(id),
      'INVALID_ARGUMENT',
      'Invalid validation rule range or identity',
    );
    ids.add(id);
    assert(
      rectSchema.strict().safeParse(range).success &&
        range.endRow > range.startRow &&
        range.endColumn > range.startColumn &&
        range.endRow <= rows &&
        range.endColumn <= columns,
      'INVALID_ARGUMENT',
      'Invalid validation rule range or identity',
    );
    if (rule?.kind === 'list' && Array.isArray(rule.values)) {
      assert(rule.values.length <= 1000, 'LIMIT_EXCEEDED', 'Validation list exceeds item budget');
      for (const value of rule.values) {
        work += typeof value === 'string' ? value.length + 1 : 1;
        assert(work <= MAX_METADATA_WORK, 'LIMIT_EXCEEDED', 'Validation work budget exceeded');
      }
    }
    if (rule?.kind === 'formula' && typeof rule.expression === 'string') {
      work += rule.expression.length;
      assert(work <= MAX_METADATA_WORK, 'LIMIT_EXCEEDED', 'Validation work budget exceeded');
    }
    assert(
      validationRuleSchema.safeParse(rule).success,
      'INVALID_ARGUMENT',
      'Invalid validation rule',
    );
    if (rule.kind === 'formula' && !parsedFormulas.has(rule.expression)) {
      try {
        (names ? parseNamedFormula : parseFormula)(rule.expression);
      } catch {
        assert(false, 'INVALID_ARGUMENT', 'Invalid validation formula syntax');
      }
      parsedFormulas.add(rule.expression);
    }
  }
  return structuredClone(input) as ValidationEntry[];
}

/** Rewrite explicit references in a worksheet rule formula after rename or removal. */
export function ruleSheetFormulaRewriter(oldName: string, newName: string | null, names: boolean) {
  assert(
    oldName && (newName === null || newName),
    'INVALID_ARGUMENT',
    'Missing validation sheet name',
  );
  const name = oldName.toLowerCase();
  return (expression: string) => {
    try {
      let changed = false;
      const ast = transformReferences(
        (names ? parseNamedFormula : parseFormula)(expression),
        (ref) => {
          if (ref.sheet?.toLowerCase() !== name) return ref;
          changed = true;
          return newName === null ? null : { ...ref, sheet: newName };
        },
        undefined,
        (node) => {
          const next = rewriteNameQualifier(node, name, newName);
          changed ||= next !== node;
          return next;
        },
      );
      return changed ? printFormula(ast) : expression;
    } catch {
      assert(false, 'UNSUPPORTED_FEATURE', 'Validation formula cannot safely be rewritten');
    }
  };
}

/** Update explicit references after a worksheet rename or removal. */
export function rewriteValidationSheetReferences(
  input: unknown,
  rows: number,
  columns: number,
  oldName: string,
  newName: string | null,
  names = false,
): ValidationEntry[] {
  const rewrite = ruleSheetFormulaRewriter(oldName, newName, names);
  const entries = validateValidationEntries(input, rows, columns, names);
  for (const { rule } of entries) {
    if (rule.kind === 'formula') rule.expression = rewrite(rule.expression);
  }
  return validateValidationEntries(entries, rows, columns, names);
}

/** Share axis geometry and formula relocation across validation and conditional formatting. */
export function worksheetRuleAxisEdit(
  rows: number,
  columns: number,
  axis: 'row' | 'column',
  operation: 'insert' | 'delete',
  index: number,
  count: number,
  sheetName?: string,
  editedSheet?: { name: string; axisLength: number },
  names = false,
) {
  assert(
    !editedSheet || (sheetName && editedSheet.name),
    'INVALID_ARGUMENT',
    'Missing validation sheet name',
  );
  const targetName = (editedSheet?.name ?? sheetName)?.toLowerCase();
  const local = !editedSheet || sheetName?.toLowerCase() === targetName;
  const axisLength = local ? (axis === 'row' ? rows : columns) : editedSheet!.axisLength;
  // Validate the operation even when the collection is empty.
  const sample: Rect = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
  transformValidationRange(sample, axis, operation, index, count, axisLength);
  const rewriteRange = (range: Rect) =>
    local ? transformValidationRange(range, axis, operation, index, count, axisLength) : range;
  const rewriteFormula = (expression: string, originalRange: Rect) => {
    assert(sheetName, 'INVALID_ARGUMENT', 'Validation formula rewrite requires a sheet name');
    const coordinate = axis === 'row' ? 'row' : 'column';
    const origin = axis === 'row' ? originalRange.startRow : originalRange.startColumn;
    // Re-anchor to the first surviving member if the old origin was removed.
    const delta =
      local && operation === 'delete' && origin >= index && origin < index + count
        ? index + count - origin
        : 0;
    try {
      const source = delta
        ? offsetFormula(
            expression,
            axis === 'row' ? delta : 0,
            axis === 'column' ? delta : 0,
            names,
          )
        : expression;
      let changed = delta !== 0;
      const rewriteReference: Parameters<typeof transformReferences>[1] = (ref) => {
        if ((ref.sheet ?? sheetName).toLowerCase() !== targetName) return ref;
        const position = ref[coordinate];
        if (position < index) return ref;
        changed = true;
        if (operation === 'insert') return { ...ref, [coordinate]: position + count };
        return position < index + count ? null : { ...ref, [coordinate]: position - count };
      };
      const rewritten = transformReferences(
        (names ? parseNamedFormula : parseFormula)(source),
        rewriteReference,
        operation === 'delete'
          ? (start, end) => {
              if (
                (start.sheet ?? sheetName).toLowerCase() !== targetName ||
                (end.sheet ?? sheetName).toLowerCase() !== targetName
              ) {
                const first = rewriteReference(start),
                  last = rewriteReference(end);
                return first && last ? [first, last] : null;
              }
              const range = transformDeletedFormulaRange(start, end, axis, index, count);
              if (
                !range ||
                range[0][coordinate] !== start[coordinate] ||
                range[1][coordinate] !== end[coordinate]
              )
                changed = true;
              return range;
            }
          : undefined,
      );
      return changed ? printFormula(rewritten) : source;
    } catch {
      assert(false, 'UNSUPPORTED_FEATURE', 'Validation formula cannot safely be rewritten');
    }
  };
  const delta = local ? (operation === 'insert' ? count : -count) : 0;
  return {
    rows: rows + (axis === 'row' ? delta : 0),
    columns: columns + (axis === 'column' ? delta : 0),
    rewriteRange,
    rewriteFormula,
  };
}

/** Apply insertion/deletion to every range while retaining rule identity and order. */
export function transformValidationEntries(
  input: unknown,
  rows: number,
  columns: number,
  axis: 'row' | 'column',
  operation: 'insert' | 'delete',
  index: number,
  count: number,
  sheetName?: string,
  editedSheet?: { name: string; axisLength: number },
  names = false,
): ValidationEntry[] {
  const entries = validateValidationEntries(input, rows, columns, names);
  const edit = worksheetRuleAxisEdit(
    rows,
    columns,
    axis,
    operation,
    index,
    count,
    sheetName,
    editedSheet,
    names,
  );
  const transformed = entries.flatMap((entry) => {
    const range = edit.rewriteRange(entry.range);
    if (!range) return [];
    const rule = entry.rule;
    if (rule.kind === 'formula')
      rule.expression = edit.rewriteFormula(rule.expression, entry.range);
    return [{ ...entry, range }];
  });
  return validateValidationEntries(transformed, edit.rows, edit.columns, names);
}
import { z } from 'zod';
