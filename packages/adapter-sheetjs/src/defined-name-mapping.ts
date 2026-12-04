import { columnName, LIMITS, OpenSheetError, type NamedRange, type Rect } from '@opensheetjs/core';
import {
  isFormulaName,
  parseNamedFormula,
  parseSpreadsheetFormula,
  printFormulaExplicit,
  transformReferences,
} from '@opensheetjs/formula';
import { referencesDefinedName } from './defined-name-scan.js';
import { listSourceRange } from './validation-list.js';
import type { rawWorkbookListNames } from './worksheet-losses.js';

export type XlsxName = {
  Name: string;
  Sheet?: number | null;
  Ref?: string;
  Comment?: string;
  Hidden?: boolean;
};
type IndexedTarget = { sheet: number; range: Rect };
type Entry = { name: string; scope: number | null; target: IndexedTarget | null; index: number };
const MAX_NAMES = 8192;
const MAX_NAME_TEXT = 1_000_000;
const reserved = /^_xl(?:nm|fn|ws)\./i;

export function verifiedListNames(
  parsed: readonly XlsxName[],
  raw: NonNullable<ReturnType<typeof rawWorkbookListNames>>,
  sheetNames: readonly string[],
) {
  const expression = (ref: string) => ref.trim().replace(/^=/, '');
  const sheets = new Map(sheetNames.map((name, i) => [name.toUpperCase(), i]));
  if (
    sheets.size !== sheetNames.length ||
    raw.length !== parsed.length ||
    raw.some(({ name, scope, ref }, i) => {
      const item = parsed[i];
      return (
        item.Name !== name ||
        (item.Sheet ?? null) !== scope ||
        typeof item.Ref !== 'string' ||
        expression(item.Ref) !== expression(ref)
      );
    })
  )
    return;
  const definitions = new Map<string, ReturnType<typeof listSourceRange>>();
  const key = (scope: number | null, name: string) => `${scope ?? 'global'}:${name.toUpperCase()}`;
  for (const { name, scope, ref, callable } of raw) {
    const id = key(scope, name);
    const target =
      !definitions.has(id) && !callable && isFormulaName(name) && !reserved.test(name)
        ? listSourceRange(expression(ref))
        : undefined;
    definitions.set(id, target?.sheet ? target : undefined);
  }
  return (formula: string, sheetIndex: number) => {
    if (formula.length > 512) return;
    try {
      const name = parseNamedFormula(formula);
      if (name.kind !== 'name') return;
      const qualifier = name.sheet?.toUpperCase();
      if (qualifier !== undefined) {
        if (/[\[\]:]/.test(qualifier)) return;
        const scope = sheets.get(qualifier);
        return scope === undefined ? undefined : definitions.get(key(scope, name.name));
      }
      const local = key(sheetIndex, name.name);
      return definitions.has(local)
        ? definitions.get(local)
        : definitions.get(key(null, name.name));
    } catch {
      return;
    }
  };
}

function readTarget(
  input: unknown,
  sheets: ReadonlyMap<string, number>,
): IndexedTarget | null | undefined {
  if (typeof input !== 'string' || input.length > 512) return;
  if (/^=?#REF!$/i.test(input.trim())) return null;
  try {
    const rule = parseNamedFormula(input.trim());
    if (rule.kind !== 'ref' && rule.kind !== 'range') return;
    const [start, end] = rule.kind === 'range' ? [rule.start, rule.end] : [rule, rule];
    if (
      !start.sheet ||
      /[\[\]:]/.test(start.sheet) ||
      (end.sheet && end.sheet.toUpperCase() !== start.sheet.toUpperCase())
    )
      return;
    if (!start.absoluteRow || !start.absoluteColumn || !end.absoluteRow || !end.absoluteColumn)
      return;
    const sheet = sheets.get(start.sheet.toUpperCase());
    const range = {
      startRow: Math.min(start.row, end.row),
      startColumn: Math.min(start.column, end.column),
      endRow: Math.max(start.row, end.row) + 1,
      endColumn: Math.max(start.column, end.column) + 1,
    };
    if (sheet !== undefined && range.endRow <= LIMITS.rows && range.endColumn <= LIMITS.columns)
      return { sheet, range };
  } catch {
    // Formula names, external targets and disjoint ranges require a different model.
  }
}

export function planDefinedNameImport(input: readonly XlsxName[], sheetNames: readonly string[]) {
  if (input.length > MAX_NAMES) return undefined;
  const sheets = new Map(
    sheetNames.flatMap((name, index) =>
      typeof name === 'string' ? [[name.toUpperCase(), index] as const] : [],
    ),
  );
  const scopes = new Map<number | null, Map<string, Entry | undefined>>();
  let text = 0;
  for (const [index, item] of input.entries()) {
    if (item.Name.length > 255) continue;
    const scope = item.Sheet ?? null;
    if (scope !== null && (!Number.isInteger(scope) || scope < 0 || scope >= sheetNames.length))
      continue;
    const key = item.Name.toUpperCase();
    const definitions = scopes.get(scope) ?? new Map<string, Entry | undefined>();
    scopes.set(scope, definitions);
    const target = readTarget(item.Ref, sheets);
    if (
      definitions.has(key) ||
      !isFormulaName(item.Name) ||
      reserved.test(item.Name) ||
      target === undefined ||
      (text += item.Name.length) > MAX_NAME_TEXT
    ) {
      definitions.set(key, undefined);
      continue;
    }
    definitions.set(key, { name: item.Name, scope, target, index });
  }
  const kept = [...scopes.values()].flatMap((scope) =>
    [...scope.values()].filter((item) => item !== undefined),
  );
  const global = scopes.get(null) ?? new Map<string, Entry | undefined>();
  const dimensions: Array<{ rows: number; columns: number }> = sheetNames.map(() => ({
    rows: 0,
    columns: 0,
  }));
  for (const entry of kept) {
    if (!entry.target) continue;
    const { sheet, range } = entry.target;
    dimensions[sheet].rows = Math.max(dimensions[sheet].rows, range.endRow);
    dimensions[sheet].columns = Math.max(dimensions[sheet].columns, range.endColumn);
  }
  const qualified = new Map(
    [...sheets.entries()].map(([name, index]) => {
      const local = scopes.get(index);
      const dropped = new Set([...(local ?? [])].filter(([, entry]) => !entry).map(([key]) => key));
      for (const key of global.keys()) if (!local?.has(key)) dropped.add(key);
      return [name, dropped];
    }),
  );
  const rejected = sheetNames.map((_, index) => {
    const local = scopes.get(index);
    const unqualified = new Set(
      [...global].filter(([key, entry]) => !entry && !local?.has(key)).map(([key]) => key),
    );
    for (const [key, entry] of local ?? []) if (!entry) unqualified.add(key);
    return unqualified;
  });
  const shadowed = sheetNames.map(
    (_, index) =>
      new Set(
        [...(scopes.get(index) ?? [])]
          .filter(([key, entry]) => !entry && global.get(key))
          .map(([key]) => key),
      ),
  );
  return {
    dimensions,
    dropped: input.length - kept.length,
    comments: kept.filter((entry) => input[entry.index].Comment).length,
    hidden: kept.filter((entry) => input[entry.index].Hidden).length,
    materialize(sheetIds: readonly string[]): NamedRange[] {
      return kept
        .sort((a, b) => a.index - b.index)
        .map(({ index, name, scope, target }) => ({
          id: `xlsx-name-${index}`,
          name,
          scopeSheetId: scope === null ? null : sheetIds[scope],
          target: target && { sheetId: sheetIds[target.sheet], range: target.range },
        }));
    },
    referencesDropped(expression: string, sheet: number) {
      return referencesDefinedName(expression, rejected[sheet], undefined, qualified, false);
    },
    preventShadowFallback(expression: string, sheet: number): string {
      if (!shadowed[sheet].size) return expression;
      let ast;
      try {
        ast = parseSpreadsheetFormula(expression, true);
      } catch {
        return expression;
      }
      let changed = false;
      const result = transformReferences(
        ast,
        (ref) => ref,
        undefined,
        (node) => {
          const key = node.name.toUpperCase();
          if (node.sheet === undefined && shadowed[sheet].has(key)) {
            changed = true;
            return { kind: 'literal', value: { error: '#NAME?' } };
          }
          return node;
        },
      );
      // A formula that cannot fit after rewriting still must not bind to the global name.
      const rewritten = changed ? printFormulaExplicit(result) : expression;
      return rewritten.length <= LIMITS.text ? rewritten : '#NAME?';
    },
  };
}

export function exportDefinedNames(
  names: readonly NamedRange[],
  sheetIds: readonly string[],
  sheetNames: readonly string[],
): XlsxName[] {
  const index = new Map(sheetIds.map((id, position) => [id, position]));
  const cell = (row: number, column: number) => `$${columnName(column)}$${row + 1}`;
  return names.map(({ name, scopeSheetId, target }) => {
    if (reserved.test(name))
      throw new OpenSheetError(
        'UNSUPPORTED_FEATURE',
        'An OpenSheet name uses a reserved XLSX prefix',
      );
    let Ref = '#REF!';
    if (target) {
      const sheet = sheetNames[index.get(target.sheetId)!];
      const { startRow, startColumn, endRow, endColumn } = target.range;
      const start = cell(startRow, startColumn);
      const end = cell(endRow - 1, endColumn - 1);
      Ref = `'${sheet.replace(/'/g, "''")}'!${start}${end === start ? '' : `:${end}`}`;
    }
    return {
      Name: name,
      Ref,
      ...(scopeSheetId === null ? {} : { Sheet: index.get(scopeSheetId)! }),
    };
  });
}
