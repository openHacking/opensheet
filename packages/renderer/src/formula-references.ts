import {
  formulaDraftReferenceSpans,
  formulaReferenceSpanAt,
  formulaReferenceSpans,
  type FormulaDraftReferenceSpan,
  type NamedRange,
  type Selection,
  type Workbook,
} from '@opensheetjs/core';

type ResolvedReference = { start: number; end: number; selection: Selection };
type NameIndex = Map<string, Map<string | null, NamedRange>>;
type CachedNames = { revision: number; names?: NameIndex; pending: Promise<NameIndex | undefined> };
const nameIndexes = new WeakMap<Workbook, CachedNames>();

export function namesAtRevision(book: Workbook) {
  const revision = book.revision;
  const existing = nameIndexes.get(book);
  if (existing?.revision === revision) return existing;
  const entry: CachedNames = {
    revision,
    pending: book.getNamedRanges().then(
      (names) => {
        const scopes: NameIndex = new Map();
        for (const definition of names.sort((a, b) => a.name.localeCompare(b.name))) {
          const key = definition.name.toUpperCase();
          const scope = scopes.get(key) ?? new Map<string | null, NamedRange>();
          scope.set(definition.scopeSheetId, definition);
          scopes.set(key, scope);
        }
        entry.names = scopes;
        return scopes;
      },
      () => {
        if (nameIndexes.get(book) === entry) nameIndexes.delete(book);
        return undefined;
      },
    ),
  };
  nameIndexes.set(book, entry);
  return entry;
}

const colors = ['#2563eb', '#d97706', '#9333ea', '#be123c'];
export const formulaReferenceColor = (index: number) => colors[index % colors.length];

/** Cycle selected A1 reference endpoints through relative and absolute modes. */
export function cycleFormulaReference(source: string, start: number, end: number) {
  if (
    !Number.isInteger(start) ||
    !Number.isInteger(end) ||
    start < 0 ||
    end < start ||
    end > source.length
  )
    return undefined;
  const span = formulaReferenceSpanAt(source, start, end);
  if (!span) return undefined;
  const text = source.slice(span.start, span.end);
  const tail = text.slice(text.lastIndexOf('!') + 1);
  const tailStart = span.end - tail.length;
  const references = [...tail.matchAll(/\$?[A-Za-z]{1,3}\$?[1-9]\d*/g)].map((match) => ({
    start: tailStart + match.index,
    end: tailStart + match.index + match[0].length,
    text: match[0],
  }));
  const selected = references.filter((ref) =>
    start === end ? start >= ref.start && start <= ref.end : start < ref.end && end > ref.start,
  );
  if (!selected.length) return undefined;
  const first = selected[0].start,
    last = selected[selected.length - 1].end;
  let replacement = '',
    cursor = first;
  for (const ref of selected) {
    replacement += source.slice(cursor, ref.start);
    const match = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)$/.exec(ref.text)!;
    const columnAbsolute = !!match[1],
      rowAbsolute = !!match[3];
    // A1 -> $A$1 -> A$1 -> $A1 -> A1.
    const nextColumn = !columnAbsolute;
    const nextRow = columnAbsolute === rowAbsolute;
    replacement += `${nextColumn ? '$' : ''}${match[2]}${nextRow ? '$' : ''}${match[4]}`;
    cursor = ref.end;
  }
  if (source.length - (last - first) + replacement.length > 32767) return undefined;
  return { start: first, end: last, text: replacement };
}

/** Whether an incomplete formula can accept a reference at this UTF-16 offset. */
export function canInsertFormulaReference(source: string, start: number): boolean {
  if (
    !source.startsWith('=') ||
    source.length > 32767 ||
    !Number.isInteger(start) ||
    start < 1 ||
    start > source.length
  )
    return false;
  let quote = '';
  for (let i = 1; i < start; i++) {
    const ch = source[i]!;
    if (quote) {
      if (ch === quote) {
        if (source[i + 1] === quote && i + 1 < start) i++;
        else quote = '';
      }
    } else if (ch === '"' || ch === "'") quote = ch;
  }
  return !quote && /[=,+\-*/^&<>(:]$/.test(source.slice(0, start).trimEnd());
}

/** Resolve bounded draft hints against a workbook without reading cell contents. */
export function resolveFormulaReferences(
  book: Workbook,
  originSheetId: string,
  source: string,
): Selection[] {
  return resolveFormulaReferenceSpans(book, originSheetId, source).map(
    ({ selection }) => selection,
  );
}

export function resolveFormulaReferenceSpans(
  book: Workbook,
  originSheetId: string,
  source: string,
) {
  return resolveSpans(book, originSheetId, formulaReferenceSpans(source));
}

function resolveSpans(
  book: Workbook,
  originSheetId: string,
  hints: FormulaDraftReferenceSpan[],
  names?: NameIndex,
): ResolvedReference[] {
  if (!hints.length) return [];
  const sheets = new Map(book.getSheets().map((sheet) => [sheet.name.toLowerCase(), sheet]));
  const origin = book.getSheetById(originSheetId);
  const result: ResolvedReference[] = [];
  for (const hint of hints) {
    const sheet = hint.sheet === undefined ? origin : sheets.get(hint.sheet.toLowerCase());
    if (!sheet) continue;
    if ('name' in hint) {
      const scope = names?.get(hint.name.toUpperCase());
      const entry =
        scope?.get(sheet.id) ?? (hint.sheet === undefined ? scope?.get(null) : undefined);
      if (entry?.target)
        result.push({
          start: hint.start,
          end: hint.end,
          selection: { ...entry.target.range, sheetId: entry.target.sheetId },
        });
      continue;
    }
    if (hint.endRow > sheet.rowCount || hint.endColumn > sheet.columnCount) continue;
    result.push({
      start: hint.start,
      end: hint.end,
      selection: {
        sheetId: sheet.id,
        startRow: hint.startRow,
        endRow: hint.endRow,
        startColumn: hint.startColumn,
        endColumn: hint.endColumn,
      },
    });
  }
  return result;
}

/** Resolve previews in draft order, sharing one name lookup per workbook revision. */
export class FormulaReferencePreview {
  private nameRequest?: CachedNames;
  private renderNames?: (names: NameIndex) => void;

  clear() {
    this.renderNames = undefined;
  }

  update(
    book: Workbook,
    sheetId: string,
    source: string,
    render: (references: ResolvedReference[]) => void,
    isEditing: () => boolean,
  ) {
    this.clear();
    if (!book.usesNamedFormulas()) {
      render(resolveFormulaReferenceSpans(book, sheetId, source));
      return;
    }
    const revision = book.revision;
    const hints = formulaDraftReferenceSpans(source);
    const names = hints.some((hint) => 'name' in hint) ? namesAtRevision(book) : undefined;
    render(resolveSpans(book, sheetId, hints, names?.names));
    if (!names || names.names) return;
    this.renderNames = (resolved) => {
      if (revision === book.revision && isEditing())
        render(resolveSpans(book, sheetId, hints, resolved));
    };
    if (this.nameRequest === names) return;
    this.nameRequest = names;
    void names.pending.then((resolved) => {
      if (this.nameRequest !== names) return;
      this.nameRequest = undefined;
      const renderNames = this.renderNames;
      this.clear();
      if (resolved) renderNames?.(resolved);
    });
  }
}
