import { assert, LIMITS, type CellRecord, type WorkbookSnapshot } from './types.js';

export function replacementSheets(snapshot: WorkbookSnapshot, sheetId: string, scope: unknown) {
  const sheet = snapshot.sheets.find(({ id }) => id === sheetId);
  assert(sheet, 'INVALID_ARGUMENT', 'Unknown sheet');
  if (scope !== 'visibleWorksheets') return [sheet];
  const byId = new Map(snapshot.sheets.map((item) => [item.id, item]));
  return snapshot.sheetOrder.flatMap((id) => {
    const item = byId.get(id);
    return item && !item.hidden && !item.veryHidden ? [item] : [];
  });
}

/** Map offsets in expanded lowercase text to the original UTF-16 offsets. */
function originalOffsets(value: string, length: number): Uint32Array {
  const offsets = new Uint32Array(length + 1);
  let original = 0;
  let folded = 0;
  for (const point of value) {
    const width = point.toLowerCase().length;
    for (let i = 0; i < width; i++) {
      offsets[folded + i] = original + (width === point.length ? i : 0);
    }
    folded += width;
    original += point.length;
  }
  offsets[folded] = original;
  return offsets;
}

export function createTextReplacement(
  query: string,
  replacement: string,
  { caseSensitive = true, wholeCell = false }: { caseSensitive?: boolean; wholeCell?: boolean },
) {
  const normalize = (value: string) => (caseSensitive ? value : value.toLowerCase());
  const needle = normalize(query);
  const noOp = caseSensitive && query === replacement;
  const matches = (value: string) =>
    !noOp && (wholeCell ? normalize(value) === needle : normalize(value).includes(needle));

  const scan = (value: string, visit?: (start: number, end: number) => void) => {
    if (noOp) return false;
    const text = normalize(value);
    if (wholeCell) {
      if (text !== needle || value === replacement) return false;
      visit?.(0, value.length);
      return true;
    }
    let position = text.indexOf(needle);
    if (position === -1) return false;
    // Default Unicode lowercasing can expand a code point. Never replace only
    // part of its lowercase mapping or shift the surrounding source text.
    const offsets = text.length === value.length ? undefined : originalOffsets(value, text.length);
    let length = value.length;
    let changed = false;
    while (position !== -1) {
      const start = offsets?.[position] ?? position;
      let next = position + needle.length;
      if (offsets) {
        const last = offsets[next - 1];
        while (next < text.length && offsets[next] === last) next++;
      }
      const end = offsets?.[next] ?? next;
      if (end - start !== replacement.length || !value.startsWith(replacement, start)) {
        length += replacement.length - (end - start);
        changed = true;
        visit?.(start, end);
      }
      position = text.indexOf(needle, next);
    }
    assert(length <= LIMITS.text, 'LIMIT_EXCEEDED', 'Replacement exceeds the text limit');
    return changed;
  };

  return {
    noOp,
    matches,
    inspect: (value: string) =>
      caseSensitive && (wholeCell || replacement.length <= query.length)
        ? matches(value)
        : scan(value),
    apply(value: string): string | undefined {
      if (wholeCell) return scan(value) ? replacement : undefined;
      if (caseSensitive && replacement.length <= query.length)
        return matches(value) ? value.replaceAll(query, () => replacement) : undefined;
      const parts: string[] = [];
      let copied = 0;
      if (
        !scan(value, (start, end) => {
          parts.push(value.slice(copied, start), replacement);
          copied = end;
        })
      )
        return;
      parts.push(value.slice(copied));
      return parts.join('');
    },
  };
}

export type TextReplacement = ReturnType<typeof createTextReplacement>;

/** Check every input before mutating any record, including the snapshot reducer's inputs. */
export function replaceTextInputs(cells: readonly CellRecord[], replacement: TextReplacement) {
  for (const cell of cells) {
    if (cell.input.type === 'string') replacement.inspect(cell.input.value);
  }
  for (const cell of cells) {
    if (cell.input.type !== 'string') continue;
    const value = replacement.apply(cell.input.value);
    if (value === undefined) continue;
    cell.input = { type: 'string', value };
  }
}
