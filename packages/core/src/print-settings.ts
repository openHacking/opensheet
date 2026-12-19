import { printSettingsSchema, type PrintSettings } from './print-settings-schema.js';
import { assert, type SheetSnapshot } from './types.js';
import { transformValidationRange } from './validation-range.js';

export function checkPrintAxisBounds(
  start: number,
  end: number,
  repeats: readonly [number, number] | undefined,
  breaks: readonly number[] | undefined,
) {
  if (repeats !== undefined)
    assert(
      Array.isArray(repeats) &&
        repeats.length === 2 &&
        repeats.every(Number.isSafeInteger) &&
        repeats[0] >= 0 &&
        repeats[0] < repeats[1] &&
        (repeats[1] <= start || (repeats[0] === start && repeats[1] <= end)),
      'INVALID_RANGE',
      'Repeated titles must precede or start the print area',
    );
  const bodyStart = Math.max(start, repeats?.[1] ?? start);
  if (breaks !== undefined)
    assert(
      Array.isArray(breaks) &&
        breaks.length <= 200 &&
        Array.from(breaks).every(
          (index) => Number.isSafeInteger(index) && index > bodyStart && index < end,
        ),
      'INVALID_RANGE',
      'Page breaks must be between cells in the print body',
    );
  return bodyStart;
}

export function checkPrintSettings(settings: PrintSettings, rows: number, columns: number) {
  const { range, repeatRows, repeatColumns, rowBreaks, columnBreaks } = settings;
  if (!range) {
    assert(
      !repeatRows && !repeatColumns && !rowBreaks?.length && !columnBreaks?.length,
      'INVALID_RANGE',
      'Set a print area before adding repeated titles or page breaks',
    );
    return;
  }
  assert(
    range.startRow < range.endRow &&
      range.startColumn < range.endColumn &&
      range.endRow <= rows &&
      range.endColumn <= columns,
    'INVALID_RANGE',
    'Print area exceeds sheet dimensions or is empty',
  );
  checkPrintAxisBounds(range.startRow, range.endRow, repeatRows, rowBreaks);
  checkPrintAxisBounds(range.startColumn, range.endColumn, repeatColumns, columnBreaks);
}

export function setSheetPrintSettings(sheet: SheetSnapshot, settings: PrintSettings | null) {
  const next = settings && printSettingsSchema.parse(settings);
  if (next) {
    for (const field of Object.keys(next) as (keyof PrintSettings)[])
      if (next[field] === undefined) delete next[field];
    checkPrintSettings(next, sheet.rowOrder.length, sheet.columnOrder.length);
    for (const field of ['rowBreaks', 'columnBreaks'] as const) {
      const breaks = next[field];
      if (breaks?.length) next[field] = [...new Set(breaks)].sort((a, b) => a - b);
      else delete next[field];
    }
  }
  const configured = next && Object.keys(next).length ? next : undefined;
  if (JSON.stringify(sheet.printSettings) === JSON.stringify(configured)) return false;
  if (configured) sheet.printSettings = configured;
  else delete sheet.printSettings;
  return true;
}

export function transformPrintSettings(
  settings: PrintSettings,
  axis: 'row' | 'column',
  operation: 'insert' | 'delete',
  index: number,
  count: number,
  oldLength: number,
): PrintSettings {
  const range = settings.range;
  if (!range) return settings;
  const revised = transformValidationRange(range, axis, operation, index, count, oldLength);
  if (!revised) {
    const {
      paper,
      orientation,
      pageOrder,
      firstPageNumber,
      cellErrors,
      blackAndWhite,
      scale,
      margins,
      appearance,
      headerFooter,
    } = settings;
    return {
      ...(paper && { paper }),
      ...(orientation && { orientation }),
      ...(pageOrder && { pageOrder }),
      ...(firstPageNumber !== undefined && { firstPageNumber }),
      ...(cellErrors !== undefined && { cellErrors }),
      ...(blackAndWhite !== undefined && { blackAndWhite }),
      ...(scale !== undefined && { scale }),
      ...(margins && { margins }),
      ...(appearance && { appearance }),
      ...(headerFooter && { headerFooter }),
    };
  }
  const row = axis === 'row';
  const start = row ? 'startRow' : 'startColumn';
  const end = row ? 'endRow' : 'endColumn';
  const titles = row ? 'repeatRows' : 'repeatColumns';
  const breaks = row ? 'rowBreaks' : 'columnBreaks';
  const next = { ...settings, range: revised };
  const repeat = settings[titles];
  if (repeat) {
    const mapped = transformValidationRange(
      { ...range, [start]: repeat[0], [end]: repeat[1] },
      axis,
      operation,
      index,
      count,
      oldLength,
    );
    if (mapped) next[titles] = [mapped[start], mapped[end]];
    else delete next[titles];
  }
  const bodyStart = Math.max(revised[start], next[titles]?.[1] ?? revised[start]);
  const moved = (settings[breaks] ?? []).map((position) =>
    operation === 'insert'
      ? position + (position >= index ? count : 0)
      : position - Math.min(count, Math.max(0, position - index)),
  );
  const internal = [
    ...new Set(moved.filter((position) => position > bodyStart && position < revised[end])),
  ];
  if (internal.length) next[breaks] = internal;
  else delete next[breaks];
  return next;
}
