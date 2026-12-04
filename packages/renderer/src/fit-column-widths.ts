import { OpenSheetError, type CellCursor, type Selection, type Workbook } from '@opensheetjs/core';
import { CELL_TEXT_PADDING, cellFont } from './cell-text.js';
import { GridSelection } from './selection.js';

export async function measureColumnWidths(
  book: Workbook,
  selection: Selection,
  { signal, isCurrent }: { signal: AbortSignal; isCurrent: () => boolean },
): Promise<Map<number, number>> {
  const { sheetId, ...range } = selection;
  const context = document.createElement('canvas').getContext('2d');
  if (!context)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Canvas text measurement is unavailable.');
  const rectangles = book.sheetData(sheetId).merges;
  const merges = rectangles.length ? new GridSelection(selection, () => rectangles) : undefined;
  const widths = new Map<number, number>();
  let cursor: CellCursor | undefined;
  let scannedCells = 0;
  let textUnits = 0;
  let measuredLines = 0;
  do {
    if (!isCurrent())
      throw new OpenSheetError('REVISION_CONFLICT', 'Selection or workbook changed.');
    const result = await book.scanCells(sheetId, {
      range,
      cursor,
      fields: ['display', 'style'],
      limit: 256,
      signal,
    });
    signal.throwIfAborted();
    cursor = result.cursor;
    scannedCells += result.cells.length;
    if (scannedCells > 20_000)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Select a smaller range to fit its columns.');
    for (const { row, column, display, style = {} } of result.cells) {
      if (!display || widths.get(column) === 2000 || merges?.mergeAt(row, column)) continue;
      textUnits += display.length;
      if (textUnits > 4 * 1024 * 1024)
        throw new OpenSheetError('LIMIT_EXCEEDED', 'Select a smaller range to fit its columns.');
      context.font = cellFont(style, style.fontSize ?? 13);
      const lines = style.wrap ? display.split(/\r?\n/) : [display.replace(/\r?\n/g, ' ')];
      let width = widths.get(column) ?? 20;
      for (const line of lines) {
        if (!line) continue;
        if (++measuredLines > 40_000)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Select a smaller range to fit its columns.');
        width = Math.min(
          2000,
          Math.max(width, Math.ceil(context.measureText(line).width + 2 * CELL_TEXT_PADDING)),
        );
        if (width === 2000) break;
      }
      widths.set(column, width);
    }
  } while (cursor);
  signal.throwIfAborted();
  return widths;
}
