import { OpenSheetError, type CellCursor, type Selection, type Workbook } from '@opensheetjs/core';
import { CELL_LINE_HEIGHT, CELL_TEXT_PADDING, cellFont, wrapCellText } from './cell-text.js';
import { GridSelection } from './selection.js';

type MeasureOptions = { signal: AbortSignal; isCurrent: () => boolean };

export function measureColumnWidths(book: Workbook, selection: Selection, options: MeasureOptions) {
  return measureSizes(book, selection, 'column', options);
}

export function measureRowHeights(book: Workbook, selection: Selection, options: MeasureOptions) {
  return measureSizes(book, selection, 'row', options);
}

async function measureSizes(
  book: Workbook,
  selection: Selection,
  axis: 'row' | 'column',
  { signal, isCurrent }: MeasureOptions,
): Promise<Map<number, number>> {
  const { sheetId, ...range } = selection;
  const context = document.createElement('canvas').getContext('2d');
  if (!context)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Canvas text measurement is unavailable.');
  const sheet = book.sheetData(sheetId);
  const rectangles = sheet.merges;
  const merges = rectangles.length ? new GridSelection(selection, () => rectangles) : undefined;
  const sizes = new Map<number, number>();
  const limitError = () =>
    new OpenSheetError('LIMIT_EXCEEDED', `Select a smaller range to fit its ${axis}s.`);
  const fittingRows = axis === 'row';
  let cursor: CellCursor | undefined;
  let scannedCells = 0;
  let textUnits = 0;
  let measuredLines = 0;
  let wrapProbes = 0;
  let wrapUnits = 0;
  const measureWrap = (text: string) => {
    wrapUnits += text.length;
    if (++wrapProbes > 200_000 || wrapUnits > 8 * 1024 * 1024) throw limitError();
    return context.measureText(text).width;
  };
  const assertCurrent = () => {
    signal.throwIfAborted();
    if (!isCurrent())
      throw new OpenSheetError('REVISION_CONFLICT', 'Workbook changed. Select the range again.');
  };
  assertCurrent();
  do {
    const result = await book.scanCells(sheetId, {
      range,
      cursor,
      fields: ['display', 'style'],
      limit: 256,
      signal,
    });
    assertCurrent();
    cursor = result.cursor;
    scannedCells += result.cells.length;
    if (scannedCells > 20_000) throw limitError();
    for (const { row, column, display, style = {} } of result.cells) {
      const index = fittingRows ? row : column;
      const current = sizes.get(index);
      if (!display || current === 2000 || merges?.mergeAt(row, column)) continue;
      const fontSize = style.fontSize ?? 13;
      if (fittingRows) {
        const metadata = sheet.columns[sheet.columnOrder[column]];
        const width = metadata?.size ?? 128;
        if (metadata?.hidden || width <= 0) continue;
        const lineHeight = fontSize * CELL_LINE_HEIGHT;
        let lines = 1;
        if (style.wrap) {
          textUnits += Math.min(display.length, 4096);
          if (textUnits > 4 * 1024 * 1024) throw limitError();
          context.font = cellFont(style, fontSize);
          lines = wrapCellText(display, width, Math.ceil(2000 / lineHeight), measureWrap).length;
        }
        if (lines) {
          // Include the grid's space above and below the baselines and its vertical clip inset.
          const height = Math.ceil((lines + 0.2) * lineHeight + 2);
          sizes.set(index, Math.min(2000, Math.max(current ?? 30, height)));
        }
        continue;
      }
      textUnits += display.length;
      if (textUnits > 4 * 1024 * 1024) throw limitError();
      context.font = cellFont(style, fontSize);
      const lines = style.wrap ? display.split(/\r?\n/) : [display.replace(/\r?\n/g, ' ')];
      let width = current ?? 20;
      for (const line of lines) {
        if (!line) continue;
        if (++measuredLines > 40_000) throw limitError();
        width = Math.min(
          2000,
          Math.max(width, Math.ceil(context.measureText(line).width + 2 * CELL_TEXT_PADDING)),
        );
        if (width === 2000) break;
      }
      sizes.set(index, width);
    }
  } while (cursor);
  return sizes;
}
