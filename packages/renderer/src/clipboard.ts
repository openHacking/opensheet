import {
  OpenSheetError,
  LIMITS,
  key,
  parseInput,
  offsetFormula,
  type CellInput,
  type Command,
  type Range,
  type Selection,
  type Workbook,
} from '@opensheetjs/core';
import { parseClipboardHTML, type HtmlClipboardCell } from './html-clipboard.js';
import { CLIPBOARD_TEXT_LIMIT, clipboardTextUnits, encodeClipboardText } from './clipboard-text.js';
import { clipboardBatches } from './clipboard-batches.js';
import { rebaseClipboardDate } from './clipboard-date.js';
import { writeWithValidationReview, type ValidationReviewOptions } from './validation-review.js';

export type PasteOptions = ValidationReviewOptions & {
  mode?: 'all' | 'values' | 'formulas' | 'formats';
  baseRevision?: number;
  transpose?: boolean;
  skipBlanks?: boolean;
};
function pasteInput(input: CellInput, options: PasteOptions): CellInput {
  return options.mode === 'values' && input.type === 'formula'
    ? { type: 'string', value: '=' + input.expression }
    : input;
}
function pasteTextInput(text: string, options: PasteOptions, parsed?: CellInput): CellInput {
  return options.mode === 'values' && text.startsWith("'")
    ? { type: 'string', value: text }
    : pasteInput(parsed ?? parseInput(text), options);
}
function pasteAnnotations(cell: HtmlClipboardCell, mode: PasteOptions['mode']) {
  if (mode !== undefined && mode !== 'all') return {};
  return {
    ...(cell.source ? { note: cell.note } : {}),
    ...(cell.link !== undefined ? { link: cell.link } : {}),
  };
}
function executePaste(book: Workbook, command: Command, options: PasteOptions) {
  if (
    options.mode !== undefined &&
    !['all', 'values', 'formulas', 'formats'].includes(options.mode)
  )
    throw new OpenSheetError('INVALID_ARGUMENT', 'Unknown paste mode');
  const input =
    options.baseRevision === undefined
      ? command
      : {
          ...command,
          protocolVersion: 1 as const,
          commandId: crypto.randomUUID(),
          workbookId: book.id,
          baseRevision: options.baseRevision,
        };
  return writeWithValidationReview(
    book,
    () => book.execute(input, { signal: options.signal }),
    options,
  );
}
export function pasteClipboard(
  book: Workbook,
  selected: Selection,
  data: { text: string; html?: string },
  options: PasteOptions = {},
) {
  return data.html
    ? pasteHTML(book, selected, data.html, data.text, options)
    : pasteText(book, selected, data.text, options);
}

// Tile only when the complete selected rectangle is an exact multiple of the source.
function pasteDimensions(selected: Selection, sourceRows: number, sourceColumns: number) {
  const selectedRows = selected.endRow - selected.startRow;
  const selectedColumns = selected.endColumn - selected.startColumn;
  const tile =
    selectedRows >= sourceRows &&
    selectedColumns >= sourceColumns &&
    selectedRows % sourceRows === 0 &&
    selectedColumns % sourceColumns === 0;
  const rows = tile ? selectedRows : sourceRows;
  const columns = tile ? selectedColumns : sourceColumns;
  if (
    rows * columns > LIMITS.rangeCells ||
    selected.startRow + rows > LIMITS.rows ||
    selected.startColumn + columns > LIMITS.columns
  )
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste dimensions are too large');
  return { rows, columns };
}

// A small source can otherwise expand into gigabytes when a long value or note is tiled.
function guardPasteExpansion(
  dimensions: { rows: number; columns: number },
  sourceRows: number,
  sourceColumns: number,
  sourceUnits: number,
) {
  const copies = (dimensions.rows * dimensions.columns) / (sourceRows * sourceColumns);
  if (sourceUnits * copies > 32 * 1024 * 1024)
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Expanded clipboard content is too large');
}

function transposeRows<T>(rows: number, columns: number, read: (row: number, column: number) => T) {
  return Array.from({ length: columns }, (_, column) =>
    Array.from({ length: rows }, (_, row) => read(row, column)),
  );
}

export async function pasteHTML(
  book: Workbook,
  selected: Selection,
  html: string,
  fallbackText = '',
  options: PasteOptions = {},
): Promise<Selection> {
  if (options.signal?.aborted) throw new OpenSheetError('ABORTED', 'Operation cancelled');
  const target = { ...selected };
  const dateSystem = book.metadata.dateSystem;
  const parsed = parseClipboardHTML(html, dateSystem);
  if (!parsed) return pasteText(book, target, fallbackText, options);
  const { rows: source, merges, sourceDateSystem } = parsed;
  const inputFor = (cell: HtmlClipboardCell): CellInput => {
    const input =
      options.mode === 'values' && cell.value
        ? cell.value
        : cell.externalText !== undefined
          ? pasteTextInput(cell.externalText, options, cell.input)
          : pasteInput(cell.input, options);
    if (options.mode === 'values' && input.type === 'error' && input.code === '#LIMIT!')
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Cannot paste an incomplete calculation');
    if (
      options.mode !== 'formats' &&
      input.type === 'number' &&
      sourceDateSystem &&
      cell.style.numberFormat
    ) {
      const value = rebaseClipboardDate(
        input.value,
        cell.style.numberFormat,
        sourceDateSystem,
        dateSystem,
      );
      if (value !== input.value) return { type: 'number', value };
    }
    return input;
  };
  const keepMerges = merges.length > 0 && (options.mode === undefined || options.mode === 'all');
  const sourceRows = source.length;
  const sourceColumns = source[0].length;
  const dimensions = options.transpose
    ? pasteDimensions(target, sourceColumns, sourceRows)
    : pasteDimensions(target, sourceRows, sourceColumns);
  if (!options.skipBlanks) {
    let units = 0;
    for (const row of source) for (const cell of row) units += JSON.stringify(cell).length + 32;
    guardPasteExpansion(dimensions, sourceRows, sourceColumns, units);
  }
  const rows = options.transpose
    ? transposeRows(sourceRows, sourceColumns, (row, column) => source[row][column])
    : source;
  const width = rows[0].length;
  if (
    keepMerges ||
    options.skipBlanks ||
    dimensions.rows !== rows.length ||
    dimensions.columns !== width
  ) {
    const pastedMerges =
      options.transpose && keepMerges
        ? merges.map((merge) => ({
            startRow: merge.startColumn,
            endRow: merge.endColumn,
            startColumn: merge.startRow,
            endColumn: merge.endRow,
          }))
        : merges;
    const merged =
      options.skipBlanks && keepMerges ? new Uint8Array(rows.length * width) : undefined;
    if (merged)
      for (const merge of pastedMerges)
        for (let row = merge.startRow; row < merge.endRow; row++)
          merged.fill(1, row * width + merge.startColumn, row * width + merge.endColumn);
    const cells = rows.flatMap((row, rowIndex) =>
      row.map((cell, column) => {
        if (
          options.skipBlanks &&
          cell.input.type === 'blank' &&
          !merged?.[rowIndex * width + column]
        )
          return null;
        const input = inputFor(cell);
        return {
          ...(options.mode !== 'formats' ? { input } : {}),
          ...(options.mode !== 'formats' && input.type === 'formula' && cell.source
            ? { source: cell.source }
            : {}),
          ...pasteAnnotations(cell, options.mode),
          ...(options.mode === undefined || options.mode === 'all' || options.mode === 'formats'
            ? { style: cell.style }
            : {}),
        };
      }),
    );
    if (options.skipBlanks) {
      const units = cells.reduce((total, cell) => total + JSON.stringify(cell).length + 32, 0);
      guardPasteExpansion(dimensions, rows.length, width, units);
    }
    const range = {
      startRow: target.startRow,
      endRow: target.startRow + dimensions.rows,
      startColumn: target.startColumn,
      endColumn: target.startColumn + dimensions.columns,
    };
    await executePaste(
      book,
      {
        type: 'core.cells.pasteTile',
        payload: {
          sheetId: target.sheetId,
          range,
          rows: rows.length,
          columns: width,
          cells,
          ...(keepMerges ? { merges: pastedMerges } : {}),
        },
      },
      options,
    );
    return { ...target, ...range };
  }
  const cells = Array.from({ length: dimensions.rows }, (_, i) =>
    Array.from({ length: dimensions.columns }, (_, j) => {
      const cell = rows[i % rows.length][j % rows[0].length];
      let input = inputFor(cell);
      if (options.mode !== 'formats' && input.type === 'formula' && cell.source)
        input = {
          type: 'formula',
          expression: offsetFormula(
            input.expression,
            target.startRow + i - cell.source.row,
            target.startColumn + j - cell.source.column,
          ),
        };
      return {
        row: target.startRow + i,
        column: target.startColumn + j,
        ...(options.mode !== 'formats' ? { input } : {}),
        ...pasteAnnotations(cell, options.mode),
        ...(options.mode === undefined || options.mode === 'all' || options.mode === 'formats'
          ? { style: cell.style }
          : {}),
      };
    }),
  ).flat();
  await executePaste(
    book,
    { type: 'core.cells.paste', payload: { sheetId: target.sheetId, cells } },
    options,
  );
  return {
    ...target,
    endRow: target.startRow + dimensions.rows,
    endColumn: target.startColumn + dimensions.columns,
  };
}
export async function copyText(
  range: Range,
  { visibleOnly = false, signal }: { visibleOnly?: boolean; signal?: AbortSignal } = {},
) {
  const { workbook, id } = range.sheet;
  const bounds = { ...range.bounds };
  const revision = workbook.revision;
  const sheet = workbook.sheetData(id);
  const batches = clipboardBatches(workbook, id, bounds);
  const filtered = visibleOnly ? new Set(workbook.filteredRows(id)) : undefined;
  const positions = (start: number, end: number, visible: (index: number) => boolean) => {
    let count = 0;
    const indices = Array.from({ length: end - start }, (_, offset) =>
      visible(start + offset) ? count++ : -1,
    );
    return { indices, count };
  };
  const rowPositions = positions(
    bounds.startRow,
    bounds.endRow,
    (row) => !filtered || (!sheet.rows[sheet.rowOrder[row]]?.hidden && !filtered.has(row)),
  );
  const columnPositions = positions(
    bounds.startColumn,
    bounds.endColumn,
    (column) => !visibleOnly || !sheet.columns[sheet.columnOrder[column]]?.hidden,
  );
  if (!rowPositions.count || !columnPositions.count)
    throw new OpenSheetError('INVALID_RANGE', 'Selection has no visible cells to copy');
  const rows: string[][] = Array.from({ length: rowPositions.count }, () => []);
  const target = {
    startRow: 0,
    endRow: rowPositions.count,
    startColumn: 0,
    endColumn: columnPositions.count,
  };
  let units = 0;
  for (const batch of batches) {
    const visibleRows = rowPositions.indices.slice(
      batch.startRow - bounds.startRow,
      batch.endRow - bounds.startRow,
    );
    const visibleColumns = columnPositions.indices.slice(
      batch.startColumn - bounds.startColumn,
      batch.endColumn - bounds.startColumn,
    );
    if (
      visibleOnly &&
      (!visibleRows.some((row) => row >= 0) || !visibleColumns.some((column) => column >= 0))
    )
      continue;
    const data = await workbook.readRange(id, batch, true, { signal });
    if (data.revision !== revision || workbook.revision !== revision)
      throw new OpenSheetError('REVISION_CONFLICT', 'Workbook changed during copy');
    for (let row = batch.startRow; row < batch.endRow; row++) {
      const outputRow = visibleRows[row - batch.startRow];
      if (outputRow < 0) continue;
      for (let column = batch.startColumn; column < batch.endColumn; column++) {
        const outputColumn = visibleColumns[column - batch.startColumn];
        if (outputColumn < 0) continue;
        const cellKey = key(sheet.rowOrder[row], sheet.columnOrder[column]);
        const value = data.calculated[cellKey];
        if (value && typeof value === 'object' && value.error === '#LIMIT!')
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Cannot copy an incomplete calculation');
        const display = data.display[cellKey] ?? '';
        units += clipboardTextUnits(display, target, outputRow, outputColumn);
        if (units > CLIPBOARD_TEXT_LIMIT)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Copied text is too large');
        rows[outputRow].push(display);
      }
    }
  }
  return encodeClipboardText(rows);
}

export function cutText(
  book: Workbook,
  range: Range,
  write: (text: string) => Promise<void>,
  canClear?: () => boolean,
) {
  return clearAfterClipboard(book, range, async () => write(await copyText(range)), canClear);
}

/** Clear only the captured source after the clipboard accepts its contents. */
export async function clearAfterClipboard(
  book: Workbook,
  range: Range,
  write: () => Promise<void>,
  canClear?: () => boolean,
) {
  const baseRevision = book.revision;
  const bounds = { ...range.bounds };
  const sheetId = range.sheet.id;
  await write();
  if (canClear && !canClear()) throw new OpenSheetError('READ_ONLY', 'Editor is read only');
  await book.execute({
    protocolVersion: 1,
    commandId: crypto.randomUUID(),
    workbookId: book.id,
    baseRevision,
    type: 'core.cells.clear',
    payload: { sheetId, range: bounds, all: false },
  });
}

export function parseClipboardText(text: string): string[][] {
  if (text.length > 2 * 1024 * 1024)
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste is too large');
  const rows: string[][] = [];
  let row: string[] = [],
    cell = '',
    quoted = false,
    closedQuote = false,
    fieldStarted = false,
    width = 0;
  function appendCell() {
    row.push(cell);
    cell = '';
    fieldStarted = false;
    closedQuote = false;
    width = Math.max(width, row.length);
    if (width > LIMITS.columns || (rows.length + 1) * width > LIMITS.rangeCells)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste dimensions are too large');
  }
  function appendRow() {
    rows.push(row);
    row = [];
    if (rows.length > LIMITS.rows)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste has too many rows');
  }
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (closedQuote && c !== '\t' && c !== '\n' && c !== '\r')
      throw new OpenSheetError('INVALID_ARGUMENT', 'Unexpected text after closing quote');
    if (c === '"' && (quoted || (!cell && !fieldStarted))) {
      if (quoted && text[i + 1] === '"') {
        cell += '"';
        i++;
      } else {
        quoted = !quoted;
        if (!quoted) closedQuote = true;
        fieldStarted = true;
      }
    } else if (!quoted && (c === '\t' || c === '\n' || c === '\r')) {
      appendCell();
      if (c !== '\t') {
        appendRow();
        if (c === '\r' && text[i + 1] === '\n') i++;
      }
    } else cell += c;
    if (cell.length > LIMITS.text)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Pasted cell text is too long');
  }
  if (quoted) throw new OpenSheetError('INVALID_ARGUMENT', 'Unclosed quote');
  if (cell || row.length || fieldStarted || !rows.length) {
    appendCell();
    appendRow();
  }
  return rows;
}

export async function pasteText(
  book: Workbook,
  selected: Selection,
  text: string,
  options: PasteOptions = {},
): Promise<Selection> {
  if (options.signal?.aborted) throw new OpenSheetError('ABORTED', 'Operation cancelled');
  const target = { ...selected };
  if (options.mode === 'formats')
    throw new OpenSheetError(
      'UNSUPPORTED_FEATURE',
      'Formats require an HTML table on the clipboard',
    );
  const source = parseClipboardText(text);
  const sourceColumns = source.reduce((width, row) => Math.max(width, row.length), 0);
  const width = options.transpose ? source.length : sourceColumns;
  const height = options.transpose ? sourceColumns : source.length;
  const dimensions = pasteDimensions(target, height, width);
  let units = source.length * sourceColumns * 32;
  for (const row of source) for (const cell of row) units += JSON.stringify(cell).length;
  guardPasteExpansion(dimensions, source.length, sourceColumns, units);
  const rows = options.transpose
    ? transposeRows(source.length, sourceColumns, (row, column) => source[row][column] ?? '')
    : source;
  if (options.skipBlanks || dimensions.rows !== rows.length || dimensions.columns !== width) {
    const cells = rows.flatMap((row) =>
      Array.from({ length: width }, (_, column) => {
        const input = pasteTextInput(row[column] ?? '', options);
        return options.skipBlanks && input.type === 'blank' ? null : { input };
      }),
    );
    const range = {
      startRow: target.startRow,
      endRow: target.startRow + dimensions.rows,
      startColumn: target.startColumn,
      endColumn: target.startColumn + dimensions.columns,
    };
    await executePaste(
      book,
      {
        type: 'core.cells.pasteTile',
        payload: { sheetId: target.sheetId, range, rows: rows.length, columns: width, cells },
      },
      options,
    );
    return { ...target, ...range };
  }
  const cells = Array.from({ length: dimensions.rows }, (_, i) =>
    Array.from({ length: dimensions.columns }, (_, j) => ({
      row: target.startRow + i,
      column: target.startColumn + j,
      input: pasteTextInput(rows[i % rows.length][j % width] ?? '', options),
    })),
  ).flat();
  await executePaste(
    book,
    { type: 'core.cells.paste', payload: { sheetId: target.sheetId, cells } },
    options,
  );
  return {
    ...target,
    endRow: target.startRow + dimensions.rows,
    endColumn: target.startColumn + dimensions.columns,
  };
}
