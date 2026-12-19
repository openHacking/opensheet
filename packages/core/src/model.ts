import { filterFits } from './filter.js';
import { checkPrintSettings } from './print-settings.js';
import {
  snapshotSchema,
  assert,
  LIMITS,
  key,
  uid,
  type WorkbookSnapshot,
  type SheetSnapshot,
  type Rect,
} from './types.js';
import { validateRect } from './address.js';
export function createSheet(name: string, rows = 100, columns = 26): SheetSnapshot {
  assert(
    Number.isInteger(rows) &&
      rows > 0 &&
      rows <= LIMITS.rows &&
      Number.isInteger(columns) &&
      columns > 0 &&
      columns <= LIMITS.columns,
    'LIMIT_EXCEEDED',
    'Invalid sheet dimensions',
  );
  const id = uid('sheet');
  return {
    id,
    name,
    rowOrder: Array.from({ length: rows }, (_, i) => i),
    columnOrder: Array.from({ length: columns }, (_, i) => i),
    nextRowId: rows,
    nextColumnId: columns,
    cells: {},
    rows: {},
    columns: {},
    merges: [],
    freeze: { rows: 0, columns: 0 },
    filter: null,
    hidden: false,
  };
}
export function createSnapshot(
  options: { sheets?: Array<{ name: string; rows?: number; columns?: number }> } = {},
): WorkbookSnapshot {
  const sheets = (options.sheets ?? [{ name: 'Sheet1' }]).map((s) =>
    createSheet(s.name, s.rows, s.columns),
  );
  return validateSnapshot({
    schemaVersion: 3,
    workbookId: uid('wb'),
    revision: 0,
    dateSystem: '1900',
    sheetOrder: sheets.map((s) => s.id),
    sheets,
    styles: {},
    extensions: {},
  });
}
export function validateJSONValue(input: unknown): void {
  // Validate hostile JSON before recursive schemas or object merges.
  const walk = (v: unknown, depth: number) => {
    assert(depth < 32, 'LIMIT_EXCEEDED', 'Snapshot is too complex');
    if (v && typeof v === 'object') {
      for (const [k, x] of Object.entries(v)) {
        assert(
          !['__proto__', 'constructor', 'prototype'].includes(k),
          'INVALID_ARGUMENT',
          'Unsafe object key',
        );
        walk(x, depth + 1);
      }
    }
  };
  walk(input, 0);
}
export function validateSnapshot(input: unknown): WorkbookSnapshot {
  validateJSONValue(input);
  const parsed = snapshotSchema.safeParse(input);
  assert(parsed.success, 'INVALID_ARGUMENT', 'Invalid workbook snapshot');
  const s = parsed.data;
  assert(
    new Set(s.sheetOrder).size === s.sheets.length &&
      s.sheetOrder.length === s.sheets.length &&
      s.sheetOrder.every((id) => s.sheets.some((sh) => sh.id === id)),
    'INVALID_ARGUMENT',
    'Invalid sheet order',
  );
  validateSheetCollection(s.sheets);
  for (const sh of s.sheets) {
    const rows = new Set(sh.rowOrder),
      cols = new Set(sh.columnOrder);
    assert(
      rows.size === sh.rowOrder.length && cols.size === sh.columnOrder.length,
      'INVALID_ARGUMENT',
      'Duplicate row/column identity',
    );
    assert(
      sh.rowOrder.every((id) => id < sh.nextRowId) &&
        sh.columnOrder.every((id) => id < sh.nextColumnId),
      'INVALID_ARGUMENT',
      'Invalid next axis identity',
    );
    for (const [k, c] of Object.entries(sh.cells)) {
      assert(
        rows.has(c.rowId) && cols.has(c.columnId) && k === key(c.rowId, c.columnId),
        'INVALID_ARGUMENT',
        'Invalid cell identity',
      );
      assert(!c.styleId || Object.hasOwn(s.styles, c.styleId), 'INVALID_ARGUMENT', 'Unknown style');
    }
    for (const id of Object.keys(sh.rows))
      assert(rows.has(+id), 'INVALID_ARGUMENT', 'Unknown row metadata');
    for (const id of Object.keys(sh.columns))
      assert(cols.has(+id), 'INVALID_ARGUMENT', 'Unknown column metadata');
    validateSheetDimensions(sh, sh.rowOrder.length, sh.columnOrder.length);
  }
  return s;
}
export function validateSheetCollection(
  sheets: readonly Pick<SheetSnapshot, 'id' | 'name' | 'hidden' | 'veryHidden'>[],
): void {
  assert(
    new Set(sheets.map((sh) => sh.id)).size === sheets.length &&
      new Set(sheets.map((sh) => sh.name.toLowerCase())).size === sheets.length,
    'INVALID_ARGUMENT',
    'Duplicate sheet id/name',
  );
  assert(
    sheets.every((sh) => !sh.veryHidden || sh.hidden),
    'INVALID_ARGUMENT',
    'Very hidden sheets must also be marked hidden',
  );
  assert(
    sheets.some((sh) => !sh.hidden),
    'INVALID_ARGUMENT',
    'At least one sheet must be visible',
  );
}

export function validateSheetDimensions(
  sh: Pick<SheetSnapshot, 'freeze' | 'filter' | 'merges' | 'printSettings'>,
  rows: number,
  columns: number,
): void {
  assert(
    sh.freeze.rows <= rows && sh.freeze.columns <= columns,
    'INVALID_ARGUMENT',
    'Invalid freeze',
  );
  if (sh.filter) assert(filterFits(sh.filter, rows, columns), 'INVALID_ARGUMENT', 'Invalid filter');
  if (sh.printSettings) checkPrintSettings(sh.printSettings, rows, columns);
  for (const range of sh.merges) checkDimensions(rows, columns, range);
  // Sweep in row order. For each column, the greatest prior end row is
  // sufficient to detect overlap; touching edges remain valid. Preserve the
  // original merge order and bound work by the schema's 10,000 rectangles
  // and the sheet's 1,000 columns rather than comparing every pair.
  if (sh.merges.length > 1) {
    const ends = new Int32Array(columns);
    for (const range of sh.merges.slice().sort((a, b) => a.startRow - b.startRow)) {
      for (let column = range.startColumn; column < range.endColumn; column++) {
        assert(ends[column] <= range.startRow, 'INVALID_ARGUMENT', 'Overlapping merges');
        ends[column] = range.endRow;
      }
    }
  }
}
export function checkDimensions(rows: number, columns: number, rect: Rect): void {
  validateRect(rect);
  assert(
    rect.endRow <= rows && rect.endColumn <= columns,
    'INVALID_RANGE',
    'Range exceeds sheet dimensions',
  );
}
export function checkBounds(sheet: SheetSnapshot, rect: Rect): void {
  checkDimensions(sheet.rowOrder.length, sheet.columnOrder.length, rect);
}
