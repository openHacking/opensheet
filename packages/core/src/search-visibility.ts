import type { SheetSnapshot } from './types.js';

const hidden = (meta?: { hidden?: boolean; size?: number }) =>
  meta?.hidden === true || meta?.size === 0;

function nextVisible(length: number, isVisible: (index: number) => boolean) {
  const next = new Uint32Array(length);
  let visible = length;
  for (let index = length - 1; index >= 0; index--) {
    if (isVisible(index)) visible = index;
    next[index] = visible;
  }
  return next;
}

export function searchVisibility(sheet: SheetSnapshot, filteredRows: readonly number[]) {
  if (
    !filteredRows.length &&
    !Object.values(sheet.rows).some(hidden) &&
    !Object.values(sheet.columns).some(hidden)
  )
    return;
  const filtered = new Set(filteredRows);
  const rowVisible = (row: number) =>
    !filtered.has(row) && !hidden(sheet.rows[sheet.rowOrder[row]]);
  const columnVisible = (column: number) => !hidden(sheet.columns[sheet.columnOrder[column]]);
  const width = sheet.columnOrder.length;
  const visibleAnchors = new Set<number>();
  const hiddenAnchors = sheet.merges.filter(
    (merge) => !rowVisible(merge.startRow) || !columnVisible(merge.startColumn),
  );
  if (hiddenAnchors.length) {
    const rows = nextVisible(sheet.rowOrder.length, rowVisible);
    const columns = nextVisible(width, columnVisible);
    for (const { startRow, endRow, startColumn, endColumn } of hiddenAnchors) {
      // The renderer paints the anchor if the merged rectangle has a visible area.
      if (rows[startRow] < endRow && columns[startColumn] < endColumn)
        visibleAnchors.add(startRow * width + startColumn);
    }
  }
  return (row: number, column: number) =>
    (rowVisible(row) && columnVisible(column)) || visibleAnchors.has(row * width + column);
}
