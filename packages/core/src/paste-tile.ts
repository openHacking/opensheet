import { createFormulaOffsetter, offsetFormula } from '@opensheetjs/formula';
import { intersects, validateRect } from './address.js';
import { checkBounds } from './model.js';
import { assert, LIMITS, MAX_SHEET_MERGES, type Rect, type SheetSnapshot } from './types.js';
import type { PasteCell } from './commands/helpers.js';

export type PasteTileCell = Omit<PasteCell, 'row' | 'column'> & {
  source?: { row: number; column: number };
};
export type PasteTile = {
  sheetId: string;
  range: Rect;
  rows: number;
  columns: number;
  cells: (PasteTileCell | null)[];
  merges?: Rect[];
};

/** Called after command-schema validation and before any page is staged. */
export function validatePasteTile(sheet: SheetSnapshot, tile: PasteTile): number {
  const { range, rows, columns, cells } = tile;
  checkBounds(sheet, range);
  const height = range.endRow - range.startRow;
  const width = range.endColumn - range.startColumn;
  assert(height * width <= LIMITS.rangeCells, 'LIMIT_EXCEEDED', 'Paste dimensions are too large');
  assert(
    cells.length === rows * columns && height % rows === 0 && width % columns === 0,
    'INVALID_ARGUMENT',
    'Paste tile dimensions do not match',
  );
  const overlaps = sheet.merges.filter((merge) => intersects(merge, range));
  // Dense tiles reject any overlap. For sparse tiles, existing merges may occupy skipped slots.
  if (overlaps.length) {
    assert(
      cells.some((cell) => cell === null),
      'INVALID_RANGE',
      'Unmerge before pasting cell inputs or formats',
    );
    for (const merge of overlaps)
      for (
        let row = Math.max(range.startRow, merge.startRow);
        row < Math.min(range.endRow, merge.endRow);
        row++
      )
        for (
          let column = Math.max(range.startColumn, merge.startColumn);
          column < Math.min(range.endColumn, merge.endColumn);
          column++
        )
          assert(
            tileSourceCell(tile, row, column) === null,
            'INVALID_RANGE',
            'Unmerge before pasting cell inputs or formats',
          );
  }
  let units = 0;
  for (const cell of cells) units += JSON.stringify(cell).length + 32;
  const total = units * ((height * width) / cells.length);
  assert(total <= 32 * 1024 * 1024, 'LIMIT_EXCEEDED', 'Expanded clipboard content is too large');
  return total;
}

/** Expand nonoverlapping source merges after the tile bounds and dimensions have been checked. */
export function pasteTileMerges(sheet: SheetSnapshot, tile: PasteTile): Rect[] | undefined {
  if (!tile.merges?.length) return;
  const { range, rows, columns, cells, merges } = tile;
  const rowCopies = (range.endRow - range.startRow) / rows;
  const columnCopies = (range.endColumn - range.startColumn) / columns;
  assert(
    sheet.merges.length + rowCopies * columnCopies * merges.length <= MAX_SHEET_MERGES,
    'LIMIT_EXCEEDED',
    'Too many merged ranges',
  );
  const occupied = new Uint8Array(cells.length);
  for (const merge of merges) {
    validateRect(merge);
    assert(
      merge.endRow <= rows && merge.endColumn <= columns,
      'INVALID_RANGE',
      'Merge exceeds paste tile',
    );
    assert(
      (merge.endRow - merge.startRow) * (merge.endColumn - merge.startColumn) > 1,
      'INVALID_RANGE',
      'A paste merge must cover more than one cell',
    );
    for (let row = merge.startRow; row < merge.endRow; row++) {
      for (let column = merge.startColumn; column < merge.endColumn; column++) {
        const index = row * columns + column;
        assert(!occupied[index], 'INVALID_RANGE', 'Overlapping paste merges');
        occupied[index] = 1;
        const cell = cells[index];
        assert(cell !== null, 'INVALID_ARGUMENT', 'Merged paste cells cannot be skipped');
        assert(
          (row === merge.startRow && column === merge.startColumn) || cell.input?.type === 'blank',
          'INVALID_ARGUMENT',
          'Covered paste cells must have blank inputs',
        );
      }
    }
  }
  const result = [...sheet.merges];
  for (let row = range.startRow; row < range.endRow; row += rows)
    for (let column = range.startColumn; column < range.endColumn; column += columns)
      for (const merge of merges)
        result.push({
          startRow: row + merge.startRow,
          endRow: row + merge.endRow,
          startColumn: column + merge.startColumn,
          endColumn: column + merge.endColumn,
        });
  return result;
}

/** Bound the per-command cache by both source text and number of parsed formulas. */
export function createTileOffsetter(names = false) {
  const cache = new Map<string, (rows: number, columns: number) => string>();
  let units = 0;
  return (expression: string, rows: number, columns: number): string => {
    let offset = cache.get(expression);
    if (!offset) {
      if (cache.size >= 128 || units + expression.length > 256 * 1024)
        return offsetFormula(expression, rows, columns, names);
      offset = createFormulaOffsetter(expression, names);
      cache.set(expression, offset);
      units += expression.length;
    }
    return offset(rows, columns);
  };
}

function tileSourceCell(tile: PasteTile, row: number, column: number) {
  return tile.cells[
    ((row - tile.range.startRow) % tile.rows) * tile.columns +
      ((column - tile.range.startColumn) % tile.columns)
  ];
}

export function tileCell(
  tile: PasteTile,
  row: number,
  column: number,
  charge: (extra: number) => void,
  offset: (expression: string, rows: number, columns: number) => string = offsetFormula,
): PasteCell | null {
  const sourceCell = tileSourceCell(tile, row, column);
  if (sourceCell === null) return null;
  const { source, ...properties } = sourceCell;
  if (source && properties.input?.type === 'formula') {
    const expression = offset(
      properties.input.expression,
      row - source.row,
      column - source.column,
    );
    assert(
      expression.length > 0 && expression.length <= LIMITS.text,
      'LIMIT_EXCEEDED',
      'Pasted formula exceeds the text limit',
    );
    charge(Math.max(0, expression.length - properties.input.expression.length));
    return { ...properties, row, column, input: { type: 'formula', expression } };
  }
  return { ...properties, row, column };
}
