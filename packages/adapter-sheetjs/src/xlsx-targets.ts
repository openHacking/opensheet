import { parseAddress, type Rect } from '@opensheetjs/core';

export type XlsxFormulaTarget = Rect & {
  sharedStartRow?: boolean;
  sharedStartColumn?: boolean;
};

/** Relative references can use an axis only when all areas have the same origin on it. */
export function xlsxFormulaTarget(ranges: readonly Rect[]): XlsxFormulaTarget {
  const first = ranges[0];
  const target: XlsxFormulaTarget = { ...first, sharedStartRow: true, sharedStartColumn: true };
  for (const range of ranges) {
    target.sharedStartRow &&= range.startRow === first.startRow;
    target.sharedStartColumn &&= range.startColumn === first.startColumn;
    target.endRow = Math.max(target.endRow, range.endRow);
    target.endColumn = Math.max(target.endColumn, range.endColumn);
  }
  return target;
}

export function parseXlsxTargets(sqref: string | undefined): Rect[] | undefined {
  const refs = sqref?.trim().split(/[\t\r\n ]+/);
  if (!refs?.length || refs.length > 1024) return;
  const ranges: Rect[] = [];
  for (const ref of refs) {
    const pair = /^(\$?[A-Z]{1,3}\$?[1-9]\d{0,6})(?::(\$?[A-Z]{1,3}\$?[1-9]\d{0,6}))?$/i.exec(ref);
    if (!pair) return;
    const start = parseAddress(pair[1]);
    const end = parseAddress(pair[2] ?? pair[1]);
    if (
      start.row > end.row ||
      start.column > end.column ||
      end.row >= 1048576 ||
      end.column >= 16384
    )
      return;
    ranges.push({
      startRow: start.row,
      endRow: end.row + 1,
      startColumn: start.column,
      endColumn: end.column + 1,
    });
  }
  return ranges;
}
