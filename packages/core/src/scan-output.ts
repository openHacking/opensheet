import type { CellData } from './workbook.js';

export const SCAN_TEXT_LIMIT = 1024 * 1024;

/** Count returned string values in UTF-16 units, including repeated text in different fields. */
export function scanCellTextUnits(cell: CellData): number {
  const { input, value, display, style, numberFormat, note, link } = cell;
  let units =
    (display?.length ?? 0) +
    (numberFormat?.length ?? 0) +
    (note?.length ?? 0) +
    (link?.target.length ?? 0) +
    (link?.tooltip?.length ?? 0);
  if (input?.type === 'string') units += input.value.length;
  if (input?.type === 'formula') units += input.expression.length;
  if (input?.type === 'error') units += input.code.length;
  if (typeof value === 'string') units += value.length;
  if (value && typeof value === 'object') units += value.error.length;
  if (style)
    for (const property of Object.values(style))
      if (typeof property === 'string') units += property.length;
  return units;
}
