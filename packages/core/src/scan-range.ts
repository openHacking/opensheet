import { validateRect } from './address.js';
import { assert, rectSchema, type Rect } from './types.js';

const scanRangeSchema = rectSchema.strict();
export const SMALL_SCAN_DIRECTORY_LIMIT = 64;

export function validateScanRange(range: unknown) {
  if (range === undefined) return;
  const parsed = scanRangeSchema.safeParse(range);
  assert(parsed.success, 'INVALID_RANGE', 'Invalid cell scan range');
  validateRect(parsed.data);
  return parsed.data;
}

export function sameScanRange(a: Rect | undefined, b: Rect | undefined) {
  return (
    a === b ||
    Boolean(
      a &&
        b &&
        a.startRow === b.startRow &&
        a.endRow === b.endRow &&
        a.startColumn === b.startColumn &&
        a.endColumn === b.endColumn,
    )
  );
}

/** Index physical page bands without materializing their Cartesian product. */
export function scanPageBands(axis: number[], start: number, end: number, bandSize: number) {
  const bands = new Set<number>();
  for (let position = start; position < end; position++)
    bands.add(Math.floor(axis[position] / bandSize));
  return bands;
}

/** Small scopes can probe the directory directly, in the same order as a full scan. */
export function smallScanDirectory(
  sheetId: string,
  rows: Set<number>,
  columns: Set<number>,
  blocks: Readonly<Record<string, unknown>>,
): string[] | undefined {
  if (rows.size * columns.size > SMALL_SCAN_DIRECTORY_LIMIT) return;
  const addresses: string[] = [];
  const orderedRows = [...rows].sort((a, b) => a - b);
  const orderedColumns = [...columns].sort((a, b) => a - b);
  for (const row of orderedRows)
    for (const column of orderedColumns) {
      const address = `${sheetId}/${row}/${column}`;
      if (Object.hasOwn(blocks, address)) addresses.push(address);
    }
  return addresses;
}
