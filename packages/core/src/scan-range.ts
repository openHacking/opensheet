import { validateRect } from './address.js';
import { assert, rectSchema, type Rect } from './types.js';

const scanRangeSchema = rectSchema.strict();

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
