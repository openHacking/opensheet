import { assert, LIMITS, type Rect } from './types.js';

const directions = {
  'core.cells.fillDown': 'down',
  'core.cells.fillRight': 'right',
  'core.cells.fillUp': 'up',
  'core.cells.fillLeft': 'left',
} as const;

export type FillDirection = (typeof directions)[keyof typeof directions];

export function fillDirection(commandType: string): FillDirection | undefined {
  if (Object.hasOwn(directions, commandType))
    return directions[commandType as keyof typeof directions];
}

export function fillBounds(range: Rect, direction: FillDirection, sourceSize?: number) {
  const horizontal = direction === 'left' || direction === 'right';
  const size = sourceSize ?? 1;
  const height = range.endRow - range.startRow;
  const width = range.endColumn - range.startColumn;
  assert(
    Number.isSafeInteger(size) && size > 0,
    'INVALID_ARGUMENT',
    'Fill source size must be positive',
  );
  assert(size <= (horizontal ? width : height), 'INVALID_RANGE', 'Fill source exceeds the range');
  if (sourceSize !== undefined)
    assert(height * width <= LIMITS.rangeCells, 'LIMIT_EXCEEDED', 'Fill exceeds the cell limit');
  const source = { ...range };
  const target = { ...range };
  switch (direction) {
    case 'down':
      source.endRow = range.startRow + size;
      target.startRow = source.endRow;
      break;
    case 'up':
      source.startRow = range.endRow - size;
      target.endRow = source.startRow;
      break;
    case 'right':
      source.endColumn = range.startColumn + size;
      target.startColumn = source.endColumn;
      break;
    case 'left':
      source.startColumn = range.endColumn - size;
      target.endColumn = source.startColumn;
      break;
  }
  return { horizontal, source, target };
}

export function fillSourceIndex(start: number, end: number, target: number) {
  const size = end - start;
  const offset = (target - start) % size;
  return start + (offset < 0 ? offset + size : offset);
}
