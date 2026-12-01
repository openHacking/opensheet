import type { Rect } from './types.js';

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

export function fillBounds(range: Rect, direction: FillDirection) {
  const horizontal = direction === 'left' || direction === 'right';
  const source = { ...range };
  const target = { ...range };
  switch (direction) {
    case 'down':
      source.endRow = range.startRow + 1;
      target.startRow = source.endRow;
      break;
    case 'up':
      source.startRow = range.endRow - 1;
      target.endRow = source.startRow;
      break;
    case 'right':
      source.endColumn = range.startColumn + 1;
      target.startColumn = source.endColumn;
      break;
    case 'left':
      source.startColumn = range.endColumn - 1;
      target.endColumn = source.startColumn;
      break;
  }
  return { horizontal, source, target };
}
