import type { CellStyle } from '@opensheetjs/core';

export const CELL_TEXT_PADDING = 10;

export function cellFont(style: CellStyle, size: number) {
  return `${style.italic ? 'italic ' : ''}${style.bold ? '600 ' : ''}${size}px Inter, -apple-system, sans-serif`;
}
