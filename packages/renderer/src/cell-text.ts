import type { CellRecord, CellStyle } from '@opensheetjs/core';

export const CELL_TEXT_PADDING = 10;
export const CELL_LINE_HEIGHT = 1.35;

export function visibleFormula(cell: CellRecord | undefined, showFormulas: boolean | undefined) {
  if (showFormulas && cell?.input.type === 'formula') return `=${cell.input.expression}`;
}

export function cellFont(style: CellStyle, size: number) {
  return `${style.italic ? 'italic ' : ''}${style.bold ? '600 ' : ''}${size}px Inter, -apple-system, sans-serif`;
}

export function wrapCellText(
  text: string,
  width: number,
  maxLines: number,
  measure: (text: string) => number,
) {
  const lines: string[] = [];
  let line = '';
  for (const char of text.slice(0, 4096).replace(/\r\n/g, '\n')) {
    if (char === '\n' || (line && measure(line + char) > width - 2 * CELL_TEXT_PADDING)) {
      lines.push(line);
      line = char === '\n' ? '' : char;
      if (lines.length >= maxLines) return lines;
    } else line += char;
  }
  if (line) lines.push(line);
  return lines;
}
