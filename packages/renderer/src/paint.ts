import { columnName, type CellStyle, type Selection, type Workbook } from '@opensheetjs/core';
import {
  CELL_LINE_HEIGHT,
  CELL_TEXT_PADDING,
  cellFont,
  visibleFormula,
  wrapCellText,
} from './cell-text.js';
import { gridCellKey } from './grid-conditional-styles.js';
import type { GridLayout } from './layout.js';
import type { GridSelection } from './selection.js';
import { formulaReferenceColor } from './formula-references.js';
export function paintGrid(
  book: Workbook,
  sheetId: string,
  selected: Selection,
  zoom: number,
  layout: GridLayout,
  selection: GridSelection,
  canvas: HTMLCanvasElement,
  scroll: HTMLElement,
  references: readonly Selection[] = [],
  conditional?: {
    axes: ReturnType<GridLayout['visibleAxes']>;
    styles?: ReadonlyMap<number, CellStyle>;
  },
  fillPreview?: Selection,
) {
  const position = (row: number, column: number) =>
    layout.position(row, column, book.sheetData(sheetId).freeze, scroll);
  const w = scroll.clientWidth,
    h = scroll.clientHeight,
    dpr = window.devicePixelRatio || 1;
  if (!w || !h) return;
  const pixelWidth = Math.round(w * dpr),
    pixelHeight = Math.round(h * dpr);
  if (canvas.width !== pixelWidth || canvas.height !== pixelHeight) {
    canvas.width = pixelWidth;
    canvas.height = pixelHeight;
    canvas.style.width = `${w}px`;
    canvas.style.height = `${h}px`;
  }
  const ctx = canvas.getContext('2d')!;
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, w, h);
  const sh = book.sheetData(sheetId),
    f = sh.freeze;
  const { headerWidth, headerHeight } = layout;
  const freezeX = headerWidth + layout.columnOffsets[f.columns],
    freezeY = headerHeight + layout.rowOffsets[f.rows];
  const { rows, columns: cols } = conditional?.axes ?? layout.visibleAxes(scroll, f);
  const drawCell = (r: number, c: number) => {
    const merge = selection.mergeAt(r, c);
    if (merge && (r !== merge.startRow || c !== merge.startColumn)) return;
    const endColumn = merge?.endColumn ?? c + 1,
      endRow = merge?.endRow ?? r + 1,
      cw = layout.columnOffsets[endColumn] - layout.columnOffsets[c],
      rh = layout.rowOffsets[merge?.endRow ?? r + 1] - layout.rowOffsets[r];
    const cell = book.peekCell(sheetId, r, c),
      style = conditional?.styles?.get(gridCellKey(r, c)) ?? book.getStyle(cell?.styleId);
    const horizontal = c < f.columns && endColumn > f.columns ? [false, true] : [c >= f.columns];
    const vertical = r < f.rows && endRow > f.rows ? [false, true] : [r >= f.rows];
    for (const scrollX of horizontal)
      for (const scrollY of vertical) {
        const pos = {
          x: headerWidth + layout.columnOffsets[c] - (scrollX ? scroll.scrollLeft : 0),
          y: headerHeight + layout.rowOffsets[r] - (scrollY ? scroll.scrollTop : 0),
        };
        const clipX = scrollX ? freezeX : headerWidth,
          clipY = scrollY ? freezeY : headerHeight,
          clipRight = scrollX ? w : freezeX,
          clipBottom = scrollY ? h : freezeY;
        if (clipRight <= clipX || clipBottom <= clipY) continue;
        ctx.save();
        ctx.beginPath();
        ctx.rect(clipX, clipY, clipRight - clipX, clipBottom - clipY);
        ctx.clip();
        ctx.fillStyle = style.background ?? '#ffffff';
        ctx.fillRect(pos.x, pos.y, cw, rh);
        if (
          r >= selected.startRow &&
          r < selected.endRow &&
          c >= selected.startColumn &&
          c < selected.endColumn
        ) {
          ctx.fillStyle = 'rgba(16,130,94,.06)';
          ctx.fillRect(pos.x, pos.y, cw, rh);
        }
        if (style.border) {
          ctx.strokeStyle = style.borderColor ?? '#8ca098';
          ctx.lineWidth = 1;
          ctx.strokeRect(pos.x + 0.5, pos.y + 0.5, Math.max(0, cw - 1), Math.max(0, rh - 1));
        } else if (sh.showGridLines !== false) {
          ctx.strokeStyle = '#e9eeeb';
          ctx.lineWidth = 1;
          ctx.strokeRect(pos.x + 0.5, pos.y + 0.5, cw, rh);
        }
        if (cell?.note !== undefined) {
          const marker = Math.min(7 * zoom, cw / 3, rh / 3);
          ctx.fillStyle = '#b45309';
          ctx.beginPath();
          ctx.moveTo(pos.x + cw - marker, pos.y + 1);
          ctx.lineTo(pos.x + cw - 1, pos.y + 1);
          ctx.lineTo(pos.x + cw - 1, pos.y + marker);
          ctx.closePath();
          ctx.fill();
        }
        ctx.beginPath();
        ctx.rect(pos.x + 3, pos.y + 1, Math.max(0, cw - 6), Math.max(0, rh - 2));
        ctx.clip();
        ctx.fillStyle = style.color ?? (cell?.link ? '#1d4ed8' : '#293d35');
        const fontSize = (style.fontSize ?? 13) * zoom;
        ctx.font = cellFont(style, fontSize);
        ctx.textBaseline = 'middle';
        const formula = visibleFormula(cell, sh.showFormulas);
        const value =
          !formula && (style.align === undefined || sh.showZeros === false)
            ? book.peekValue(sheetId, r, c)
            : undefined;
        const align = style.align ?? (typeof value === 'number' ? 'right' : 'left');
        ctx.textAlign = align;
        const x =
          align === 'right'
            ? pos.x + cw - CELL_TEXT_PADDING
            : align === 'center'
              ? pos.x + cw / 2
              : pos.x + CELL_TEXT_PADDING;
        const text =
          formula ?? (sh.showZeros === false && value === 0 ? '' : book.peekDisplay(sheetId, r, c));
        const lineHeight = fontSize * CELL_LINE_HEIGHT;
        const lines = style.wrap
          ? wrapCellText(
              text,
              cw,
              Math.ceil(rh / lineHeight) + 1,
              (line) => ctx.measureText(line).width,
            )
          : undefined;
        const lineCount = lines?.length ?? 1;
        const verticalAlign = style.verticalAlign ?? (style.wrap ? 'top' : 'middle');
        const inset = Math.min(rh / 2, lineHeight * 0.6);
        const remaining = Math.max(0, rh - 2 * inset - (lineCount - 1) * lineHeight);
        const top =
          pos.y +
          inset +
          (verticalAlign === 'middle' ? remaining / 2 : verticalAlign === 'bottom' ? remaining : 0);
        for (let index = 0; index < lineCount; index++) {
          const line = lines ? lines[index] : text.replace(/\r?\n/g, ' ');
          const baseline = top + index * lineHeight;
          if (line) ctx.fillText(line, x, baseline);
          const underline = style.underline || cell?.link;
          if (line && (underline || style.strike)) {
            const length = Math.max(
              0,
              Math.min(ctx.measureText(line).width, cw - 2 * CELL_TEXT_PADDING),
            );
            const start = align === 'right' ? x - length : align === 'center' ? x - length / 2 : x;
            if (underline) ctx.fillRect(start, baseline + fontSize * 0.6, length, 1);
            if (style.strike) ctx.fillRect(start, baseline, length, 1);
          }
        }
        ctx.restore();
      }
  };
  // Include offscreen merge anchors whose merged rectangle intersects the viewport.
  const anchors = new Set<string>();
  for (const r of rows)
    for (const c of cols) {
      const m = selection.mergeAt(r, c);
      if (m) anchors.add(`${m.startRow},${m.startColumn}`);
      else drawCell(r, c);
    }
  for (const a of anchors) {
    const [r, c] = a.split(',').map(Number);
    drawCell(r, c);
  }
  const s = selected;
  for (const outline of fillPreview ? [s, fillPreview] : [s]) {
    for (const [scrollX, scrollY, x1, y1, x2, y2] of [
      [0, 0, headerWidth, headerHeight, freezeX, freezeY],
      [1, 0, freezeX, headerHeight, w, freezeY],
      [0, 1, headerWidth, freezeY, freezeX, h],
      [1, 1, freezeX, freezeY, w, h],
    ]) {
      if (x2 <= x1 || y2 <= y1) continue;
      const x =
          headerWidth +
          layout.columnOffsets[outline.startColumn] -
          (scrollX ? scroll.scrollLeft : 0),
        y = headerHeight + layout.rowOffsets[outline.startRow] - (scrollY ? scroll.scrollTop : 0),
        endX =
          headerWidth + layout.columnOffsets[outline.endColumn] - (scrollX ? scroll.scrollLeft : 0),
        endY = headerHeight + layout.rowOffsets[outline.endRow] - (scrollY ? scroll.scrollTop : 0);
      ctx.save();
      ctx.beginPath();
      ctx.rect(x1, y1, x2 - x1, y2 - y1);
      ctx.clip();
      ctx.strokeStyle = '#168462';
      ctx.lineWidth = 2;
      if (outline === fillPreview) ctx.setLineDash([4, 3]);
      ctx.strokeRect(x + 1, y + 1, endX - x - 2, endY - y - 2);
      ctx.restore();
    }
  }
  for (let index = 0; index < references.length; index++) {
    const ref = references[index]!;
    if (
      ref.sheetId !== sheetId ||
      ref.endRow >= layout.rowOffsets.length ||
      ref.endColumn >= layout.columnOffsets.length
    )
      continue;
    for (const [scrollX, scrollY, x1, y1, x2, y2] of [
      [0, 0, headerWidth, headerHeight, freezeX, freezeY],
      [1, 0, freezeX, headerHeight, w, freezeY],
      [0, 1, headerWidth, freezeY, freezeX, h],
      [1, 1, freezeX, freezeY, w, h],
    ]) {
      if (x2 <= x1 || y2 <= y1) continue;
      const x =
          headerWidth + layout.columnOffsets[ref.startColumn] - (scrollX ? scroll.scrollLeft : 0),
        y = headerHeight + layout.rowOffsets[ref.startRow] - (scrollY ? scroll.scrollTop : 0),
        endX =
          headerWidth + layout.columnOffsets[ref.endColumn] - (scrollX ? scroll.scrollLeft : 0),
        endY = headerHeight + layout.rowOffsets[ref.endRow] - (scrollY ? scroll.scrollTop : 0);
      ctx.save();
      ctx.beginPath();
      ctx.rect(x1, y1, x2 - x1, y2 - y1);
      ctx.clip();
      ctx.strokeStyle = formulaReferenceColor(index);
      ctx.lineWidth = 2;
      ctx.strokeRect(x + 1, y + 1, endX - x - 2, endY - y - 2);
      ctx.restore();
    }
  }
  if (headerWidth && headerHeight) {
    ctx.fillStyle = '#f6f8f6';
    ctx.fillRect(0, 0, w, headerHeight);
    ctx.fillRect(0, 0, headerWidth, h);
    ctx.font = '11px Inter, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.strokeStyle = '#e3e9e5';
    for (const c of cols) {
      const { x } = position(0, c),
        cw = layout.columnOffsets[c + 1] - layout.columnOffsets[c];
      if (x < headerWidth) continue;
      ctx.save();
      ctx.beginPath();
      const headerLeft = c < f.columns ? headerWidth : freezeX;
      ctx.rect(headerLeft, 0, w - headerLeft, headerHeight);
      ctx.clip();
      ctx.fillStyle = c >= s.startColumn && c < s.endColumn ? '#deeee6' : '#f6f8f6';
      ctx.fillRect(x, 0, cw, headerHeight);
      ctx.fillStyle = '#667b6f';
      ctx.fillText(columnName(c), x + cw / 2, headerHeight / 2);
      ctx.strokeRect(x + 0.5, 0.5, cw, headerHeight);
      ctx.restore();
    }
    for (const r of rows) {
      const { y } = position(r, 0),
        rh = layout.rowOffsets[r + 1] - layout.rowOffsets[r];
      if (y < headerHeight) continue;
      ctx.save();
      ctx.beginPath();
      const headerTop = r < f.rows ? headerHeight : freezeY;
      ctx.rect(0, headerTop, headerWidth, h - headerTop);
      ctx.clip();
      ctx.fillStyle = r >= s.startRow && r < s.endRow ? '#deeee6' : '#f6f8f6';
      ctx.fillRect(0, y, headerWidth, rh);
      ctx.fillStyle = '#667b6f';
      ctx.fillText(String(r + 1), headerWidth / 2, y + rh / 2);
      ctx.strokeRect(0.5, y + 0.5, headerWidth, rh);
      ctx.restore();
    }
  }
  if (f.rows) {
    ctx.strokeStyle = '#a7bdb0';
    ctx.beginPath();
    ctx.moveTo(headerWidth, headerHeight + layout.rowOffsets[f.rows]);
    ctx.lineTo(w, headerHeight + layout.rowOffsets[f.rows]);
    ctx.stroke();
  }
  if (f.columns) {
    ctx.strokeStyle = '#a7bdb0';
    ctx.beginPath();
    ctx.moveTo(headerWidth + layout.columnOffsets[f.columns], headerHeight);
    ctx.lineTo(headerWidth + layout.columnOffsets[f.columns], h);
    ctx.stroke();
  }
}
