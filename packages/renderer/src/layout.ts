import type { Workbook } from '@opensheetjs/core';
import type { GridTarget } from './types.js';
import { LEFT, TOP } from './geometry.js';
export class GridLayout {
  rowOffsets: number[] = [];
  columnOffsets: number[] = [];
  headerWidth = LEFT;
  headerHeight = TOP;
  dirty = true;
  rebuild(book: Workbook, sheetId: string, zoom: number, spacer: HTMLElement) {
    const sh = book.sheetData(sheetId);
    this.headerWidth = sh.showRowColHeaders === false ? 0 : LEFT;
    this.headerHeight = sh.showRowColHeaders === false ? 0 : TOP;
    const filteredRows = new Set(book.filteredRows(sheetId));
    this.rowOffsets = [0];
    this.columnOffsets = [0];
    for (let i = 0; i < sh.rowOrder.length; i++) {
      const m = sh.rows[sh.rowOrder[i]];
      const filtered = filteredRows.has(i);
      this.rowOffsets.push(
        this.rowOffsets[i] + (m?.hidden || filtered ? 0 : (m?.size ?? 30) * zoom),
      );
    }
    for (let i = 0; i < sh.columnOrder.length; i++) {
      const m = sh.columns[sh.columnOrder[i]];
      this.columnOffsets.push(this.columnOffsets[i] + (m?.hidden ? 0 : (m?.size ?? 128) * zoom));
    }
    spacer.style.width = `${this.headerWidth + this.columnOffsets.at(-1)!}px`;
    spacer.style.height = `${this.headerHeight + this.rowOffsets.at(-1)!}px`;
    this.dirty = false;
  }
  position(
    row: number,
    column: number,
    freeze: { rows: number; columns: number },
    scroll: { scrollLeft: number; scrollTop: number },
  ) {
    return {
      x:
        this.headerWidth +
        this.columnOffsets[column] -
        (column >= freeze.columns ? scroll.scrollLeft : 0),
      y: this.headerHeight + this.rowOffsets[row] - (row >= freeze.rows ? scroll.scrollTop : 0),
    };
  }
  index(offsets: number[], value: number) {
    let lo = 0,
      hi = offsets.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (offsets[mid] <= value) lo = mid;
      else hi = mid - 1;
    }
    return Math.min(lo, offsets.length - 2);
  }
  /** Visible nonzero-sized entries, including frozen and scrolling panes. */
  visiblePositions(offsets: number[], scroll: number, extent: number, frozen: number) {
    const out: number[] = [];
    const end = offsets.length - 1;
    const collect = (start: number, limit: number, shift: number) => {
      for (let i = start; i < limit && offsets[i] - shift < extent; ) {
        if (offsets[i + 1] > offsets[i]) {
          out.push(i++);
        } else if (i + 1 >= limit || offsets[i + 2] > offsets[i]) {
          i++;
        } else {
          // Short runs are cheaper to scan; bound that scan before searching a long run.
          const scanEnd = Math.min(i + 8, limit);
          while (i < scanEnd && offsets[i + 1] === offsets[i]) i++;
          if (i === scanEnd && i < limit && offsets[i + 1] === offsets[i])
            i = Math.max(i + 1, this.index(offsets, offsets[i]));
        }
      }
    };
    collect(0, Math.min(frozen, end), 0);
    collect(Math.max(frozen, this.index(offsets, scroll + offsets[frozen])), end, scroll);
    return out;
  }
  /** The row and column indices painted by the current viewport. */
  visibleAxes(scroll: HTMLElement, freeze: { rows: number; columns: number }) {
    return {
      rows: this.visiblePositions(
        this.rowOffsets,
        scroll.scrollTop,
        scroll.clientHeight - this.headerHeight,
        freeze.rows,
      ),
      columns: this.visiblePositions(
        this.columnOffsets,
        scroll.scrollLeft,
        scroll.clientWidth - this.headerWidth,
        freeze.columns,
      ),
    };
  }
  /** Resolve a hidden position in the requested direction, falling back at an edge. */
  visibleIndex(offsets: number[], index: number, direction: number) {
    if (!direction || offsets[index] !== offsets[index + 1]) return index;
    const target = offsets[index];
    let lo = 0,
      hi = offsets.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (offsets[mid] < target) lo = mid + 1;
      else hi = mid;
    }
    const before = lo - 1;
    hi = offsets.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (offsets[mid] <= target) lo = mid + 1;
      else hi = mid;
    }
    const after = lo - 1;
    const valid = (value: number) => value >= 0 && value < offsets.length - 1;
    const first = direction < 0 ? before : after;
    const fallback = direction < 0 ? after : before;
    return valid(first) ? first : valid(fallback) ? fallback : index;
  }
  hit(
    e: Pick<MouseEvent, 'clientX' | 'clientY'>,
    element: HTMLElement,
    freeze: { rows: number; columns: number },
    scroll: { scrollLeft: number; scrollTop: number; clientWidth: number; clientHeight: number },
  ) {
    const target = this.target(e, element, freeze, scroll);
    return target?.kind === 'cell' ? { row: target.row, column: target.column } : null;
  }
  /** Find the visible row or column whose trailing header edge is nearest the pointer. */
  headerBorder(
    event: Pick<MouseEvent, 'clientX' | 'clientY'>,
    element: HTMLElement,
    freeze: { rows: number; columns: number },
    scroll: { scrollLeft: number; scrollTop: number; clientWidth: number; clientHeight: number },
  ): Exclude<GridTarget, { kind: 'cell' }> | undefined {
    const rect = element.getBoundingClientRect();
    const x = event.clientX - rect.left;
    const y = event.clientY - rect.top;
    if (x < 0 || y < 0 || x >= scroll.clientWidth || y >= scroll.clientHeight) return;
    const column = y < this.headerHeight && x >= this.headerWidth;
    const row = x < this.headerWidth && y >= this.headerHeight;
    if (!row && !column) return;
    const offsets = row ? this.rowOffsets : this.columnOffsets;
    const coordinate = row ? y - this.headerHeight : x - this.headerWidth;
    const extent = row
      ? scroll.clientHeight - this.headerHeight
      : scroll.clientWidth - this.headerWidth;
    const frozen = row ? freeze.rows : freeze.columns;
    const seam = offsets[frozen];
    let nearest = -1;
    let distance = 5;
    const search = (
      first: number,
      end: number,
      shift: number,
      clipStart: number,
      clipEnd: number,
    ) => {
      if (first === end || coordinate < clipStart - distance || coordinate > clipEnd + distance)
        return;
      const at = this.index(offsets, coordinate + shift);
      for (const index of [at > 0 ? this.visibleIndex(offsets, at - 1, -1) : -1, at]) {
        if (index < first || index >= end || offsets[index] === offsets[index + 1]) continue;
        const edge = offsets[index + 1] - shift;
        const delta = Math.abs(edge - coordinate);
        if (edge <= clipStart || edge > clipEnd || delta >= distance) continue;
        nearest = index;
        distance = delta;
      }
    };
    search(0, frozen, 0, 0, Math.min(seam, extent));
    search(frozen, offsets.length - 1, row ? scroll.scrollTop : scroll.scrollLeft, seam, extent);
    if (nearest >= 0) return { kind: row ? 'row' : 'column', index: nearest };
  }
  target(
    e: Pick<MouseEvent, 'clientX' | 'clientY'>,
    element: HTMLElement,
    freeze: { rows: number; columns: number },
    scroll: { scrollLeft: number; scrollTop: number; clientWidth: number; clientHeight: number },
  ): GridTarget | null {
    const rect = element.getBoundingClientRect();
    const x = e.clientX - rect.left - this.headerWidth;
    const y = e.clientY - rect.top - this.headerHeight;
    if (
      x < -this.headerWidth ||
      y < -this.headerHeight ||
      x >= scroll.clientWidth - this.headerWidth ||
      y >= scroll.clientHeight - this.headerHeight
    )
      return null;
    const coordinate = (value: number, offsets: number[], frozen: number, scrollOffset: number) => {
      const position = value + (value >= offsets[frozen] ? scrollOffset : 0);
      if (value < 0 || position >= offsets.at(-1)!) return undefined;
      return this.index(offsets, position);
    };
    const row = coordinate(y, this.rowOffsets, freeze.rows, scroll.scrollTop);
    const column = coordinate(x, this.columnOffsets, freeze.columns, scroll.scrollLeft);
    if (x < 0 && row !== undefined) return { kind: 'row', index: row };
    if (y < 0 && column !== undefined) return { kind: 'column', index: column };
    return row === undefined || column === undefined ? null : { kind: 'cell', row, column };
  }
}
