import type { Selection } from '@opensheetjs/core';
import type { CellPosition } from './geometry.js';

type Point = Pick<MouseEvent, 'clientX' | 'clientY'>;
type FillTarget = { selection: Selection; direction: 'Down' | 'Up' | 'Left' | 'Right' };
export type FillSource = { selection: Selection; revision: number; selectionVersion: number };

function extend(
  source: Selection,
  cell: CellPosition,
  horizontal: boolean,
): FillTarget | undefined {
  const row = cell.row < source.startRow ? 'Up' : cell.row >= source.endRow ? 'Down' : undefined;
  const column =
    cell.column < source.startColumn
      ? 'Left'
      : cell.column >= source.endColumn
        ? 'Right'
        : undefined;
  const direction = horizontal ? (column ?? row) : (row ?? column);
  if (!direction) return;
  const selection = { ...source };
  if (direction === 'Down') selection.endRow = cell.row + 1;
  else if (direction === 'Up') selection.startRow = cell.row;
  else if (direction === 'Left') selection.startColumn = cell.column;
  else selection.endColumn = cell.column + 1;
  return { selection, direction };
}

export class FillHandle {
  private element = document.createElement('div');
  private drag?: {
    pointer: number;
    source: FillSource;
    origin: Point;
    point: Point;
    target?: FillTarget;
  };
  private frame = 0;
  private scanning?: AbortController;

  constructor(
    container: HTMLElement,
    private scroller: HTMLElement,
    private actions: {
      start(): FillSource | undefined;
      hit(point: Point): CellPosition | null;
      headerInsets(): { headerWidth: number; headerHeight: number };
      draw(): void;
      fill(source: FillSource, target: FillTarget): void;
      fillFromNeighbor(source: FillSource, signal: AbortSignal): Promise<void>;
    },
    signal: AbortSignal,
  ) {
    const handle = this.element;
    handle.className = 'os-fill-handle';
    handle.setAttribute('aria-hidden', 'true');
    handle.hidden = true;
    container.append(handle);
    handle.addEventListener(
      'pointerdown',
      (event) => {
        event.stopPropagation();
        if (this.drag || event.button !== 0 || event.ctrlKey) return;
        const source = this.actions.start();
        if (!source) return;
        event.preventDefault();
        this.cancel();
        this.drag = { pointer: event.pointerId, source, origin: event, point: event };
        handle.setPointerCapture(event.pointerId);
        handle.dataset.dragging = 'true';
      },
      { signal },
    );
    handle.addEventListener(
      'pointermove',
      (event) => {
        const drag = this.drag;
        if (!drag || drag.pointer !== event.pointerId) return;
        drag.point = event;
        this.update();
        if (!this.frame) this.frame = requestAnimationFrame(this.scroll);
      },
      { signal },
    );
    handle.addEventListener(
      'pointerup',
      (event) => {
        const drag = this.drag;
        if (!drag || drag.pointer !== event.pointerId) return;
        drag.point = event;
        this.update();
        this.cancel();
        if (drag.target) this.actions.fill(drag.source, drag.target);
      },
      { signal },
    );
    for (const name of ['pointercancel', 'lostpointercapture'] as const)
      handle.addEventListener(
        name,
        (event) => {
          if (event.pointerId === this.drag?.pointer) this.cancel();
        },
        { signal },
      );
    handle.addEventListener(
      'dblclick',
      (event) => {
        event.stopPropagation();
        if (event.button !== 0 || event.ctrlKey) return;
        const source = this.actions.start();
        if (source) void this.startFromNeighbor(source);
      },
      { signal },
    );
    container.addEventListener(
      'keydown',
      (event) => {
        if (event.key !== 'Escape' || (!this.drag && !this.scanning)) return;
        event.preventDefault();
        this.cancel();
      },
      { capture: true, signal },
    );
    window.addEventListener('blur', () => this.cancel(), { signal });
    scroller.addEventListener('scroll', () => this.update(), { signal });
    signal.addEventListener('abort', () => this.cancel(), { once: true });
  }

  get preview() {
    return this.drag?.target?.selection;
  }
  async startFromNeighbor(source: FillSource) {
    this.cancel();
    const controller = new AbortController();
    this.scanning = controller;
    try {
      await this.actions.fillFromNeighbor(source, controller.signal);
    } finally {
      if (this.scanning === controller) this.scanning = undefined;
    }
  }
  place(corner?: { x: number; y: number }) {
    if (this.drag) return;
    this.element.hidden = !corner;
    if (corner) {
      this.element.style.left = `${corner.x - 10}px`;
      this.element.style.top = `${corner.y - 10}px`;
    }
  }
  cancel() {
    this.scanning?.abort();
    this.scanning = undefined;
    const drag = this.drag;
    if (!drag) return;
    this.drag = undefined;
    if (this.frame) cancelAnimationFrame(this.frame);
    this.frame = 0;
    if (this.element.hasPointerCapture(drag.pointer))
      this.element.releasePointerCapture(drag.pointer);
    delete this.element.dataset.dragging;
    this.actions.draw();
  }

  private update() {
    const drag = this.drag;
    if (!drag) return;
    const hit = this.actions.hit(drag.point);
    const horizontal =
      Math.abs(drag.point.clientX - drag.origin.clientX) >
      Math.abs(drag.point.clientY - drag.origin.clientY);
    drag.target = hit ? extend(drag.source.selection, hit, horizontal) : undefined;
    this.actions.draw();
  }
  private scroll = () => {
    this.frame = 0;
    const drag = this.drag;
    const direction = drag?.target?.direction;
    if (!drag || !direction) return;
    const rect = this.scroller.getBoundingClientRect();
    const horizontal = direction === 'Left' || direction === 'Right';
    const axis = horizontal ? 'scrollLeft' : 'scrollTop';
    const previous = this.scroller[axis];
    const { headerWidth, headerHeight } = this.actions.headerInsets();
    const distance =
      direction === 'Up'
        ? drag.point.clientY - rect.top - headerHeight
        : direction === 'Left'
          ? drag.point.clientX - rect.left - headerWidth
          : direction === 'Down'
            ? rect.top + this.scroller.clientHeight - drag.point.clientY
            : rect.left + this.scroller.clientWidth - drag.point.clientX;
    if (distance >= 20) return;
    const step = Math.min(20, Math.ceil(20 - distance));
    this.scroller[axis] += direction === 'Up' || direction === 'Left' ? -step : step;
    if (this.scroller[axis] === previous) return;
    this.update();
    this.frame = requestAnimationFrame(this.scroll);
  };
}
