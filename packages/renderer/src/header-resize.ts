import type { GridTarget } from './types.js';

export type AxisHeader = Exclude<GridTarget, { kind: 'cell' }>;

type ResizeSource = {
  size: number;
  edge: number;
  zoom: number;
  isCurrent(): boolean;
};

export class HeaderResize {
  private guide = document.createElement('div');
  private drag?: {
    target: AxisHeader;
    pointer: number;
    origin: number;
    source: ResizeSource;
    listeners: AbortController;
    size?: number;
  };

  constructor(
    private container: HTMLElement,
    private actions: {
      target(event: MouseEvent): AxisHeader | undefined;
      start(target: AxisHeader): ResizeSource;
      fit(target: AxisHeader): void;
      resize(target: AxisHeader, size: number): void;
    },
    signal: AbortSignal,
  ) {
    this.guide.className = 'os-axis-resize-guide';
    this.guide.hidden = true;
    this.guide.setAttribute('aria-hidden', 'true');
    container.append(this.guide);
    container.addEventListener(
      'pointerdown',
      (event) => {
        const target = actions.target(event);
        if (!target || this.drag) return;
        event.preventDefault();
        event.stopImmediatePropagation();
        this.start(target, event);
      },
      { capture: true, signal },
    );
    container.addEventListener(
      'lostpointercapture',
      (event) => {
        if (event.pointerId === this.drag?.pointer) this.cancel();
      },
      { signal },
    );
    container.addEventListener(
      'keydown',
      (event) => {
        if (event.key !== 'Escape' || !this.drag) return;
        event.preventDefault();
        this.cancel();
      },
      { capture: true, signal },
    );
    container.addEventListener(
      'dblclick',
      (event) => {
        const target = actions.target(event);
        if (!target || this.drag) return;
        event.preventDefault();
        event.stopImmediatePropagation();
        actions.fit(target);
      },
      { capture: true, signal },
    );
    container.addEventListener(
      'pointermove',
      (event) => {
        const target = this.drag?.target ?? actions.target(event);
        this.describeTarget(target);
      },
      { signal },
    );
    container.addEventListener(
      'pointerleave',
      () => {
        if (!this.drag) this.describeTarget();
      },
      { signal },
    );
    signal.addEventListener('abort', () => this.cancel(), { once: true });
  }

  private start(target: AxisHeader, event: PointerEvent) {
    const listeners = new AbortController();
    this.drag = {
      target,
      pointer: event.pointerId,
      origin: this.coordinate(target, event),
      source: this.actions.start(target),
      listeners,
    };
    const { signal } = listeners;
    window.addEventListener('pointermove', (event) => this.move(event), { signal });
    window.addEventListener(
      'pointerup',
      (event) => {
        const drag = this.drag;
        if (!drag || drag.pointer !== event.pointerId) return;
        this.move(event);
        if (this.drag !== drag) return;
        this.cancel();
        if (drag.size !== undefined && drag.size !== drag.source.size)
          this.actions.resize(drag.target, drag.size);
      },
      { signal },
    );
    window.addEventListener(
      'pointercancel',
      (event) => {
        if (event.pointerId === this.drag?.pointer) this.cancel();
      },
      { signal },
    );
    window.addEventListener('blur', () => this.cancel(), { signal });
  }

  cancel() {
    const drag = this.drag;
    this.drag = undefined;
    this.describeTarget();
    if (!drag) return;
    drag.listeners.abort();
    this.guide.hidden = true;
    if (this.container.hasPointerCapture(drag.pointer))
      this.container.releasePointerCapture(drag.pointer);
  }

  private coordinate(target: AxisHeader, event: PointerEvent) {
    return target.kind === 'row' ? event.clientY : event.clientX;
  }

  private describeTarget(target?: AxisHeader) {
    const axis = target?.kind;
    const title = axis
      ? `Double-click to fit ${axis === 'row' ? 'row height' : 'column width'}`
      : '';
    if (this.container.title !== title) this.container.title = title;
    if (this.container.dataset.resizeAxis === axis) return;
    if (axis) this.container.dataset.resizeAxis = axis;
    else delete this.container.dataset.resizeAxis;
  }

  private move(event: PointerEvent) {
    const drag = this.drag;
    if (!drag || drag.pointer !== event.pointerId) return;
    if (!drag.source.isCurrent()) {
      this.cancel();
      return;
    }
    const delta = this.coordinate(drag.target, event) - drag.origin;
    if (drag.size === undefined) {
      if (Math.abs(delta) < 4 || event.type !== 'pointermove') return;
      this.container.setPointerCapture(drag.pointer);
      this.container.focus({ preventScroll: true });
      this.guide.dataset.axis = drag.target.kind;
      this.guide.hidden = false;
    }
    const { size, edge, zoom } = drag.source;
    drag.size = delta === 0 ? size : Math.min(2000, Math.max(20, Math.round(size + delta / zoom)));
    this.guide.style.setProperty('--os-resize-edge', `${edge + (drag.size - size) * zoom}px`);
  }
}
