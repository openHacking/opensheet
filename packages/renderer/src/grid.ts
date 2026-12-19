import {
  LIMITS,
  OpenSheetError,
  address,
  toInput,
  Workbook,
  type Rect,
  type Selection,
} from '@opensheetjs/core';
import { copyText, pasteText, pasteHTML } from './clipboard.js';
import { copyClipboard, cutClipboard, writeClipboard } from './copy-clipboard.js';
import { CellEditor } from './editor.js';
import { FormulaAssist } from './formula-assist.js';
import { FillHandle, type FillSource } from './fill-handle.js';
import { measureColumnWidths, measureRowHeights } from './fit-axis-sizes.js';
import { formulaReferenceColor, FormulaReferencePreview } from './formula-references.js';
import type { CellPosition } from './geometry.js';
import { GridInput } from './input.js';
import { GridConditionalStyles } from './grid-conditional-styles.js';
import { HeaderResize, type AxisHeader } from './header-resize.js';
import { GridLayout } from './layout.js';
import { paintGrid } from './paint.js';
import { visibleFormula } from './cell-text.js';
import { GridSelection } from './selection.js';
import { GridScrollbars } from './scrollbars.js';
import type { GridOptions, GridTarget } from './types.js';
import {
  executeWithValidationReview,
  writeWithValidationReview,
  type ValidationReviewOptions,
} from './validation-review.js';
import { ValidationCellControl, type ValidationCellTarget } from './validation-cell-control.js';

type PaintTiming = { start: number; end: number };
type PaintWait = {
  pending: Promise<PaintTiming | undefined>;
  resolve: (timing?: PaintTiming) => void;
  reject: (error: unknown) => void;
};

function checkedZoom(value: number) {
  if (!Number.isFinite(value)) throw new OpenSheetError('INVALID_ARGUMENT', 'Zoom must be finite');
  return Math.max(0.5, Math.min(2, value));
}

function updateAttribute(element: HTMLElement, name: string, value?: string) {
  if (value === undefined) {
    if (element.hasAttribute(name)) element.removeAttribute(name);
  } else if (element.getAttribute(name) !== value) element.setAttribute(name, value);
}

export class CanvasGrid {
  readonly element: HTMLDivElement;
  readonly scroller: HTMLDivElement;
  private spacer: HTMLDivElement;
  private scrollbars: GridScrollbars;
  private canvas: HTMLCanvasElement;
  private cellEditor: CellEditor;
  private validationControl: ValidationCellControl;
  private cellReferenceMirror = document.createElement('div');
  private cellReferencePreview = new FormulaReferencePreview();
  private formulaAssist: FormulaAssist;
  private input: GridInput;
  private fillHandle: FillHandle;
  private ariaRow = document.createElement('div');
  private ariaCell?: HTMLDivElement;
  private ariaPosition?: string;
  private sheetId: string;
  private selectionState: GridSelection;
  private get selected() {
    return this.selectionState.value;
  }
  private set selected(value: Selection) {
    this.selectionState.value = value;
  }
  private layoutState = new GridLayout();
  private conditionalStyles = new GridConditionalStyles();
  private raf = 0;
  private paintWait?: PaintWait;
  private abort = new AbortController();
  private resize: ResizeObserver;
  private stop: () => void;
  private stopData: () => void;
  private stopDispose: () => void;
  private fetching?: Promise<void>;
  private fetchError?: unknown;
  private disposed = false;
  private selectionRevision = 0;
  private selectionUpdates = 0;
  private dataJumpAbort?: AbortController;
  private dataJumpEpoch = 0;
  private dataJumpProcessing?: number;
  private dataJumpQueue: Array<{ rows: number; columns: number; extend: boolean }> = [];
  private applyingDataJump = false;
  private keyboardSelection?: {
    anchor: { row: number; column: number };
    focus: { row: number; column: number };
  };
  private zoom: number;
  private sessionZoom: number;
  private savedZoom?: number;
  private headerAnchor?: Exclude<GridTarget, { kind: 'cell' }>;
  private headerFit?: AbortController;
  private headerResize: HeaderResize;
  private formulaReferences: Selection[] = [];
  constructor(
    private container: HTMLElement,
    private book: Workbook,
    private options: GridOptions = {},
  ) {
    this.sheetId = book.getSheets().find((s) => !book.sheetData(s.id).hidden)!.id;
    this.sessionZoom = checkedZoom(options.initialZoom ?? 1);
    this.savedZoom = book.sheetData(this.sheetId).zoomScale;
    this.zoom = this.savedZoom === undefined ? this.sessionZoom : this.savedZoom / 100;
    this.selectionState = new GridSelection(
      { sheetId: this.sheetId, startRow: 0, startColumn: 0, endRow: 1, endColumn: 1 },
      (id) => book.sheetData(id).merges,
    );
    this.element = document.createElement('div');
    this.element.className = 'os-grid';
    this.element.tabIndex = 0;
    this.element.setAttribute('role', 'grid');
    this.element.setAttribute('aria-label', 'Spreadsheet');
    this.element.setAttribute('aria-multiselectable', 'true');
    this.element.setAttribute('aria-keyshortcuts', 'Shift+Space Control+Space');
    this.scroller = document.createElement('div');
    this.scroller.className = 'os-scroll';
    // Tab reaches the grid and its named scrollbars through the native focus order.
    this.scroller.tabIndex = -1;
    this.scroller.id = `os-scroll-${crypto.randomUUID()}`;
    this.spacer = document.createElement('div');
    this.scroller.append(this.spacer);
    this.canvas = document.createElement('canvas');
    this.canvas.className = 'os-canvas';
    this.canvas.setAttribute('aria-hidden', 'true');
    this.cellEditor = new CellEditor(
      book,
      () => this.sheetId,
      () => this.selection,
      this.selectionState,
      this.layoutState,
      () => {
        if (this.layoutState.dirty) this.layout();
      },
      this.scroller,
      this.scroller,
      () => !!this.options.readOnly,
      (error) => this.options.onError?.(error),
      () => {
        this.cellReferencePreview.clear();
        this.setFormulaReferences([]);
        this.cellReferenceMirror.hidden = true;
        this.cellReferenceMirror.replaceChildren();
        this.schedule();
      },
      (dirty) => {
        if (dirty) this.cancelHeaderOperation();
        this.options.onDraft?.(dirty);
      },
    );
    this.validationControl = new ValidationCellControl(
      book,
      this.abort.signal,
      () => this.schedule(),
      (target, value) => this.chooseValidationValue(target, value),
      (error) => this.options.onError?.(error),
    );
    this.formulaAssist = new FormulaAssist(
      this.cellEditor.element,
      this.abort.signal,
      'cell',
      () => ({
        book: this.book,
        sheetId: this.sheetId,
      }),
    );
    this.cellReferenceMirror.className = 'os-cell-reference-mirror';
    this.cellReferenceMirror.setAttribute('aria-hidden', 'true');
    this.cellReferenceMirror.hidden = true;
    this.ariaRow.className = 'os-sr-only';
    this.ariaRow.setAttribute('role', 'row');
    this.updateAccessibleCell();
    this.element.append(
      this.scroller,
      this.canvas,
      this.cellEditor.element,
      this.cellEditor.recovery,
      this.validationControl.element,
      this.cellReferenceMirror,
      this.formulaAssist.element,
      this.ariaRow,
    );
    this.element.setAttribute('aria-readonly', String(!!this.options.readOnly));
    container.append(this.element);
    const signal = this.abort.signal;
    this.headerResize = new HeaderResize(
      this.element,
      {
        target: (event) => this.headerResizeTarget(event),
        start: (target) => this.startHeaderResize(target),
        fit: (target) => void this.run(() => this.fitHeader(target)),
        resize: (target, size) => void this.run(() => this.applyHeaderSize(target, size)),
      },
      signal,
    );
    this.scrollbars = new GridScrollbars(this.element, this.scroller, signal);
    this.fillHandle = new FillHandle(
      this.element,
      this.scroller,
      {
        start: () => {
          const source = this.captureFillSource();
          if (!source || !this.fillCorner()) return;
          this.focus();
          return source;
        },
        hit: (point) => this.fillHit(point),
        headerInsets: () => this.layoutState,
        draw: () => this.schedule(),
        fill: (source, target) =>
          this.run(() => this.dragFill(source, target.selection, target.direction)),
        fillFromNeighbor: (source, signal) => this.run(() => this.fillFromNeighbor(source, signal)),
      },
      signal,
    );
    this.scroller.addEventListener(
      'scroll',
      () => {
        this.headerResize.cancel();
        if (this.cellEditor.isEditing) this.positionEditor();
        this.schedule();
      },
      { signal },
    );
    this.input = new GridInput(this.element, book, this.cellEditor, {
      selection: () => this.selection,
      select: (s) => this.setSelection(s),
      selectBetween: (a, b) => this.selectBetween(a, b),
      selectAxis: (axis) => {
        if (options.preserveContextFocus?.()) return false;
        const { startRow, endRow, startColumn, endColumn } = this.selection;
        if (axis === 'row') this.selectHeader(axis, endRow - 1, false, startRow);
        else this.selectHeader(axis, endColumn - 1, false, startColumn);
        return true;
      },
      hit: (e) => this.hit(e),
      selectHeader: (event) => {
        if (options.preserveContextFocus?.()) return false;
        const target = this.pointerTarget(event);
        if (!target || target.kind === 'cell') return false;
        this.selectHeader(target.kind, target.index, event.shiftKey);
        return true;
      },
      move: (r, c, extend) => this.move(r, c, extend),
      page: (direction, extend) => this.move(direction, 0, extend, true),
      dataJump: (rows, columns, extend) => this.run(() => this.dataJump(rows, columns, extend)),
      cancelDataJump: () => this.cancelDataJump(),
      end: (extend) => {
        const used = this.book.getSheetById(this.sheetId)!.getUsedRange().bounds;
        this.move(0, 0, extend, false, { row: used.endRow - 1, column: used.endColumn - 1 });
      },
      focus: () => this.focus(),
      run: (fn) => this.run(fn),
      range: () => this.activeRange(),
      clearContents: () => this.clearContents(),
      cut: () => {
        const range = this.activeRange();
        return writeWithValidationReview(
          book,
          () => cutClipboard(range, () => !this.disposed && !this.options.readOnly),
          this.validationReview(),
        );
      },
      fillDown: () => this.fill('fillDown'),
      focusValidationControl: () => this.validationControl.focus(),
      readOnly: () => !!this.options.readOnly,
      paste: (text, html) => (html ? this.pasteHTML(html, text) : this.pasteText(text)),
      positionEditor: () => this.positionEditor(),
      startKeyboardReference: () => this.options.onKeyboardReference?.() ?? false,
      referencePicker: options.referencePicker,
    });
    if (options.onContextMenu) {
      const canOpen = () =>
        !this.cellEditor.isEditing &&
        !this.cellEditor.isComposing &&
        !options.preserveContextFocus?.();
      this.element.addEventListener(
        'contextmenu',
        (event) => {
          if (!canOpen() || event.target === this.cellEditor.element) return;
          let target = this.pointerTarget(event);
          if (!target) return;
          if (target.kind === 'cell') {
            const merge = this.mergeAt(target.row, target.column);
            if (merge) target = { kind: 'cell', row: merge.startRow, column: merge.startColumn };
          }
          event.preventDefault();
          this.prepareContextSelection(target);
          options.onContextMenu?.(target, { x: event.clientX, y: event.clientY });
        },
        { signal },
      );
      this.element.addEventListener(
        'keydown',
        (event) => {
          if (
            event.defaultPrevented ||
            event.target !== this.element ||
            !canOpen() ||
            (event.key !== 'ContextMenu' && !(event.shiftKey && event.key === 'F10'))
          )
            return;
          event.preventDefault();
          const { startRow, startColumn } = this.selection;
          const target = this.headerAnchor
            ? {
                kind: this.headerAnchor.kind,
                index: this.headerAnchor.kind === 'row' ? startRow : startColumn,
              }
            : { kind: 'cell' as const, row: startRow, column: startColumn };
          options.onContextMenu?.(target, this.contextPoint(target));
        },
        { signal },
      );
    }
    const refreshCellReferences = () => {
      if (this.disposed || !this.cellEditor.isEditing || this.cellEditor.isComposing) return;
      const source = this.cellEditor.element.value;
      const sheetId = this.sheetId;
      this.cellReferencePreview.update(
        this.book,
        sheetId,
        source,
        (references) => {
          this.setFormulaReferences(references.map(({ selection }) => selection));
          const nodes: Node[] = [];
          let position = 0;
          references.forEach(({ start, end }, index) => {
            nodes.push(document.createTextNode(source.slice(position, start)));
            const mark = document.createElement('b');
            mark.textContent = source.slice(start, end);
            mark.style.textDecorationColor = formulaReferenceColor(index);
            nodes.push(mark);
            position = end;
          });
          nodes.push(document.createTextNode(source.slice(position)));
          this.cellReferenceMirror.replaceChildren(...nodes);
          this.cellReferenceMirror.hidden = references.length === 0;
          this.syncCellReferenceMirror();
        },
        () =>
          !this.disposed &&
          this.cellEditor.isEditing &&
          !this.cellEditor.isComposing &&
          document.activeElement === this.cellEditor.element &&
          this.sheetId === sheetId &&
          this.cellEditor.element.value === source,
      );
    };
    this.cellEditor.element.addEventListener(
      'focus',
      () => {
        this.positionEditor();
        this.validationControl.update();
        refreshCellReferences();
      },
      { signal },
    );
    this.cellEditor.element.addEventListener(
      'input',
      () => {
        this.cellEditor.updateDraft();
        refreshCellReferences();
      },
      { signal },
    );
    this.cellEditor.element.addEventListener(
      'compositionstart',
      () => {
        this.cellReferenceMirror.hidden = true;
      },
      { signal },
    );
    this.cellEditor.element.addEventListener('scroll', () => this.syncCellReferenceMirror(), {
      signal,
    });
    this.cellEditor.element.addEventListener(
      'compositionend',
      () => {
        queueMicrotask(refreshCellReferences);
      },
      { signal },
    );
    this.stop = book.onCommit((commit) => {
      this.cancelHeaderOperation();
      this.fillHandle.cancel();
      this.keyboardSelection = undefined;
      const active = book.getSheetById(this.sheetId);
      const hidden = active && book.sheetData(active.id).hidden;
      if (!active || hidden) {
        const restoreFocus = hidden && document.activeElement === this.cellEditor.element;
        if (hidden) this.cellEditor.retainDraftBeforeHidingSheet();
        this.setSheet(book.getSheets().find((s) => !book.sheetData(s.id).hidden)!.id);
        if (restoreFocus) this.focus();
      }
      const sh = book.sheetData(this.sheetId);
      if (sh.zoomScale !== this.savedZoom) this.adoptSheetZoom(sh.zoomScale);
      if (
        !commit.commands.length ||
        sh.filter ||
        commit.commands.some((command) =>
          [
            'core.axis.insert',
            'core.axis.delete',
            'core.axis.meta',
            'core.axis.visibility',
            'core.axis.visibilityAll',
            'core.axis.resize',
            'core.sheet.freeze',
            'core.sheet.headers',
            'core.sheet.filter',
          ].includes(command.type),
        )
      )
        this.layoutState.dirty = true;
      const sheet = book.getSheetById(this.sheetId)!;
      const previousSelection = this.selected;
      this.selected = {
        ...this.selected,
        startRow: Math.min(this.selected.startRow, sheet.rowCount - 1),
        endRow: Math.min(this.selected.endRow, sheet.rowCount),
        startColumn: Math.min(this.selected.startColumn, sheet.columnCount - 1),
        endColumn: Math.min(this.selected.endColumn, sheet.columnCount),
      };
      if (this.headerAnchor)
        this.selected = {
          ...this.selected,
          endRow: this.headerAnchor.kind === 'column' ? sheet.rowCount : this.selected.endRow,
          endColumn: this.headerAnchor.kind === 'row' ? sheet.columnCount : this.selected.endColumn,
        };
      else this.selected = this.expandSelection(this.selected);
      this.cellEditor.selectionChanged(this.selected);
      if (
        previousSelection.sheetId !== this.selected.sheetId ||
        previousSelection.startRow !== this.selected.startRow ||
        previousSelection.endRow !== this.selected.endRow ||
        previousSelection.startColumn !== this.selected.startColumn ||
        previousSelection.endColumn !== this.selected.endColumn
      ) {
        this.selectionRevision++;
        this.options.onSelection?.(this.selection);
      }
      if (this.cellEditor.isEditing) {
        this.positionEditor();
        refreshCellReferences();
        this.formulaAssist.refresh(true);
      }
      this.schedule();
    });
    this.stopData = book.onData(() => this.schedule());
    this.stopDispose = book.onDispose(() => this.dispose());
    this.resize = new ResizeObserver(() => {
      if (this.cellEditor.isEditing) this.positionEditor();
      this.schedule();
    });
    this.resize.observe(this.element);
    this.schedule();
  }
  get selection(): Selection {
    return { ...this.selected };
  }
  /** Changes whenever the active selection is set or structurally transformed. */
  get selectionVersion() {
    return this.selectionRevision;
  }
  get activeSheetId() {
    return this.sheetId;
  }
  get isComposing() {
    return this.cellEditor.isComposing;
  }
  setReadOnly(value: boolean) {
    this.options.readOnly = value;
    if (value) {
      this.cancelHeaderOperation();
      this.fillHandle.cancel();
      this.cancelEditing();
    }
    this.element.setAttribute('aria-readonly', String(value));
    this.schedule();
  }
  setZoom(value: number) {
    const zoom = checkedZoom(value);
    this.headerResize.cancel();
    this.sessionZoom = zoom;
    this.zoom = zoom;
    this.layoutState.dirty = true;
    if (this.cellEditor.isEditing) this.positionEditor();
    this.schedule();
  }
  getZoom() {
    return this.zoom;
  }
  getSessionZoom() {
    return this.sessionZoom;
  }
  private adoptSheetZoom(percent: number | undefined) {
    this.savedZoom = percent;
    this.zoom = percent === undefined ? this.sessionZoom : percent / 100;
    this.layoutState.dirty = true;
  }
  setSheet(id: string) {
    if (this.activateSheet(id))
      this.setSelection({ sheetId: id, startRow: 0, startColumn: 0, endRow: 1, endColumn: 1 });
  }
  private activateSheet(id: string) {
    if (this.cellEditor.isComposing) return false;
    if (!this.book.getSheetById(id)) throw new OpenSheetError('INVALID_ARGUMENT', 'Unknown sheet');
    if (this.book.sheetData(id).hidden)
      throw new OpenSheetError('INVALID_ARGUMENT', 'Show the hidden sheet before opening it');
    if (this.cellEditor.isEditing && !this.finishEditing()) return false;
    if (id !== this.sheetId) this.adoptSheetZoom(this.book.sheetData(id).zoomScale);
    this.sheetId = id;
    this.selectionState.resetMerges();
    this.scroller.scrollTop = 0;
    this.scroller.scrollLeft = 0;
    this.layoutState.dirty = true;
    return true;
  }
  setSelection(selection: Selection) {
    this.updateSelection(selection);
  }
  private updateSelection(selection: Selection, header?: Exclude<GridTarget, { kind: 'cell' }>) {
    if (this.disposed) return;
    const sheet = this.book.getSheetById(selection.sheetId);
    if (!sheet) throw new OpenSheetError('INVALID_ARGUMENT', 'Unknown sheet');
    sheet.range(selection);
    this.cancelHeaderOperation();
    this.fillHandle.cancel();
    this.fillHandle.place();
    if (this.applyingDataJump) this.applyingDataJump = false;
    else this.cancelDataJump();
    this.keyboardSelection = undefined;
    if (selection.sheetId !== this.sheetId && !this.activateSheet(selection.sheetId)) return;
    this.headerAnchor = header;
    this.selected = header ? { ...selection } : this.expandSelection(selection);
    this.selectionRevision++;
    this.selectionUpdates++;
    this.cellEditor.selectionChanged(this.selected);
    if (this.layoutState.dirty) this.layout();
    if (!header) this.revealCell(this.selected.startRow, this.selected.startColumn);
    this.options.onSelection?.(this.selection);
    this.schedule();
  }
  private mergeAt(row: number, column: number) {
    return this.selectionState.mergeAt(row, column, this.sheetId);
  }
  private expandSelection(selection: Selection) {
    return this.selectionState.expand(selection);
  }
  private selectBetween(a: { row: number; column: number }, b: { row: number; column: number }) {
    this.setSelection({
      sheetId: this.sheetId,
      startRow: Math.min(a.row, b.row),
      endRow: Math.max(a.row, b.row) + 1,
      startColumn: Math.min(a.column, b.column),
      endColumn: Math.max(a.column, b.column) + 1,
    });
  }
  private activeRange() {
    return this.book.getSheetById(this.sheetId)!.range(this.selected);
  }
  focus() {
    this.element.focus();
  }
  private async run(fn: () => unknown) {
    try {
      await fn();
    } catch (e) {
      if (!this.disposed) this.options.onError?.(e);
    }
  }
  private layout() {
    this.layoutState.rebuild(this.book, this.sheetId, this.zoom, this.spacer);
  }
  private position(row: number, column: number) {
    return this.layoutState.position(
      row,
      column,
      this.book.sheetData(this.sheetId).freeze,
      this.scroller,
    );
  }
  private pointerTarget(e: MouseEvent) {
    if (this.layoutState.dirty) this.layout();
    return this.layoutState.target(
      e,
      this.element,
      this.book.sheetData(this.sheetId).freeze,
      this.scroller,
    );
  }
  get selectionAxis() {
    return this.headerAnchor?.kind;
  }
  private selectHeader(
    kind: 'row' | 'column',
    index: number,
    extend = false,
    selectionAnchor?: number,
  ) {
    const prior = this.headerAnchor;
    const sheet = this.book.getSheetById(this.sheetId)!;
    const axisSize = kind === 'row' ? sheet.rowCount : sheet.columnCount;
    const anchor = Math.min(
      selectionAnchor ?? (extend && prior?.kind === kind ? prior.index : index),
      axisSize - 1,
    );
    this.updateSelection(
      {
        sheetId: sheet.id,
        startRow: kind === 'row' ? Math.min(anchor, index) : 0,
        endRow: kind === 'row' ? Math.max(anchor, index) + 1 : sheet.rowCount,
        startColumn: kind === 'column' ? Math.min(anchor, index) : 0,
        endColumn: kind === 'column' ? Math.max(anchor, index) + 1 : sheet.columnCount,
      },
      { kind, index: anchor },
    );
    this.focus();
  }
  private prepareContextSelection(target: GridTarget) {
    const selection = this.selection;
    if (target.kind === 'cell') {
      const { row, column } = target;
      if (
        row < selection.startRow ||
        row >= selection.endRow ||
        column < selection.startColumn ||
        column >= selection.endColumn
      )
        this.selectBetween(target, target);
      return;
    }
    const row = target.kind === 'row';
    const start = row ? selection.startRow : selection.startColumn;
    const end = row ? selection.endRow : selection.endColumn;
    const inside = target.index >= start && target.index < end;
    if (inside && this.headerAnchor?.kind === target.kind) return;
    if (inside && !this.headerAnchor) this.selectHeader(target.kind, end - 1, false, start);
    else this.selectHeader(target.kind, target.index);
  }
  contextPoint(target: GridTarget) {
    if (this.layoutState.dirty) this.layout();
    const rect = this.element.getBoundingClientRect();
    const row = target.kind === 'cell' ? target.row : target.kind === 'row' ? target.index : 0;
    const column =
      target.kind === 'cell' ? target.column : target.kind === 'column' ? target.index : 0;
    const point = this.position(row, column);
    const { headerWidth, headerHeight } = this.layoutState;
    return {
      x: rect.left + (target.kind === 'row' ? headerWidth : Math.max(headerWidth, point.x)),
      y: rect.top + (target.kind === 'column' ? headerHeight : Math.max(headerHeight, point.y)),
    };
  }
  private hit(e: MouseEvent) {
    if (this.layoutState.dirty) this.layout();
    return this.layoutState.hit(
      e,
      this.element,
      this.book.sheetData(this.sheetId).freeze,
      this.scroller,
    );
  }
  private canResizeHeader() {
    return (
      !this.disposed &&
      !this.options.readOnly &&
      !this.book.isReadOnly &&
      !this.book.persistenceState.pending &&
      !this.cellEditor.isEditing &&
      !this.cellEditor.isPending &&
      !this.cellEditor.isComposing &&
      !this.options.preserveContextFocus?.()
    );
  }
  private headerResizeTarget(event: MouseEvent) {
    if (
      !(event.target instanceof Node) ||
      (!this.scroller.contains(event.target) && event.target !== this.canvas) ||
      event.button > 0 ||
      event.altKey ||
      event.ctrlKey ||
      event.metaKey ||
      event.shiftKey ||
      !this.canResizeHeader()
    )
      return;
    if (this.layoutState.dirty) this.layout();
    return this.layoutState.headerBorder(
      event,
      this.element,
      this.book.sheetData(this.sheetId).freeze,
      this.scroller,
    );
  }
  private cancelHeaderFit() {
    this.headerFit?.abort();
    this.headerFit = undefined;
  }
  private cancelHeaderOperation() {
    this.cancelHeaderFit();
    this.headerResize?.cancel();
  }
  private headerSize({ kind, index }: AxisHeader) {
    const { rows, rowOrder, columns, columnOrder } = this.book.sheetData(this.sheetId);
    return kind === 'row'
      ? (rows[rowOrder[index]]?.size ?? 30)
      : (columns[columnOrder[index]]?.size ?? 128);
  }
  private startHeaderResize(target: AxisHeader) {
    this.cancelHeaderFit();
    const { kind, index } = target;
    const row = kind === 'row';
    const point = this.position(row ? index : 0, row ? 0 : index);
    const size = this.headerSize(target);
    const zoom = this.zoom;
    const revision = this.book.revision;
    return {
      size,
      edge: (row ? point.y : point.x) + size * zoom,
      zoom,
      isCurrent: () => this.book.revision === revision && this.canResizeHeader(),
    };
  }
  private async applyHeaderSize(target: AxisHeader, size: number) {
    if (this.headerSize(target) === size) return;
    const sheet = this.book.getSheetById(this.sheetId)!;
    await (target.kind === 'row'
      ? sheet.setRowsHeight(target.index, 1, size)
      : sheet.setColumnsWidth(target.index, 1, size));
  }
  private async fitHeader(target: AxisHeader) {
    const { kind, index } = target;
    this.cancelHeaderFit();
    const controller = new AbortController();
    this.headerFit = controller;
    const { signal } = controller;
    const revision = this.book.revision;
    const sheet = this.book.getSheetById(this.sheetId)!;
    const row = kind === 'row';
    const selection = {
      sheetId: sheet.id,
      startRow: row ? index : 0,
      endRow: row ? index + 1 : sheet.rowCount,
      startColumn: row ? 0 : index,
      endColumn: row ? sheet.columnCount : index + 1,
    };
    const isCurrent = () =>
      this.headerFit === controller && this.book.revision === revision && this.canResizeHeader();
    let size: number | undefined;
    try {
      const measure = row ? measureRowHeights : measureColumnWidths;
      const sizes = await measure(this.book, selection, { signal, isCurrent });
      if (!isCurrent()) return;
      size = sizes.get(index);
    } catch (error) {
      if (isCurrent()) throw error;
    } finally {
      if (this.headerFit === controller) this.headerFit = undefined;
    }
    if (size !== undefined) await this.applyHeaderSize(target, size);
  }
  private canDragFill() {
    return (
      !this.disposed &&
      !this.options.readOnly &&
      !this.book.isReadOnly &&
      !this.book.persistenceState.pending &&
      !this.cellEditor.isEditing &&
      !this.cellEditor.isPending &&
      !this.cellEditor.isComposing &&
      !this.headerAnchor &&
      !this.options.preserveContextFocus?.()
    );
  }
  private captureFillSource(): FillSource | undefined {
    if (!this.canDragFill()) return;
    return {
      selection: this.selection,
      revision: this.book.revision,
      selectionVersion: this.selectionRevision,
    };
  }
  /** Repeat the current selection down to the end of the adjacent run of inputs. */
  async fillDownFromNeighbor(): Promise<void> {
    const source = this.captureFillSource();
    if (source) await this.fillHandle.startFromNeighbor(source);
  }
  private fillCorner() {
    if (this.layoutState.dirty) this.layout();
    const selection = this.selected;
    const row = selection.endRow - 1;
    const column = selection.endColumn - 1;
    const { freeze, merges } = this.book.sheetData(this.sheetId);
    const point = this.position(row, column);
    const { columnOffsets, rowOffsets, headerWidth, headerHeight } = this.layoutState;
    const x = point.x + columnOffsets[column + 1] - columnOffsets[column];
    const y = point.y + rowOffsets[row + 1] - rowOffsets[row];
    const left =
      column >= freeze.columns ? headerWidth + columnOffsets[freeze.columns] : headerWidth;
    const top = row >= freeze.rows ? headerHeight + rowOffsets[freeze.rows] : headerHeight;
    if (
      x < left + 10 ||
      y < top + 10 ||
      x > this.scroller.clientWidth ||
      y > this.scroller.clientHeight ||
      columnOffsets[column] === columnOffsets[column + 1] ||
      rowOffsets[row] === rowOffsets[row + 1] ||
      merges.some(
        (merge) =>
          merge.startRow < selection.endRow &&
          merge.endRow > selection.startRow &&
          merge.startColumn < selection.endColumn &&
          merge.endColumn > selection.startColumn,
      )
    )
      return;
    return { x, y };
  }
  private fillHit(point: Pick<MouseEvent, 'clientX' | 'clientY'>) {
    if (this.layoutState.dirty) this.layout();
    const { columnOffsets, rowOffsets, headerWidth, headerHeight } = this.layoutState;
    const lastRow = rowOffsets.length - 2;
    const lastColumn = columnOffsets.length - 2;
    const last = this.position(lastRow, lastColumn);
    const right = Math.min(
      this.scroller.clientWidth,
      last.x + columnOffsets[lastColumn + 1] - columnOffsets[lastColumn],
    );
    const bottom = Math.min(
      this.scroller.clientHeight,
      last.y + rowOffsets[lastRow + 1] - rowOffsets[lastRow],
    );
    if (right <= headerWidth || bottom <= headerHeight) return null;
    const { left, top } = this.element.getBoundingClientRect();
    return this.layoutState.hit(
      {
        clientX: Math.max(left + headerWidth, Math.min(point.clientX, left + right - 0.5)),
        clientY: Math.max(top + headerHeight, Math.min(point.clientY, top + bottom - 0.5)),
      },
      this.element,
      this.book.sheetData(this.sheetId).freeze,
      this.scroller,
    );
  }
  private async dragFill(
    source: FillSource,
    selection: Selection,
    direction: 'Down' | 'Up' | 'Left' | 'Right',
    signal?: AbortSignal,
  ) {
    if (signal?.aborted || !this.isCurrentFillSource(source)) return;
    const horizontal = direction === 'Left' || direction === 'Right';
    const { startColumn, endColumn, startRow, endRow } = source.selection;
    const { sheetId, ...range } = selection;
    const commit = await executeWithValidationReview(
      this.book,
      {
        protocolVersion: 1,
        workbookId: this.book.id,
        commandId: crypto.randomUUID(),
        baseRevision: source.revision,
        type: `core.cells.fill${direction}`,
        payload: {
          sheetId,
          range,
          sourceSize: horizontal ? endColumn - startColumn : endRow - startRow,
        },
      },
      { ...this.validationReview(), signal: signal ?? this.abort.signal },
    );
    if (
      !this.disposed &&
      this.selectionRevision === source.selectionVersion &&
      this.book.revision === (commit?.revision ?? source.revision)
    )
      this.setSelection(selection);
  }
  private isCurrentFillSource(source: FillSource) {
    return (
      this.canDragFill() &&
      source.selectionVersion === this.selectionRevision &&
      source.revision === this.book.revision
    );
  }
  private async fillFromNeighbor(source: FillSource, signal: AbortSignal) {
    const { sheetId, startRow, endRow, startColumn, endColumn } = source.selection;
    const sheet = this.book.getSheetById(sheetId)!;
    // Look one row beyond the command limit so an oversized fill is rejected in full.
    const maxRows = Math.floor(LIMITS.rangeCells / (endColumn - startColumn));
    const end = Math.min(sheet.rowCount, Math.max(endRow, startRow + maxRows) + 1);
    try {
      for (const column of [startColumn - 1, endColumn]) {
        if (column < 0 || column >= sheet.columnCount) continue;
        let row = endRow;
        while (row < end) {
          if (signal.aborted || !this.isCurrentFillSource(source)) return;
          const endBatch = Math.min(row + 128, end);
          const { cells } = await this.book.readCells(
            sheetId,
            { startRow: row, endRow: endBatch, startColumn: column, endColumn: column + 1 },
            { fields: ['input'], signal },
          );
          const blank = cells.findIndex((cell) => cell.input?.type === 'blank');
          row = blank < 0 ? endBatch : row + blank;
          if (blank >= 0) break;
        }
        if (row > endRow) {
          await this.dragFill(source, { ...source.selection, endRow: row }, 'Down', signal);
          return;
        }
      }
    } catch (error) {
      if (!signal.aborted) throw error;
    }
  }
  private schedule() {
    if (this.raf || this.disposed) return;
    this.raf = requestAnimationFrame(() => {
      this.raf = 0;
      const wait = this.paintWait;
      this.paintWait = undefined;
      if (!wait) {
        this.draw();
        return;
      }
      try {
        const start = performance.now();
        this.draw();
        wait.resolve({ start, end: performance.now() });
      } catch (error) {
        wait.reject(error);
      }
    });
  }
  private waitForPaint() {
    if (this.disposed) return Promise.resolve();
    if (this.paintWait) return this.paintWait.pending;
    let resolve!: PaintWait['resolve'];
    let reject!: PaintWait['reject'];
    const pending = new Promise<PaintTiming | undefined>((done, fail) => {
      resolve = done;
      reject = fail;
    });
    this.paintWait = { pending, resolve, reject };
    this.schedule();
    return pending;
  }
  private draw() {
    if (this.disposed) return;
    if (this.layoutState.dirty) this.layout();
    this.scrollbars.update();
    void this.prepareViewport();
    const conditional = this.prepareConditionalViewport();
    paintGrid(
      this.book,
      this.sheetId,
      this.selected,
      this.zoom,
      this.layoutState,
      this.selectionState,
      this.canvas,
      this.scroller,
      this.formulaReferences,
      conditional && { axes: conditional.axes, styles: conditional.request.styles },
      this.fillHandle.preview,
    );
    this.updateAccessibleCell();
    this.fillHandle.place(this.canDragFill() ? this.fillCorner() : undefined);
    this.updateValidationControl();
  }
  private updateAccessibleCell() {
    const { sheetId, startRow, startColumn, endRow, endColumn } = this.selected;
    const sheet = this.book.sheetData(sheetId);
    updateAttribute(this.element, 'aria-rowcount', String(sheet.rowOrder.length));
    updateAttribute(this.element, 'aria-colcount', String(sheet.columnOrder.length));
    const merge = sheet.merges.length
      ? this.selectionState.mergeAt(startRow, startColumn, sheetId)
      : undefined;
    const row = merge?.startRow ?? startRow;
    const column = merge?.startColumn ?? startColumn;
    const rowSpan = merge ? merge.endRow - row : 1;
    const columnSpan = merge ? merge.endColumn - column : 1;
    const oneCell =
      row === startRow &&
      column === startColumn &&
      row + rowSpan === endRow &&
      column + columnSpan === endColumn;
    const range = oneCell
      ? undefined
      : `Selected ${address(startRow, startColumn)} through ${address(endRow - 1, endColumn - 1)}`;
    const selectedCell = this.book.peekCell(sheetId, row, column);
    const display =
      visibleFormula(selectedCell, sheet.showFormulas) ??
      (sheet.showZeros === false && this.book.peekValue(sheetId, row, column) === 0
        ? ''
        : this.book.peekDisplay(sheetId, row, column));
    const text = `${address(row, column)}: ${display}${selectedCell?.note !== undefined ? '. Has note' : ''}${selectedCell?.link ? '. Has link' : ''}`;
    const position = `${sheetId}:${row}:${column}:${sheet.rowOrder[row]}:${sheet.columnOrder[column]}`;
    const previous = this.ariaCell;
    let cell = previous;
    if (!cell || this.ariaPosition !== position) {
      cell = document.createElement('div');
      cell.id = `os-active-${crypto.randomUUID()}`;
      cell.setAttribute('role', 'gridcell');
      cell.setAttribute('aria-colindex', String(column + 1));
      cell.setAttribute('aria-selected', 'true');
    }
    if (cell.textContent !== text) cell.textContent = text;
    updateAttribute(cell, 'aria-rowspan', rowSpan > 1 ? String(rowSpan) : undefined);
    updateAttribute(cell, 'aria-colspan', columnSpan > 1 ? String(columnSpan) : undefined);
    updateAttribute(cell, 'aria-description', range);
    if (cell !== previous) {
      // Set the complete cell state before publishing the new focus target.
      updateAttribute(this.ariaRow, 'aria-rowindex', String(row + 1));
      this.ariaRow.append(cell);
      this.element.setAttribute('aria-activedescendant', cell.id);
      previous?.remove();
      this.ariaCell = cell;
      this.ariaPosition = position;
    }
  }
  private prepareConditionalViewport() {
    if (!this.book.hasConditionalFormats(this.sheetId)) {
      this.conditionalStyles.clear();
      return;
    }
    const axes = this.layoutState.visibleAxes(
      this.scroller,
      this.book.sheetData(this.sheetId).freeze,
    );
    const request = this.conditionalStyles.update(
      this.book,
      this.sheetId,
      axes,
      this.selectionState,
      () => this.schedule(),
      this.options.onError,
    );
    return { axes, request };
  }
  private updateValidationControl() {
    const { sheetId, startRow: row, startColumn: column, endRow, endColumn } = this.selected;
    const stamp = this.book.validationListMetadataId(sheetId);
    if (
      !stamp ||
      this.options.readOnly ||
      this.cellEditor.isEditing ||
      endRow !== row + 1 ||
      endColumn !== column + 1 ||
      !this.book.isLoaded(sheetId, row, column)
    ) {
      this.validationControl.update();
      return;
    }
    const freeze = this.book.sheetData(sheetId).freeze;
    const { x, y } = this.position(row, column);
    const { rowOffsets, columnOffsets, headerWidth, headerHeight } = this.layoutState;
    const left = Math.max(
      x,
      column < freeze.columns ? headerWidth : headerWidth + columnOffsets[freeze.columns],
    );
    const top = Math.max(
      y,
      row < freeze.rows ? headerHeight : headerHeight + rowOffsets[freeze.rows],
    );
    const right = Math.min(
      this.scroller.clientWidth,
      x + columnOffsets[column + 1] - columnOffsets[column],
    );
    const bottom = Math.min(this.scroller.clientHeight, y + rowOffsets[row + 1] - rowOffsets[row]);
    if (right - left < 24 || bottom - top < 20) {
      this.validationControl.update();
      return;
    }
    this.validationControl.update({
      stamp,
      sheetId,
      row,
      column,
      revision: this.book.revision,
      selectionVersion: this.selectionRevision,
      x: right - 24,
      y: top + Math.floor((bottom - top - 20) / 2),
      value: this.book.peekValue(sheetId, row, column),
    });
  }
  private async chooseValidationValue(
    target: ValidationCellTarget,
    value: string | number | boolean,
  ) {
    if (
      this.disposed ||
      this.options.readOnly ||
      this.cellEditor.isEditing ||
      this.selectionRevision !== target.selectionVersion ||
      this.book.revision !== target.revision ||
      this.book.persistenceState.pending
    )
      throw new OpenSheetError(
        'REVISION_CONFLICT',
        'Selection or workbook changed. Choose the value again.',
      );
    const { sheetId, row, column } = target;
    const options = this.validationReview();
    await writeWithValidationReview(
      this.book,
      () =>
        this.book.execute(
          {
            protocolVersion: 1,
            workbookId: this.book.id,
            commandId: crypto.randomUUID(),
            baseRevision: target.revision,
            type: 'core.cells.set',
            payload: { sheetId, cells: [{ row, column, input: toInput(value) }] },
          },
          { signal: options.signal },
        ),
      options,
    );
  }
  private viewportRanges(): Selection[] {
    const sh = this.book.sheetData(this.sheetId),
      row = this.layoutState.index(this.layoutState.rowOffsets, this.scroller.scrollTop),
      col = this.layoutState.index(this.layoutState.columnOffsets, this.scroller.scrollLeft);
    const range = {
      sheetId: sh.id,
      startRow: row,
      endRow: Math.min(
        sh.rowOrder.length,
        this.layoutState.index(
          this.layoutState.rowOffsets,
          this.scroller.scrollTop + this.scroller.clientHeight,
        ) + 1,
      ),
      startColumn: col,
      endColumn: Math.min(
        sh.columnOrder.length,
        this.layoutState.index(
          this.layoutState.columnOffsets,
          this.scroller.scrollLeft + this.scroller.clientWidth,
        ) + 1,
      ),
    };
    const frozenRows = Math.min(
      sh.freeze.rows,
      this.layoutState.index(this.layoutState.rowOffsets, this.scroller.clientHeight) + 1,
    );
    const frozenColumns = Math.min(
      sh.freeze.columns,
      this.layoutState.index(this.layoutState.columnOffsets, this.scroller.clientWidth) + 1,
    );
    const ranges = [range];
    if (sh.freeze.rows) ranges.push({ ...range, startRow: 0, endRow: frozenRows });
    if (sh.freeze.columns)
      ranges.push({
        ...range,
        startColumn: 0,
        endColumn: frozenColumns,
      });
    if (sh.freeze.rows && sh.freeze.columns)
      ranges.push({
        sheetId: sh.id,
        startRow: 0,
        endRow: frozenRows,
        startColumn: 0,
        endColumn: frozenColumns,
      });
    if (sh.merges.length) {
      const axes = this.layoutState.visibleAxes(this.scroller, sh.freeze);
      const anchors = new Set<Rect>();
      for (const visibleRow of axes.rows)
        for (const merge of this.selectionState.mergesAtRow(visibleRow, sh.id))
          if (
            axes.columns.some((column) => column >= merge.startColumn && column < merge.endColumn)
          )
            anchors.add(merge);
      for (const anchor of anchors) {
        const { startRow, startColumn } = anchor;
        if (
          ranges.some(
            (r) =>
              startRow >= r.startRow &&
              startRow < r.endRow &&
              startColumn >= r.startColumn &&
              startColumn < r.endColumn,
          )
        )
          continue;
        ranges.push({
          sheetId: sh.id,
          startRow,
          endRow: startRow + 1,
          startColumn,
          endColumn: startColumn + 1,
        });
      }
    }
    return ranges;
  }
  private prepareViewport(): Promise<void> {
    if (this.fetching) return this.fetching;
    if (this.disposed) return Promise.resolve();
    const revision = this.book.revision;
    this.fetching = (async () => {
      try {
        for (const range of this.viewportRanges()) {
          if (this.disposed || this.book.revision !== revision) break;
          await this.book.prefetch(range.sheetId, range);
        }
      } catch (error) {
        if (!this.disposed) {
          this.fetchError = error;
          this.options.onError?.(error);
        }
      } finally {
        this.fetching = undefined;
        // Stale reads may finish without a data notification or another paint queued.
        if (!this.disposed && this.book.revision !== revision) this.schedule();
      }
    })();
    return this.fetching;
  }
  private async waitForFetch(fetch: Promise<void>) {
    if (this.disposed) return;
    let finish!: () => void;
    const disposed = new Promise<void>((resolve) => {
      finish = resolve;
    });
    this.abort.signal.addEventListener('abort', finish, { once: true });
    try {
      await Promise.race([fetch, disposed]);
    } finally {
      this.abort.signal.removeEventListener('abort', finish);
    }
  }
  /** Optionally record synchronous phases for diagnostics; timings include scheduler delays. */
  async ready(timing?: {
    layoutMs?: number;
    previousFetchMs?: number;
    viewportFetchMs?: number;
    frameWaitMs?: number;
    drawMs?: number;
  }) {
    let phaseStart = timing ? performance.now() : 0;
    if (timing) {
      timing.layoutMs =
        timing.previousFetchMs =
        timing.viewportFetchMs =
        timing.frameWaitMs =
        timing.drawMs =
          0;
    }
    const record = (key: 'layoutMs' | 'previousFetchMs' | 'viewportFetchMs') => {
      if (!timing) return;
      const now = performance.now();
      timing[key] = timing[key]! + now - phaseStart;
      phaseStart = now;
    };
    while (!this.disposed) {
      if (this.layoutState.dirty) this.layout();
      record('layoutMs');
      while (this.fetching && !this.disposed) await this.waitForFetch(this.fetching);
      if (this.disposed) return;
      if (this.fetchError) {
        const error = this.fetchError;
        this.fetchError = undefined;
        throw error;
      }
      record('previousFetchMs');
      if (this.layoutState.dirty) continue;
      const sheet = this.sheetId,
        revision = this.book.revision,
        zoom = this.zoom,
        top = this.scroller.scrollTop,
        left = this.scroller.scrollLeft,
        width = this.scroller.clientWidth,
        height = this.scroller.clientHeight;
      await this.waitForFetch(this.prepareViewport());
      if (this.disposed) return;
      if (this.fetchError) {
        const error = this.fetchError;
        this.fetchError = undefined;
        throw error;
      }
      if (this.layoutState.dirty) continue;
      const conditional = this.prepareConditionalViewport();
      if (conditional) await this.waitForFetch(conditional.request.pending);
      record('viewportFetchMs');
      const painted = await this.waitForPaint();
      if (this.disposed) return;
      if (timing && painted) {
        timing.frameWaitMs! += painted.start - phaseStart;
        timing.drawMs! += painted.end - painted.start;
        phaseStart = painted.end;
      }
      if (
        !this.layoutState.dirty &&
        this.sheetId === sheet &&
        this.book.revision === revision &&
        this.zoom === zoom &&
        this.scroller.scrollTop === top &&
        this.scroller.scrollLeft === left &&
        this.scroller.clientWidth === width &&
        this.scroller.clientHeight === height
      )
        return;
    }
  }
  startEditing(text?: string) {
    this.cancelDataJump();
    this.cellEditor.start(text);
  }
  private positionEditor() {
    this.cellEditor.position();
    const style = this.cellEditor.element.style;
    Object.assign(this.cellReferenceMirror.style, {
      left: style.left,
      top: style.top,
      width: style.width,
      height: style.height,
    });
    this.syncCellReferenceMirror();
    this.positionAssist();
  }
  private syncCellReferenceMirror() {
    this.cellReferenceMirror.scrollTop = this.cellEditor.element.scrollTop;
    this.cellReferenceMirror.scrollLeft = this.cellEditor.element.scrollLeft;
  }
  private positionAssist() {
    const width = Math.max(0, Math.min(320, this.scroller.clientWidth - 8));
    const left = Math.max(
      0,
      Math.min(this.cellEditor.element.offsetLeft, this.scroller.clientWidth - width),
    );
    const bottom = this.cellEditor.element.offsetTop + this.cellEditor.element.offsetHeight;
    const top = Math.max(0, Math.min(bottom, this.scroller.clientHeight - 150));
    Object.assign(this.formulaAssist.element.style, {
      left: `${left}px`,
      top: `${top}px`,
      right: 'auto',
      width: `${width}px`,
      maxHeight: `${Math.max(0, Math.min(260, this.scroller.clientHeight - top - 4))}px`,
    });
  }
  finishEditing(): boolean {
    return this.cellEditor.finish();
  }
  cancelEditing() {
    this.cellEditor.cancel();
  }
  private cancelDataJump() {
    this.dataJumpEpoch++;
    this.dataJumpQueue = [];
    this.dataJumpAbort?.abort();
    this.dataJumpAbort = undefined;
  }
  private async dataJump(rows: number, columns: number, extend: boolean) {
    if (this.book.persistenceState.pending)
      throw new OpenSheetError('BUSY', 'Wait for saving to finish, then retry the action.');
    if (this.dataJumpQueue.length >= 64)
      throw new OpenSheetError('BUSY', 'Wait for navigation to finish, then retry the action.');
    this.dataJumpQueue.push({ rows, columns, extend });
    const epoch = this.dataJumpEpoch;
    if (this.dataJumpProcessing === epoch) return;
    this.dataJumpProcessing = epoch;
    try {
      while (this.dataJumpEpoch === epoch && this.dataJumpQueue.length) {
        const next = this.dataJumpQueue.shift()!;
        await this.applyDataJump(next.rows, next.columns, next.extend);
      }
    } catch (error) {
      if (this.dataJumpEpoch === epoch) this.cancelDataJump();
      throw error;
    } finally {
      if (this.dataJumpProcessing === epoch) this.dataJumpProcessing = undefined;
    }
  }
  private async applyDataJump(rows: number, columns: number, extend: boolean) {
    if (this.book.persistenceState.pending) {
      this.cancelDataJump();
      return;
    }
    const controller = new AbortController();
    this.dataJumpAbort = controller;
    const selected = this.selected,
      sheet = this.sheetId,
      selectionRevision = this.selectionRevision;
    const focus = extend ? this.keyboardSelection?.focus : undefined;
    const origin = focus ?? {
      row: extend ? selected.endRow - 1 : selected.startRow,
      column: extend ? selected.endColumn - 1 : selected.startColumn,
    };
    try {
      const result = await this.book.navigateData(
        sheet,
        origin.row,
        origin.column,
        rows ? 'row' : 'column',
        (rows || columns) as -1 | 1,
        { signal: controller.signal },
      );
      if (
        this.disposed ||
        controller.signal.aborted ||
        this.dataJumpAbort !== controller ||
        this.cellEditor.isEditing ||
        this.cellEditor.isPending ||
        this.cellEditor.isComposing ||
        this.book.persistenceState.pending ||
        this.sheetId !== sheet ||
        this.selectionRevision !== selectionRevision
      )
        return;
      this.dataJumpAbort = undefined;
      this.applyingDataJump = true;
      try {
        this.move(0, 0, extend, false, result);
      } finally {
        this.applyingDataJump = false;
      }
    } catch (error) {
      if (!controller.signal.aborted) throw error;
    } finally {
      if (this.dataJumpAbort === controller) this.dataJumpAbort = undefined;
    }
  }
  private move(dr: number, dc: number, extend = false, page = false, target?: CellPosition) {
    if (this.layoutState.dirty) this.layout();
    const sh = this.book.getSheetById(this.sheetId)!;
    const old = this.selected;
    const merge = this.mergeAt(old.startRow, old.startColumn);
    const exactMerge =
      merge &&
      old.startRow === merge.startRow &&
      old.endRow === merge.endRow &&
      old.startColumn === merge.startColumn &&
      old.endColumn === merge.endColumn;
    const previousKeyboard = extend ? this.keyboardSelection : undefined;
    const anchor = previousKeyboard?.anchor ?? { row: old.startRow, column: old.startColumn };
    let originRow = extend
      ? (previousKeyboard?.focus.row ?? (exactMerge && dr < 0 ? old.startRow : old.endRow - 1))
      : exactMerge && dr > 0
        ? old.endRow - 1
        : old.startRow;
    let originColumn = extend
      ? (previousKeyboard?.focus.column ??
        (exactMerge && dc < 0 ? old.startColumn : old.endColumn - 1))
      : exactMerge && dc > 0
        ? old.endColumn - 1
        : old.startColumn;
    if (previousKeyboard) {
      const focusedMerge = this.mergeAt(originRow, originColumn);
      if (focusedMerge) {
        if (dr < 0) originRow = focusedMerge.startRow;
        else if (dr > 0) originRow = focusedMerge.endRow - 1;
        if (dc < 0) originColumn = focusedMerge.startColumn;
        else if (dc > 0) originColumn = focusedMerge.endColumn - 1;
      }
    }
    if (target) {
      dr = target.row - originRow;
      dc = target.column - originColumn;
    }
    if (page) {
      const direction = Math.sign(dr);
      const frozen = this.book.sheetData(this.sheetId).freeze.rows;
      const viewport = Math.max(
        1,
        this.scroller.clientHeight -
          this.layoutState.headerHeight -
          this.layoutState.rowOffsets[frozen],
      );
      const target = this.layoutState.index(
        this.layoutState.rowOffsets,
        this.layoutState.rowOffsets[originRow] + direction * viewport,
      );
      dr = target === originRow ? direction : target - originRow;
    }
    let row = Math.max(0, Math.min(sh.rowCount - 1, originRow + dr)),
      column = Math.max(0, Math.min(sh.columnCount - 1, originColumn + dc));
    row = this.layoutState.visibleIndex(this.layoutState.rowOffsets, row, dr);
    column = this.layoutState.visibleIndex(this.layoutState.columnOffsets, column, dc);
    const selectionRevision = this.selectionRevision;
    this.selectBetween(extend ? anchor : { row, column }, {
      row,
      column,
    });
    if (this.disposed || this.selectionRevision !== selectionRevision + 1) return;
    if (extend) this.keyboardSelection = { anchor, focus: { row, column } };
    this.revealCell(row, column);
  }
  private revealCell(row: number, column: number) {
    const merge = this.mergeAt(row, column);
    row = merge?.startRow ?? row;
    column = merge?.startColumn ?? column;
    const p = this.position(row, column);
    const { headerWidth, headerHeight } = this.layoutState;
    const frozen = this.book.sheetData(this.sheetId).freeze;
    const frozenHeight = this.layoutState.rowOffsets[frozen.rows];
    const frozenWidth = this.layoutState.columnOffsets[frozen.columns];
    const rowHeight = Math.min(
      this.layoutState.rowOffsets[merge?.endRow ?? row + 1] - this.layoutState.rowOffsets[row],
      Math.max(0, this.scroller.clientHeight - headerHeight - frozenHeight),
    );
    const columnWidth = Math.min(
      this.layoutState.columnOffsets[merge?.endColumn ?? column + 1] -
        this.layoutState.columnOffsets[column],
      Math.max(0, this.scroller.clientWidth - headerWidth - frozenWidth),
    );
    if (merge && row < frozen.rows && merge.endRow > frozen.rows) {
      // The scrollable part starts at the freeze line, so any scroll hides part of it.
      this.scroller.scrollTop = 0;
    } else if (row >= frozen.rows) {
      if (p.y < headerHeight + frozenHeight)
        this.scroller.scrollTop = Math.max(0, this.layoutState.rowOffsets[row] - frozenHeight);
      else if (p.y + rowHeight > this.scroller.clientHeight)
        this.scroller.scrollTop += p.y + rowHeight - this.scroller.clientHeight;
    }
    if (merge && column < frozen.columns && merge.endColumn > frozen.columns) {
      this.scroller.scrollLeft = 0;
    } else if (column >= frozen.columns) {
      if (p.x < headerWidth + frozenWidth)
        this.scroller.scrollLeft = Math.max(
          0,
          this.layoutState.columnOffsets[column] - frozenWidth,
        );
      else if (p.x + columnWidth > this.scroller.clientWidth)
        this.scroller.scrollLeft += p.x + columnWidth - this.scroller.clientWidth;
    }
  }
  moveSelection(rows: number, columns: number, extend = false) {
    if (![rows, columns].every((value) => Number.isInteger(value) && Math.abs(value) <= 1))
      throw new OpenSheetError('INVALID_ARGUMENT', 'Selection movement must be at most one cell');
    this.move(rows, columns, extend);
  }
  takeFormulaDraft() {
    return this.cellEditor.takeFormulaDraft();
  }
  setFormulaReferences(selections: Selection[]) {
    if (selections.length > 64)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Too many formula references');
    if (!selections.length && !this.formulaReferences.length) return;
    const next = selections.map((selection) => {
      const sheet = this.book.getSheetById(selection.sheetId);
      if (!sheet) throw new OpenSheetError('INVALID_RANGE', 'Unknown sheet');
      sheet.range(selection);
      return { ...selection };
    });
    if (
      next.length === this.formulaReferences.length &&
      next.every((item, i) => {
        const prior = this.formulaReferences[i]!;
        return (
          item.sheetId === prior.sheetId &&
          item.startRow === prior.startRow &&
          item.endRow === prior.endRow &&
          item.startColumn === prior.startColumn &&
          item.endColumn === prior.endColumn
        );
      })
    )
      return;
    this.formulaReferences = next;
    this.schedule();
  }
  copyText() {
    return copyText(this.activeRange());
  }
  copyToClipboard({ visibleTextOnly = false }: { visibleTextOnly?: boolean } = {}) {
    return writeClipboard(this.activeRange(), { visibleTextOnly, signal: this.abort.signal });
  }
  copyClipboard() {
    return copyClipboard(this.activeRange());
  }
  private validationReview(): ValidationReviewOptions {
    const revision = this.selectionRevision;
    const review = this.options.reviewValidationWarning;
    const current = () =>
      !this.disposed && !this.options.readOnly && this.selectionRevision === revision;
    return {
      signal: this.abort.signal,
      reviewValidationWarning:
        review &&
        (async (details, signal) => current() && (await review(details, signal)) && current()),
    };
  }
  fill(direction: 'fillDown' | 'fillRight' | 'fillUp' | 'fillLeft') {
    const range = this.activeRange();
    const options = this.validationReview();
    return writeWithValidationReview(
      this.book,
      () => range[direction]({ signal: options.signal }),
      options,
    );
  }
  clearContents() {
    const range = this.activeRange();
    return writeWithValidationReview(this.book, () => range.clear(), this.validationReview());
  }
  pasteText(text: string) {
    if (this.disposed || this.options.readOnly) return;
    const revision = this.selectionRevision;
    this.run(async () => {
      const selection = await pasteText(this.book, this.selected, text, {
        baseRevision: this.book.revision,
        ...this.validationReview(),
      });
      if (!this.disposed && this.selectionRevision === revision) this.setSelection(selection);
    });
  }
  pasteHTML(html: string, fallbackText = '') {
    if (this.disposed || this.options.readOnly) return;
    const baseRevision = this.book.revision;
    const canSelect = this.capturePasteSelection(baseRevision);
    this.run(async () => {
      const selection = await pasteHTML(this.book, this.selected, html, fallbackText, {
        baseRevision,
        ...this.validationReview(),
      });
      if (canSelect()) this.setSelection(selection);
    });
  }
  capturePasteSelection(baseRevision: number) {
    const updates = this.selectionUpdates;
    // The paste itself can expand the current selection around its new merges.
    return () =>
      !this.disposed &&
      updates === this.selectionUpdates &&
      this.book.revision === baseRevision + 1;
  }
  dispose() {
    if (this.disposed) return;
    this.disposed = true;
    this.cancelHeaderOperation();
    this.cancelDataJump();
    this.cellEditor.dispose();
    this.abort.abort();
    this.conditionalStyles.clear();
    this.input.dispose();
    this.stop();
    this.stopData();
    this.stopDispose();
    this.resize.disconnect();
    cancelAnimationFrame(this.raf);
    this.paintWait?.resolve();
    this.paintWait = undefined;
    this.element.remove();
  }
}
