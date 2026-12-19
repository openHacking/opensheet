import { OpenSheetError, type Selection, type Workbook } from '@opensheetjs/core';
import {
  pasteClipboard,
  writeWithValidationReview,
  type CanvasGrid,
  type GridTarget,
  type PasteOptions,
  type ValidationReviewOptions,
} from '@opensheetjs/renderer';
import { ActionMenu, type MenuItem } from './action-menu.js';
import { showAnnotationDialog } from './annotation-dialog.js';
import { showAppearanceDialog } from './appearance-dialog.js';
import { showAxisSizeDialog } from './axis-size-dialog.js';
import { readClipboard } from './clipboard-access.js';
import { showCopyRangeDialog } from './copy-range-dialog.js';
import { showFilterDialog } from './filter-dialog.js';
import { showFitAxisSizesDialog } from './fit-axis-sizes-dialog.js';
import { showFormulaReferenceDialog } from './formula-reference-dialog.js';
import { showNamedRangeDialog } from './named-range-dialog.js';
import { showNumberFormatDialog } from './number-format-dialog.js';
import { showPasteDialog } from './paste-dialog.js';
import { showSeriesDialog } from './series-dialog.js';
import { showSortDialog } from './sort-dialog.js';
import { showValidationDialog } from './validation-dialog.js';
import { WorkbookDialog } from './workbook-dialog.js';
import { ValidationWarningDialog } from './validation-warning-dialog.js';

export type ToolbarMenu = 'sort' | 'filter' | 'freeze';
type PasteMode = NonNullable<PasteOptions['mode']>;
type Axis = 'row' | 'column';

interface ActionHost {
  book(): Workbook | undefined;
  grid(): CanvasGrid | undefined;
  select(selection: Selection): void;
  canEdit(): boolean;
  preserveFocus(): boolean;
  run(action: () => unknown): void;
  notice(message: string): void;
}

export class WorkbookActions {
  private menu: ActionMenu;
  private dialog: WorkbookDialog;
  private validationDialog: ValidationWarningDialog;
  private formulaInspection?: ReturnType<typeof showFormulaReferenceDialog>;
  constructor(
    container: HTMLElement,
    private host: ActionHost,
  ) {
    this.menu = new ActionMenu(host.run);
    this.dialog = new WorkbookDialog(container);
    this.validationDialog = new ValidationWarningDialog(container);
  }

  validationReviewer(
    book: Workbook,
    current = () => this.host.book() === book,
  ): NonNullable<ValidationReviewOptions['reviewValidationWarning']> {
    return (details, signal) =>
      this.validationDialog.review(book, details, () => current() && this.host.canEdit(), signal);
  }

  private context() {
    const book = this.host.book();
    const grid = this.host.grid();
    if (!book || !grid) return;
    const selection = { ...grid.selection };
    const revision = book.revision;
    const version = grid.selectionVersion;
    const sheet = book.getSheetById(selection.sheetId)!;
    const attached = () => this.host.book() === book && this.host.grid() === grid;
    const current = () => attached() && grid.selectionVersion === version;
    const canWrite = (queue = false) =>
      this.host.canEdit() && !book.isReadOnly && (queue || !book.persistenceState.pending);
    const check = (write: boolean, queue = false) => {
      if (!current() || book.revision !== revision)
        throw new OpenSheetError(
          'REVISION_CONFLICT',
          'Selection or workbook changed. Select the range again.',
        );
      if (write && !canWrite(queue))
        throw new OpenSheetError(
          'BUSY',
          'Editing is unavailable. Check read only and saving status.',
        );
    };
    const item = (
      label: string,
      action: () => unknown,
      write = true,
      unavailable = false,
      queue = false,
    ): MenuItem => ({
      label,
      disabled: unavailable || (write && !canWrite(queue)),
      action: () => {
        check(write, queue);
        return action();
      },
    });
    const feedback = {
      modal: (title: string, form: HTMLElement) => this.dialog.show(title, form),
      notice: this.host.notice,
      isCurrent: attached,
      isTargetCurrent: current,
      reviewValidationWarning: this.validationReviewer(book, current),
    };
    const reviewWrite = (write: () => Promise<unknown>) =>
      writeWithValidationReview(book, write, {
        reviewValidationWarning: feedback.reviewValidationWarning,
      });
    return {
      book,
      grid,
      selection,
      revision,
      sheet,
      current,
      canWrite,
      check,
      item,
      feedback,
      reviewWrite,
    };
  }

  private sort(
    ctx: NonNullable<ReturnType<WorkbookActions['context']>>,
    column: number,
    direction: 'asc' | 'desc',
    confirmRange: boolean,
    custom: boolean,
  ) {
    const { book, selection, sheet, feedback } = ctx;
    const range = confirmRange ? sheet.getUsedRange().bounds : selection;
    if (column < range.startColumn || column >= range.endColumn) {
      this.host.notice('Select a data range that includes this sort column.');
      return;
    }
    if (custom || confirmRange)
      return showSortDialog(book, { ...range, sheetId: sheet.id }, feedback, {
        column,
        direction,
        suggestRange: confirmRange,
      });
    return ctx.reviewWrite(() => sheet.sort(range, column, direction));
  }

  private annotation(
    ctx: NonNullable<ReturnType<WorkbookActions['context']>>,
    target?: Extract<GridTarget, { kind: 'cell' }>,
  ) {
    const { book, selection, feedback } = ctx;
    const { row, column } = target ?? { row: selection.startRow, column: selection.startColumn };
    return showAnnotationDialog(
      book,
      {
        sheetId: selection.sheetId,
        startRow: row,
        endRow: row + 1,
        startColumn: column,
        endColumn: column + 1,
      },
      feedback,
    );
  }

  annotate() {
    const ctx = this.context();
    if (!ctx || this.host.preserveFocus()) return;
    this.host.run(ctx.item('Note & link', () => this.annotation(ctx), false).action!);
  }

  private appearance(ctx: NonNullable<ReturnType<WorkbookActions['context']>>) {
    return showAppearanceDialog(ctx.book, ctx.selection, ctx.feedback, () => ctx.check(true));
  }

  editAppearance() {
    const ctx = this.context();
    if (!ctx || this.host.preserveFocus()) return;
    this.host.run(ctx.item('Cell appearance', () => this.appearance(ctx)).action!);
  }

  editNumberFormat() {
    const ctx = this.context();
    if (!ctx || this.host.preserveFocus()) return;
    this.host.run(
      ctx.item('Custom number format', () =>
        showNumberFormatDialog(ctx.book, ctx.selection, ctx.feedback, () => ctx.check(true)),
      ).action!,
    );
  }

  namedRanges() {
    const ctx = this.context();
    if (!ctx || this.host.preserveFocus()) return;
    return showNamedRangeDialog(
      ctx.book,
      ctx.selection,
      ctx.feedback,
      ctx.canWrite,
      (selection) => {
        this.host.select(selection);
        ctx.grid.focus();
      },
    );
  }

  toolbar(kind: ToolbarMenu, trigger: HTMLElement) {
    const ctx = this.context();
    if (!ctx || this.host.preserveFocus()) return;
    const { selection, book, sheet, item, feedback } = ctx;
    const data = book.sheetData(sheet.id);
    let items: MenuItem[];
    if (kind === 'sort') {
      const axis = selection.endRow - selection.startRow < 2 || ctx.grid.selectionAxis === 'column';
      items = [
        item('Sort ascending', () => this.sort(ctx, selection.startColumn, 'asc', axis, false)),
        item('Sort descending', () => this.sort(ctx, selection.startColumn, 'desc', axis, false)),
        item('Custom sort…', () => this.sort(ctx, selection.startColumn, 'asc', axis, true)),
      ];
    } else if (kind === 'filter') {
      items = [
        item(data.filter ? 'Edit filter…' : 'Create filter…', () =>
          showFilterDialog(book, sheet.id, selection.startColumn, feedback),
        ),
        item('Clear filter', () => sheet.setFilter(null), true, !data.filter),
      ];
    } else {
      const { rows, columns } = data.freeze;
      const setFreeze = (nextRows: number, nextColumns: number) => {
        if (rows !== nextRows || columns !== nextColumns)
          return sheet.setFreeze(nextRows, nextColumns);
      };
      items = [
        item('Freeze first row', () => setFreeze(1, columns)),
        item('Freeze first column', () => setFreeze(rows, 1)),
        item('Freeze before selection', () => setFreeze(selection.startRow, selection.startColumn)),
        item('Unfreeze rows and columns', () => setFreeze(0, 0), true, !rows && !columns),
      ];
    }
    const rect = trigger.getBoundingClientRect();
    this.menu.open(
      kind === 'sort' ? 'Sort' : kind === 'filter' ? 'Filter' : 'Freeze',
      items,
      { x: rect.left, y: rect.bottom },
      () => ctx.grid.focus(),
      trigger,
    );
  }

  gridMenu(target: GridTarget, point: { x: number; y: number }, trigger?: HTMLElement) {
    const ctx = this.context();
    if (!ctx || this.host.preserveFocus()) return;
    const { book, grid, selection, item, sheet, feedback } = ctx;
    let items: MenuItem[];
    if (target.kind === 'cell') {
      const paste = (label: string, mode: PasteMode, keyboard = false) =>
        item(label, () => this.paste(ctx, mode, keyboard));
      items = [
        item('Copy', () => grid.copyToClipboard(), false),
        item('Copy visible text', () => grid.copyToClipboard({ visibleTextOnly: true }), false),
        paste('Paste', 'all'),
        {
          label: 'Paste special',
          disabled: !ctx.canWrite(),
          items: [
            paste('Paste all', 'all'),
            paste('Values only', 'values'),
            paste('Formula inputs only', 'formulas'),
            paste('Formats only', 'formats'),
            paste('Paste from keyboard…', 'all', true),
          ],
        },
        item(
          'Copy to sheet…',
          () => showCopyRangeDialog(book, selection, feedback),
          true,
          !book
            .getSheets()
            .some((candidate) => candidate.id !== sheet.id && !book.sheetData(candidate.id).hidden),
        ),
        item('Clear contents', () => grid.clearContents()),
        item('Clear formats', () => sheet.range(selection).clearFormats()),
        item('Remove borders', () =>
          sheet.range(selection).clearFormats({ properties: ['border', 'borderColor'] }),
        ),
        item('Cell appearance…', () => this.appearance(ctx)),
        item('Fill series…', () => showSeriesDialog(book, selection, feedback)),
        item(
          'Fill down using adjacent data',
          () => grid.fillDownFromNeighbor(),
          true,
          selection.endRow >= sheet.rowCount ||
            (selection.startColumn === 0 && selection.endColumn === sheet.columnCount),
        ),
        item('Data validation…', () => showValidationDialog(book, selection, feedback)),
        item('Note & link…', () => this.annotation(ctx, target), false),
      ];
      const { sheetId } = selection;
      const { row: startRow, column: startColumn } = target;
      if (
        book.peekCell(sheetId, startRow, startColumn)?.input.type === 'formula' ||
        !book.isLoaded(sheetId, startRow, startColumn)
      ) {
        items.push(
          item(
            'Inspect formula references…',
            () => {
              this.formulaInspection?.close();
              this.formulaInspection = showFormulaReferenceDialog(
                book,
                { sheetId, startRow, startColumn },
                {
                  modal: feedback.modal,
                  current: () => ctx.current() && book.revision === ctx.revision,
                  navigate: (target) => {
                    this.host.select(target);
                    grid.focus();
                  },
                },
              );
            },
            false,
          ),
        );
      }
    } else {
      items = this.axisItems(ctx, target.kind, target.index);
    }
    const label =
      target.kind === 'cell'
        ? 'Cell actions'
        : target.kind === 'row'
          ? 'Row actions'
          : 'Column actions';
    this.menu.open(label, items, point, () => grid.focus(), trigger);
  }

  private axisItems(
    ctx: NonNullable<ReturnType<WorkbookActions['context']>>,
    kind: Axis,
    index: number,
  ): MenuItem[] {
    const { selection, sheet, item, book, feedback, reviewWrite } = ctx;
    const row = kind === 'row';
    const start = row ? selection.startRow : selection.startColumn;
    const end = row ? selection.endRow : selection.endColumn;
    const count = end - start;
    const label = `${count} ${kind}${count === 1 ? '' : 's'}`;
    const insert = (index: number) =>
      reviewWrite(() => (row ? sheet.insertRows(index, count) : sheet.insertColumns(index, count)));
    const resize = row ? 'Set selected row height…' : 'Set selected column width…';
    const visibility = (hidden: boolean) =>
      row
        ? sheet.setRowsHidden(start, count, hidden)
        : sheet.setColumnsHidden(start, count, hidden);
    const actions = [
      item(`Insert ${label} ${row ? 'above' : 'left'}`, () => insert(start)),
      item(`Insert ${label} ${row ? 'below' : 'right'}`, () => insert(end)),
      item(
        `Delete ${label}`,
        () =>
          reviewWrite(() =>
            row ? sheet.deleteRows(start, count) : sheet.deleteColumns(start, count),
          ),
        true,
        count === (row ? sheet.rowCount : sheet.columnCount),
      ),
      item(resize, () => showAxisSizeDialog(book, selection, kind, feedback)),
      item(row ? 'Fit row heights…' : 'Fit column widths…', () =>
        showFitAxisSizesDialog(book, selection, kind, feedback),
      ),
      item(`Hide ${label}`, () => visibility(true)),
      item(`Show selected ${kind}s`, () => visibility(false)),
      item(
        `Show all ${kind}s`,
        () => (row ? sheet.setAllRowsHidden(false) : sheet.setAllColumnsHidden(false)),
        true,
        false,
        true,
      ),
    ];
    if (!row)
      actions.push(
        item('Sort ascending by this column', () => this.sort(ctx, index, 'asc', true, false)),
        item('Sort descending by this column', () => this.sort(ctx, index, 'desc', true, false)),
        item('Filter this column…', () => showFilterDialog(book, sheet.id, index, feedback)),
      );
    return actions;
  }

  selectionMenu(kind: 'cell' | Axis, trigger: HTMLElement) {
    const grid = this.host.grid();
    if (!grid || this.host.preserveFocus()) return;
    const { startRow, startColumn } = grid.selection;
    const target: GridTarget =
      kind === 'cell'
        ? { kind, row: startRow, column: startColumn }
        : { kind, index: kind === 'row' ? startRow : startColumn };
    this.gridMenu(target, grid.contextPoint(target), trigger);
  }

  sheetSwitcher(trigger: HTMLElement, activate: (id: string) => void, restoreFocus: () => void) {
    const book = this.host.book();
    const grid = this.host.grid();
    if (!book || !grid || this.host.preserveFocus()) return;
    const sheets = book.getSheets().filter(({ id }) => !book.sheetData(id).hidden);
    if (sheets.length < 2) return;
    const { left, top } = trigger.getBoundingClientRect();
    this.menu.open(
      'Switch sheet',
      sheets.map(({ id, name }) => ({
        label: name,
        checked: id === grid.activeSheetId,
        action: () => {
          if (this.host.book() === book && this.host.grid() === grid && !this.host.preserveFocus())
            activate(id);
        },
      })),
      { x: left, y: top },
      restoreFocus,
      trigger,
    );
  }

  sheetMenu(id: string, trigger: HTMLElement, restoreFocus: () => void) {
    const ctx = this.context();
    const sheet = ctx?.book.getSheetById(id);
    if (!ctx || !sheet || this.host.preserveFocus()) return;
    const sheets = ctx.book.getSheets();
    const hidden = sheets.filter((sheet) => sheet.getVisibility() === 'hidden');
    const visible = sheets.flatMap((sheet, index) =>
      ctx.book.sheetData(sheet.id).hidden ? [] : [{ id: sheet.id, index }],
    );
    const position = visible.findIndex((sheet) => sheet.id === id);
    const gridLines = sheet.getGridLinesVisible();
    const formulas = sheet.getFormulasVisible();
    const zeros = sheet.getZerosVisible();
    const headers = sheet.getHeadersVisible();
    const move = (label: string, target: (typeof visible)[number] | undefined) =>
      ctx.item(label, () => ctx.book.moveSheet(id, target!.index), true, target === undefined);
    const rect = trigger.getBoundingClientRect();
    this.menu.open(
      'Sheet tab actions',
      [
        ctx.item('Rename sheet…', async () => {
          const name = prompt('Sheet name', sheet.name);
          if (!name) return;
          ctx.check(true);
          await ctx.reviewWrite(() => ctx.book.renameSheet(id, name));
        }),
        move('Move sheet left', visible[position - 1]),
        move('Move sheet right', visible[position + 1]),
        ctx.item(gridLines ? 'Hide gridlines' : 'Show gridlines', () =>
          ctx.book.execute({
            protocolVersion: 1,
            commandId: crypto.randomUUID(),
            workbookId: ctx.book.id,
            baseRevision: ctx.revision,
            type: 'core.sheet.gridLines',
            payload: { sheetId: id, visible: !gridLines },
          }),
        ),
        ctx.item(formulas ? 'Show formula results' : 'Show formulas', () =>
          ctx.book.execute({
            protocolVersion: 1,
            commandId: crypto.randomUUID(),
            workbookId: ctx.book.id,
            baseRevision: ctx.revision,
            type: 'core.sheet.formulaView',
            payload: { sheetId: id, visible: !formulas },
          }),
        ),
        ctx.item(zeros ? 'Hide zero values' : 'Show zero values', () =>
          ctx.book.execute({
            protocolVersion: 1,
            commandId: crypto.randomUUID(),
            workbookId: ctx.book.id,
            baseRevision: ctx.revision,
            type: 'core.sheet.zeroView',
            payload: { sheetId: id, visible: !zeros },
          }),
        ),
        ctx.item(headers ? 'Hide row and column headings' : 'Show row and column headings', () =>
          ctx.book.execute({
            protocolVersion: 1,
            commandId: crypto.randomUUID(),
            workbookId: ctx.book.id,
            baseRevision: ctx.revision,
            type: 'core.sheet.headers',
            payload: { sheetId: id, visible: !headers },
          }),
        ),
        ctx.item('Worksheet zoom…', () => {
          const form = document.createElement('form');
          form.className = 'sort-form os-appearance-form';
          const label = document.createElement('label');
          label.textContent = 'Zoom (%)';
          const field = document.createElement('input');
          field.type = 'number';
          field.min = '50';
          field.max = '200';
          field.step = '1';
          field.required = true;
          const current =
            ctx.grid.selection.sheetId === id ? ctx.grid.getZoom() : ctx.grid.getSessionZoom();
          field.value = String(sheet.getViewZoom() ?? Math.round(current * 100));
          label.append(field);
          const status = document.createElement('p');
          status.setAttribute('role', 'alert');
          const save = document.createElement('button');
          save.type = 'submit';
          save.textContent = 'Save';
          const clear = document.createElement('button');
          clear.type = 'submit';
          clear.formNoValidate = true;
          clear.textContent = 'Clear saved zoom';
          form.append(label, status, save, clear);
          form.onsubmit = async (event) => {
            event.preventDefault();
            try {
              ctx.check(true);
              save.disabled = clear.disabled = field.disabled = true;
              await ctx.book.execute({
                protocolVersion: 1,
                commandId: crypto.randomUUID(),
                workbookId: ctx.book.id,
                baseRevision: ctx.revision,
                type: 'core.sheet.viewZoom',
                payload: {
                  sheetId: id,
                  percent: event.submitter === clear ? null : field.valueAsNumber,
                },
              });
              form.closest('dialog')?.close();
            } catch (error) {
              status.textContent = error instanceof Error ? error.message : String(error);
              save.disabled = clear.disabled = field.disabled = false;
            }
          };
          ctx.feedback.modal(`Worksheet zoom — ${sheet.name}`, form);
          field.focus();
        }),
        ctx.item('Tab color…', () => {
          const form = document.createElement('form');
          form.className = 'sort-form os-appearance-form';
          const label = document.createElement('label');
          label.textContent = 'Tab color';
          const field = document.createElement('input');
          field.value = sheet.getTabColor() ?? '';
          field.pattern = '#[0-9a-fA-F]{6}';
          field.placeholder = '#RRGGBB';
          field.spellcheck = false;
          label.append(field);
          const status = document.createElement('p');
          status.setAttribute('role', 'alert');
          const save = document.createElement('button');
          save.type = 'submit';
          save.textContent = 'Save';
          const clear = document.createElement('button');
          clear.type = 'button';
          clear.textContent = 'Remove color';
          clear.onclick = () => {
            field.value = '';
            form.requestSubmit();
          };
          form.append(label, status, save, clear);
          form.onsubmit = async (event) => {
            event.preventDefault();
            try {
              ctx.check(true);
              save.disabled = clear.disabled = field.disabled = true;
              await ctx.book.execute({
                protocolVersion: 1,
                commandId: crypto.randomUUID(),
                workbookId: ctx.book.id,
                baseRevision: ctx.revision,
                type: 'core.sheet.tabColor',
                payload: { sheetId: id, color: field.value || null },
              });
              form.closest('dialog')?.close();
            } catch (error) {
              status.textContent = error instanceof Error ? error.message : String(error);
              save.disabled = clear.disabled = field.disabled = false;
            }
          };
          ctx.feedback.modal(`Tab color — ${sheet.name}`, form);
          field.focus();
        }),
        ctx.item('Hide sheet', () => sheet.setHidden(true), true, visible.length <= 1),
        {
          label: 'Show hidden sheet',
          disabled: !hidden.length || !ctx.canWrite(),
          items: hidden.map((item) => ctx.item(`Show ${item.name}`, () => item.setHidden(false))),
        },
        ctx.item(
          'Delete sheet…',
          async () => {
            if (!confirm(`Delete sheet “${sheet.name}”? You can undo this.`)) return;
            ctx.check(true);
            await ctx.reviewWrite(() => ctx.book.removeSheet(id));
          },
          true,
          visible.length <= 1,
        ),
      ],
      { x: rect.left, y: rect.top },
      restoreFocus,
      trigger,
    );
  }

  replaceMenuTrigger(previous: HTMLElement, next?: HTMLElement) {
    this.menu.replaceTrigger(previous, next);
  }

  private async paste(
    ctx: NonNullable<ReturnType<WorkbookActions['context']>>,
    mode: PasteMode,
    keyboard: boolean,
  ) {
    const { book, grid, revision, selection, feedback } = ctx;
    const canSelect = grid.capturePasteSelection(revision);
    const select = (result: Selection) => {
      if (canSelect() && this.host.grid() === grid) this.host.select(result);
    };
    const data = keyboard ? undefined : await readClipboard();
    ctx.check(true);
    if (!data) {
      showPasteDialog(book, selection, feedback, select, mode);
      return;
    }
    const result = await pasteClipboard(book, selection, data, {
      mode,
      baseRevision: revision,
      reviewValidationWarning: feedback.reviewValidationWarning,
    });
    select(result);
    this.host.notice('Clipboard pasted');
  }

  dismissMenu() {
    this.menu.close(false);
    this.validationDialog.close();
    this.formulaInspection?.close();
    this.formulaInspection = undefined;
  }

  refreshFormulaInspection() {
    if (this.formulaInspection && !this.formulaInspection.refresh())
      this.formulaInspection = undefined;
  }

  dispose() {
    this.menu.dispose();
    this.formulaInspection?.close();
    this.formulaInspection = undefined;
    this.dialog.element.remove();
    this.validationDialog.close();
  }
}
