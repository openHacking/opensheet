import type { WorksheetFilter } from './filter-schema.js';
import type { PrintSettings } from './print-settings-schema.js';
import type { SortColumn } from './sort-values.js';
import { parseRange } from './address.js';
import { checkBounds, checkDimensions } from './model.js';
import { Range } from './range.js';
import { assert, type Rect } from './types.js';
import type { Workbook } from './workbook.js';
import type { ValidationEntry } from './validation-model.js';
import type { ConditionalRule } from './conditional-format.js';

export class Sheet {
  constructor(
    public readonly workbook: Workbook,
    public readonly id: string,
  ) {}
  get name() {
    return this.workbook.sheetCommandName(this.id);
  }
  get rowCount() {
    return this.workbook.sheetCommandState(this.id).rows;
  }
  get columnCount() {
    return this.workbook.sheetCommandState(this.id).columns;
  }
  range(input: string | Rect) {
    const r = parseRange(input);
    const dimensions = this.workbook.sheetCommandState(this.id);
    checkDimensions(dimensions.rows, dimensions.columns, r);
    return new Range(this, r);
  }
  getUsedRange() {
    const used = this.workbook.usedRange(this.id);
    assert(used, 'INVALID_ARGUMENT', 'Sheet has no committed range');
    const range = parseRange(used);
    checkBounds(this.workbook.sheetData(this.id), range);
    return new Range(this, range);
  }
  insertRows(index: number, count = 1) {
    return this.axis('row', index, count, true);
  }
  deleteRows(index: number, count = 1) {
    return this.axis('row', index, count, false);
  }
  insertColumns(index: number, count = 1) {
    return this.axis('column', index, count, true);
  }
  deleteColumns(index: number, count = 1) {
    return this.axis('column', index, count, false);
  }
  private axis(axis: string, index: number, count: number, insert: boolean) {
    assert(
      Number.isInteger(count) && count > 0 && count <= 100000,
      'INVALID_ARGUMENT',
      'Invalid count',
    );
    const sheet = this.workbook.sheetCommandState(this.id);
    const next = axis === 'row' ? sheet.nextRowId : sheet.nextColumnId;
    return this.workbook.execute({
      type: insert ? 'core.axis.insert' : 'core.axis.delete',
      payload: {
        sheetId: this.id,
        axis,
        index,
        ...(insert
          ? {
              ids: Array.from({ length: count }, (_, i) => next + i),
            }
          : { count }),
      },
    });
  }
  setRowHeight(index: number, size: number) {
    return this.meta('row', index, { size });
  }
  setColumnWidth(index: number, size: number) {
    return this.meta('column', index, { size });
  }
  setRowHidden(index: number, hidden: boolean) {
    return this.meta('row', index, { hidden });
  }
  setColumnHidden(index: number, hidden: boolean) {
    return this.meta('column', index, { hidden });
  }
  setRowsHeight(index: number, count: number, size: number) {
    return this.resize('row', index, count, size);
  }
  setColumnsWidth(index: number, count: number, size: number) {
    return this.resize('column', index, count, size);
  }
  private resize(axis: 'row' | 'column', index: number, count: number, size: number) {
    return this.workbook.execute({
      type: 'core.axis.resize',
      payload: { sheetId: this.id, axis, index, count, size },
    });
  }
  setRowsHidden(index: number, count: number, hidden: boolean) {
    return this.visibility('row', index, count, hidden);
  }
  setColumnsHidden(index: number, count: number, hidden: boolean) {
    return this.visibility('column', index, count, hidden);
  }
  setAllRowsHidden(hidden: boolean) {
    return this.workbook.execute({
      type: 'core.axis.visibilityAll',
      payload: { sheetId: this.id, axis: 'row', hidden },
    });
  }
  setAllColumnsHidden(hidden: boolean) {
    return this.workbook.execute({
      type: 'core.axis.visibilityAll',
      payload: { sheetId: this.id, axis: 'column', hidden },
    });
  }
  private visibility(axis: 'row' | 'column', index: number, count: number, hidden: boolean) {
    return this.workbook.execute({
      type: 'core.axis.visibility',
      payload: { sheetId: this.id, axis, index, count, hidden },
    });
  }
  private meta(axis: string, index: number, props: object) {
    return this.workbook.execute({
      type: 'core.axis.meta',
      payload: { sheetId: this.id, axis, index, ...props },
    });
  }
  getVisibility(): 'visible' | 'hidden' | 'veryHidden' {
    const sheet = this.workbook.sheetData(this.id);
    if (sheet.veryHidden) return 'veryHidden';
    return sheet.hidden ? 'hidden' : 'visible';
  }
  setHidden(hidden: boolean | 'veryHidden') {
    return this.workbook.execute({
      type: 'core.sheet.visibility',
      payload: { sheetId: this.id, hidden },
    });
  }
  setFreeze(rows: number, columns = 0) {
    return this.workbook.execute({
      type: 'core.sheet.freeze',
      payload: { sheetId: this.id, rows, columns },
    });
  }
  getTabColor(): string | undefined {
    return this.workbook.sheetData(this.id).tabColor;
  }
  getGridLinesVisible(): boolean {
    return this.workbook.sheetData(this.id).showGridLines ?? true;
  }
  getFormulasVisible(): boolean {
    return this.workbook.sheetData(this.id).showFormulas ?? false;
  }
  setFormulasVisible(visible: boolean) {
    return this.workbook.execute({
      type: 'core.sheet.formulaView',
      payload: { sheetId: this.id, visible },
    });
  }
  getZerosVisible(): boolean {
    return this.workbook.sheetData(this.id).showZeros ?? true;
  }
  setZerosVisible(visible: boolean) {
    return this.workbook.execute({
      type: 'core.sheet.zeroView',
      payload: { sheetId: this.id, visible },
    });
  }
  getHeadersVisible(): boolean {
    return this.workbook.sheetData(this.id).showRowColHeaders ?? true;
  }
  setHeadersVisible(visible: boolean) {
    return this.workbook.execute({
      type: 'core.sheet.headers',
      payload: { sheetId: this.id, visible },
    });
  }
  getViewZoom(): number | undefined {
    return this.workbook.sheetData(this.id).zoomScale;
  }
  setViewZoom(percent: number | null) {
    return this.workbook.execute({
      type: 'core.sheet.viewZoom',
      payload: { sheetId: this.id, percent },
    });
  }
  setGridLinesVisible(visible: boolean) {
    return this.workbook.execute({
      type: 'core.sheet.gridLines',
      payload: { sheetId: this.id, visible },
    });
  }
  setTabColor(color: string | null) {
    return this.workbook.execute({
      type: 'core.sheet.tabColor',
      payload: { sheetId: this.id, color },
    });
  }
  getPrintSettings(): PrintSettings | undefined {
    const settings = this.workbook.sheetData(this.id).printSettings;
    return settings && structuredClone(settings);
  }
  setPrintSettings(settings: PrintSettings | null) {
    return this.workbook.execute({
      type: 'core.sheet.printSettings',
      payload: { sheetId: this.id, settings },
    });
  }
  setFilter(filter: WorksheetFilter) {
    return this.workbook.execute({
      type: 'core.sheet.filter',
      payload: { sheetId: this.id, filter },
    });
  }
  getValidationRules(): Promise<ValidationEntry[]> {
    return this.workbook.validationRules(this.id);
  }
  setValidationRules(rules: readonly ValidationEntry[], options?: { signal?: AbortSignal }) {
    return this.workbook.execute(
      { type: 'core.sheet.validation', payload: { sheetId: this.id, rules } },
      options,
    );
  }
  getConditionalFormats(): Promise<ConditionalRule[]> {
    return this.workbook.conditionalFormatRules(this.id);
  }
  setConditionalFormats(rules: readonly ConditionalRule[], options?: { signal?: AbortSignal }) {
    return this.workbook.execute(
      { type: 'core.sheet.conditionalFormats', payload: { sheetId: this.id, rules } },
      options,
    );
  }
  /** Read resolved styles in row-major order without editing stored cell styles. */
  getConditionalStyles(range: string | Rect, options?: { signal?: AbortSignal }) {
    return this.workbook.readConditionalStyles(this.id, parseRange(range), options);
  }
  sort(
    range: string | Rect,
    column: number | readonly SortColumn[],
    direction: 'asc' | 'desc' = 'asc',
  ) {
    return this.workbook.execute({
      type: 'core.sheet.sort',
      payload: {
        sheetId: this.id,
        range: parseRange(range),
        ...(typeof column === 'number'
          ? { column, direction }
          : { keys: column.map((key) => ({ ...key })) }),
      },
    });
  }
}
