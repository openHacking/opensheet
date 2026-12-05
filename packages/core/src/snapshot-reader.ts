import { parseRange } from './address.js';
import { FormulaCalculation } from './calculation.js';
import { createSnapshotConditionalReader, type ConditionalRule } from './conditional-format.js';
import { formatValue } from './format.js';
import { checkBounds } from './model.js';
import { ByteCache } from './storage.js';
import { decodeFileCells, type FileBlock, type WorkbookFile } from './file-codec.js';
import {
  decodeReadableJSONMetadata,
  namedRangeSheets,
  type ReadableWorkbookFile,
} from './named-range-file.js';
import { createNamedRangeBinder, type NamedFormulaBinder } from './named-range-model.js';
import {
  assert,
  key,
  type CellRecord,
  type CellValue,
  type Rect,
  type WorkbookSnapshot,
} from './types.js';
/** Explicit materialized snapshot reader for file adapters; never backs an editor. */
export type WorkbookMetadata = Omit<WorkbookSnapshot, 'sheets'> & {
  sheets: Array<Omit<WorkbookSnapshot['sheets'][number], 'cells'>>;
};
function copyCell(cell: CellRecord): CellRecord {
  return {
    ...cell,
    input: { ...cell.input },
    ...(cell.cached && { cached: { ...cell.cached } }),
    ...(cell.link && { link: { ...cell.link } }),
  };
}
export class RangeReader {
  private calculator: FormulaCalculation;
  protected snapshot: WorkbookSnapshot;
  constructor(
    metadata: WorkbookMetadata,
    sheetId?: string,
    cells: Record<string, CellRecord> = {},
    bindNames?: NamedFormulaBinder,
  ) {
    const snapshot: WorkbookSnapshot = {
      ...metadata,
      sheets: metadata.sheets.map((sh) => ({ ...sh, cells: sh.id === sheetId ? cells : {} })),
    };
    this.snapshot = snapshot;
    this.calculator = new FormulaCalculation(
      (id) => this.sheetData(id),
      (name) => snapshot.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id,
      snapshot.dateSystem,
      bindNames,
    );
  }
  sheetData(id: string) {
    const sh = this.snapshot.sheets.find((s) => s.id === id);
    if (!sh) throw new Error('Unknown sheet');
    return sh;
  }
  getStyle(id?: string) {
    return { ...this.snapshot.styles[id ?? ''] };
  }
  private cellData(id: string, r: number, c: number) {
    const sh = this.sheetData(id);
    return sh.cells[key(sh.rowOrder[r], sh.columnOrder[c])];
  }
  getCell(id: string, r: number, c: number) {
    const cell = this.cellData(id, r, c);
    return cell ? copyCell(cell) : undefined;
  }
  value(id: string, r: number, c: number) {
    const value = this.calculator.value(id, r, c);
    // Formula errors can be retained by the calculator. Do not expose that
    // mutable object to callers of the snapshot reader.
    return value && typeof value === 'object' ? { error: value.error } : value;
  }
  display(id: string, r: number, c: number) {
    return this.format(id, r, c, this.value(id, r, c));
  }
  protected createRuleStyleReader(sheetId: string, rules: readonly ConditionalRule[]) {
    return createSnapshotConditionalReader(rules, this.calculator.createRelativeEvaluator(sheetId));
  }
  /** Format a previously calculated value without evaluating the cell again. */
  format(id: string, r: number, c: number, value: CellValue) {
    const cell = this.cellData(id, r, c);
    return formatValue(
      value,
      cell?.numberFormat ?? this.snapshot.styles[cell?.styleId ?? '']?.numberFormat,
      this.snapshot.dateSystem,
    );
  }
  getSheetById(id: string) {
    if (!this.snapshot.sheets.some((s) => s.id === id)) return;
    const data = this.sheetData(id);
    const range = (input: string | Rect) => {
      const bounds = parseRange(input);
      checkBounds(data, bounds);
      const matrix = <T>(fn: (r: number, c: number) => T) => {
        const captured = parseRange({ ...bounds });
        checkBounds(data, captured);
        return Array.from({ length: captured.endRow - captured.startRow }, (_, i) =>
          Array.from({ length: captured.endColumn - captured.startColumn }, (_, j) =>
            fn(captured.startRow + i, captured.startColumn + j),
          ),
        );
      };
      return {
        bounds,
        getValues: () => matrix((r, c) => this.value(id, r, c)),
        getDisplayValues: () => matrix((r, c) => this.display(id, r, c)),
        batches: (options: { maxCells?: number; display?: boolean } = {}) => {
          assert(
            options && typeof options === 'object' && !Array.isArray(options),
            'INVALID_ARGUMENT',
            'Invalid batch options',
          );
          const maxCells = options.maxCells ?? 16384;
          const display = options.display ?? false;
          assert(
            Number.isInteger(maxCells) && maxCells >= 1 && maxCells <= 16384,
            'INVALID_ARGUMENT',
            'Batch size must be 1..16384 cells',
          );
          assert(typeof display === 'boolean', 'INVALID_ARGUMENT', 'Invalid display option');
          const captured = parseRange({ ...bounds });
          checkBounds(data, captured);
          const width = captured.endColumn - captured.startColumn;
          assert(width <= maxCells, 'INVALID_ARGUMENT', 'Batch size must fit the range width');
          const rows = Math.floor(maxCells / width);
          const reader = this;
          return (function* () {
            for (let startRow = captured.startRow; startRow < captured.endRow; startRow += rows) {
              const batch = {
                ...captured,
                startRow,
                endRow: Math.min(startRow + rows, captured.endRow),
              };
              const values = Array.from({ length: batch.endRow - batch.startRow }, (_, r) =>
                Array.from({ length: width }, (_, c) =>
                  display
                    ? reader.display(id, startRow + r, batch.startColumn + c)
                    : reader.value(id, startRow + r, batch.startColumn + c),
                ),
              );
              yield { bounds: batch, values };
            }
          })();
        },
      };
    };
    return {
      id,
      range,
      getUsedRange: () => {
        const rows = new Map(data.rowOrder.map((k, i) => [k, i])),
          cols = new Map(data.columnOrder.map((k, i) => [k, i]));
        let endRow = 1,
          endColumn = 1;
        for (const cell of Object.values(data.cells)) {
          endRow = Math.max(endRow, rows.get(cell.rowId)! + 1);
          endColumn = Math.max(endColumn, cols.get(cell.columnId)! + 1);
        }
        for (const m of data.merges) {
          endRow = Math.max(endRow, m.endRow);
          endColumn = Math.max(endColumn, m.endColumn);
        }
        return range({ startRow: 0, startColumn: 0, endRow, endColumn });
      },
    };
  }
  dispose() {
    this.calculator.clear();
  }
}

/** Reads native JSON files with a bounded decoded-page cache. */
export class FileReader<T extends ReadableWorkbookFile = WorkbookFile> extends RangeReader {
  private pages = new Map<string, FileBlock>();
  private cache = new ByteCache<Record<string, CellRecord>>(4 * 1024 * 1024);
  private conditionalFormats?: Record<string, ConditionalRule[]>;
  constructor(readonly file: T) {
    assert(file && Array.isArray(file.sheets), 'INVALID_ARGUMENT', 'Invalid workbook file');
    const {
      snapshot: metadata,
      namedRanges,
      conditionalFormats,
    } = decodeReadableJSONMetadata({
      ...file,
      sheets: file.sheets.map((sh) => ({ ...sh, blocks: [] })),
    });
    super(
      metadata,
      undefined,
      undefined,
      namedRanges && createNamedRangeBinder(namedRanges, namedRangeSheets(metadata)),
    );
    this.conditionalFormats = conditionalFormats;
    const styleIds = Object.keys(metadata.styles);
    for (let i = 0; i < file.sheets.length; i++) {
      const sh = this.snapshot.sheets[i],
        rows = new Set(sh.rowOrder),
        columns = new Set(sh.columnOrder);
      for (const page of file.sheets[i].blocks) {
        const address = `${sh.id}/${page.row}/${page.column}`;
        if (this.pages.has(address)) throw new Error('Duplicate page');
        decodeFileCells(page, styleIds, rows, columns);
        this.pages.set(address, page);
      }
      sh.cells = new Proxy(Object.create(null), {
        get: (_target, k) => {
          if (typeof k !== 'string' || !/^\d+:\d+$/.test(k)) return;
          const [row, column] = k.split(':').map(Number);
          return this.page(`${sh.id}/${Math.floor(row / 64)}/${Math.floor(column / 32)}`)?.[k];
        },
      });
    }
  }
  /** Resolve visual styles in bounded batches from this file's saved worksheet rules. */
  createConditionalStyleReader(sheetId: string) {
    this.sheetData(sheetId);
    const formats = this.conditionalFormats;
    if (!formats || !Object.hasOwn(formats, sheetId)) return undefined;
    return this.createRuleStyleReader(sheetId, formats[sheetId]);
  }
  private page(address: string) {
    const page = this.pages.get(address);
    if (!page) return;
    let cells = this.cache.get(address);
    if (!cells) {
      cells = decodeFileCells(page, Object.keys(this.snapshot.styles));
      this.cache.set(address, cells);
    }
    return cells;
  }
  private *rawCells(sheetId: string) {
    for (const address of this.pages.keys())
      if (address.startsWith(`${sheetId}/`)) yield* Object.values(this.page(address)!);
  }
  *cells(sheetId: string) {
    for (const cell of this.rawCells(sheetId)) yield copyCell(cell);
  }
  override getSheetById(id: string) {
    const sheet = super.getSheetById(id);
    if (!sheet) return;
    return {
      ...sheet,
      getUsedRange: () => {
        const sh = this.sheetData(id),
          rows = new Map(sh.rowOrder.map((id, i) => [id, i])),
          cols = new Map(sh.columnOrder.map((id, i) => [id, i]));
        let endRow = 1,
          endColumn = 1;
        for (const cell of this.rawCells(id)) {
          endRow = Math.max(endRow, rows.get(cell.rowId)! + 1);
          endColumn = Math.max(endColumn, cols.get(cell.columnId)! + 1);
        }
        for (const m of sh.merges) {
          endRow = Math.max(endRow, m.endRow);
          endColumn = Math.max(endColumn, m.endColumn);
        }
        return sheet.range({ startRow: 0, startColumn: 0, endRow, endColumn });
      },
    };
  }
  override dispose() {
    super.dispose();
    this.cache.clear();
  }
}
