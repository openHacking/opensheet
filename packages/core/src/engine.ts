import { matchesFilter } from './filter.js';
import { setSheetPrintSettings } from './print-settings.js';
import type { PrintSettings } from './print-settings-schema.js';
import { yieldToTask } from './task-yield.js';
import { validateSearchArguments, validateSearchRange } from './search-validation.js';
import { searchVisibility } from './search-visibility.js';
import {
  sameScanRange,
  scanPageBands,
  SMALL_SCAN_DIRECTORY_LIMIT,
  smallScanDirectory,
  validateScanRange,
} from './scan-range.js';
import { SCAN_TEXT_LIMIT, scanCellTextUnits } from './scan-output.js';
import { validateNavigationArguments } from './navigation-validation.js';
import {
  fillBounds,
  fillDirection,
  fillSourceIndex,
  type FillDirection,
} from './fill-direction.js';
import { numericSeries } from './numeric-series.js';
import { calendarSeries } from './calendar-series.js';
import {
  createTileOffsetter,
  pasteTileMerges,
  tileCell,
  validatePasteTile,
  type PasteTile,
} from './paste-tile.js';
import { compareSortKeys, sortColumns, sortKey } from './sort-values.js';
import { AxisIndex } from './axis-index.js';
import { overlay } from './copy-on-write.js';
import { address as cellAddress, contains, intersects, validateRect } from './address.js';
import { isFormulaName, parseFormula, parseNamedFormula, type AST } from '@opensheetjs/formula';
import { decodeBlock, encodeBlock, ColumnPage, type EncodedBlock } from './block-codec.js';
import {
  decodeFileMetadata,
  encodeWorkbookFile,
  decodeFileCells,
  validateCompressedFileMetadata,
  type WorkbookFile,
} from './file-codec.js';
import { crc32, gzipPage, unpackPage, readBinary } from './binary-file.js';
import { decodeVerifiedBinaryPage } from './binary-verify.js';
import { parseWorkbookJSON, type JSONSource } from './json-stream.js';
import { decodeNativeRuleMetadata, decodeValidationMetadata } from './validation-file-migration.js';
import {
  decodeNamedRangeMetadata,
  namedRangeSheets,
  requireUnchangedFormulaOnNamedUpgrade,
  validateNamedRangeFileGeometry,
  withNativeMetadata,
  type NativeWorkbookFile,
} from './named-range-file.js';
import {
  createNamedRangeBinder,
  removeNamedRangeSheet,
  transformNamedRanges,
  validateStagedNamedRanges,
  type NamedRange,
} from './named-range-model.js';
import { namedRangeReferenceEdit, rewriteNameQualifier } from './named-range-edit.js';
import { openMigrationBackup } from './migration-backup.js';
import { verifyValidationUpgrade } from './rule-free-validation-backup.js';
import {
  checkStagedValidation,
  type ValidationWarningCandidate,
  type ValidationWarningHooks,
} from './validation-batch.js';
import { validationCandidates, type ValidationCoverage } from './validation-candidates.js';
import {
  rewriteValidationSheetReferences,
  transformValidationEntries,
  validateValidationEntries,
  type ValidationEntry,
} from './validation-model.js';
import {
  conditionalViewportWithFormulas,
  rewriteConditionalSheetReferences,
  transformConditionalRules,
  validateConditionalRules,
  planConditionalCoverage,
  type ConditionalCoverage,
  type ConditionalRule,
} from './conditional-format.js';
import { abortable, verificationYield } from './verification-yield.js';
import { AsyncCalculation } from './async-calculation.js';
import { selectiveCopyCell } from './selective-copy.js';
import { createTextReplacement, replacementSheets, type TextReplacement } from './replace-text.js';
import { reduceCommand, validateCommand } from './commands.js';
import { commandEnvelopeSignature } from './commands/envelope-signature.js';
import {
  moveSheetInOrder,
  setSheetFormulaView,
  setSheetZeroView,
  setSheetGridLines,
  setSheetHeaders,
  setSheetViewZoom,
  setSheetTabColor,
  setSheetVisibility,
} from './commands/sheets.js';
import {
  applyPastedCell,
  stylePropertyClearer,
  createCellFormulaTransformer,
  structuralRangeReferences,
  offsetCellFormula,
  sameInput,
  structuralReferences,
  styleId,
  type PasteCell,
} from './commands/helpers.js';
import { formatValue } from './format.js';
import { checkBounds, createSnapshot, validateSnapshot } from './model.js';
import {
  BLOCK_ROWS,
  BLOCK_COLUMNS,
  ByteCache,
  Database,
  encodedBytes,
  prefixRange,
  recordBytes,
  requestWorkbookWriter,
  type SavedHeadCheck,
} from './storage.js';
import {
  assert,
  LIMITS,
  OpenSheetError,
  key,
  uid,
  scalarValue,
  type CellRecord,
  type CellStyle,
  type CellValue,
  type Command,
  type CommandEnvelope,
  type Commit,
  type Rect,
  type Selection,
  type SheetSnapshot,
  type ValidationWarningDetails,
  type WorkbookSnapshot,
} from './types.js';
function groupAxis(order: number[], start: number, end: number, size: number) {
  const result = new Map<number, { index: number; id: number }[]>();
  for (let index = start; index < end; index++) {
    const id = order[index],
      group = Math.floor(id / size);
    let entries = result.get(group);
    if (!entries) result.set(group, (entries = []));
    entries.push({ index, id });
  }
  return result;
}
function insideAxisBlock(order: number[], start: number, end: number, size: number) {
  const first = Math.floor(order[start] / size) * size;
  const limit = first + size;
  for (let index = start + 1; index < end; index++)
    if (order[index] < first || order[index] >= limit) return false;
  return true;
}
function changesStyles(command: Command): boolean {
  return (
    command.type === 'core.cells.style' ||
    ((command.type === 'core.cells.paste' || command.type === 'core.cells.pasteTile') &&
      (command.payload as { cells: ({ style?: unknown } | null)[] }).cells.some(
        (cell) => cell?.style !== undefined,
      ))
  );
}
export type Block = { cells: Record<string, CellRecord>; dependencies: Record<string, unknown> };
type StagedReadPage = { address?: string; page?: ColumnPage; pinned?: true };
type RangeCellVisitor = (
  row: number,
  column: number,
  rowId: number,
  columnId: number,
  cell: CellRecord | undefined,
  value: CellValue | undefined,
  text: string | undefined,
) => void;
const CONDITIONAL_READ_PAGE_BUDGET = 1024 * 1024;
const RANGE_READ_PAGE_BUDGET = 512 * 1024;
const SCAN_YIELD_TEXT_UNITS = 1024 * 1024;
const DIRECTORY_YIELD_ENTRIES = 256;
export type Pointer = {
  id: string;
  bytes: number;
  count: number;
  endRow: number;
  endColumn: number;
  formulas?: string[];
  styles?: string[];
  rowMask?: string;
  columnMask?: number;
};
type Head = {
  engineFormatVersion?: number;
  directory?: Record<string, string>;
  meta: string;
  blocks: Record<string, Pointer>;
  revision: number;
  past: string[];
  future: string[];
  historyBytes: number;
  budget: number;
};
type Metadata = {
  importRevision?: number;
  snapshot: WorkbookSnapshot;
  filtered: Record<string, number[]>;
  validation?: Record<string, ValidationEntry[]>;
  conditionalFormats?: Record<string, ConditionalRule[]>;
  namedRanges?: NamedRange[];
};
type ImportMetadata = { file: WorkbookFile; validation?: Metadata['validation'] };
type BinaryImportSource = Blob | Uint8Array | ReadableStream<Uint8Array>;
type ImportSource =
  | { json: NativeWorkbookFile | JSONSource }
  | { binary: BinaryImportSource; upgradeToNamedRanges?: boolean };
type StoredWorkbook =
  | WorkbookFile
  | (Omit<WorkbookFile, 'schemaVersion'> & { schemaVersion: 4 | 5 | 6 });
type StoredMetadata = Omit<Metadata, 'snapshot'> & { snapshot: StoredWorkbook; styleIds: string[] };
type HistoryAudit = {
  signal: AbortSignal;
  pages: (
    blocks: Head['blocks'],
    metadata: Metadata,
    addresses: Iterable<string>,
    compare?: (address: string, page: ColumnPage) => Promise<void>,
  ) => Promise<void>;
};
const legacyMetadataShape = (snapshot: StoredWorkbook): WorkbookFile =>
  snapshot.schemaVersion === 3 ? snapshot : { ...snapshot, schemaVersion: 3 };
const encodeMetadata = (metadata: Metadata): StoredMetadata => ({
  ...metadata,
  snapshot: {
    ...encodeWorkbookFile(metadata.snapshot),
    schemaVersion: metadata.namedRanges
      ? 6
      : metadata.conditionalFormats
        ? 5
        : metadata.validation
          ? 4
          : 3,
  },
  styleIds: Object.keys(metadata.snapshot.styles),
});
const nameBinder = (metadata: Metadata) =>
  metadata.namedRanges &&
  createNamedRangeBinder(metadata.namedRanges, namedRangeSheets(metadata.snapshot));
type History = {
  before: string;
  after: string;
  changes: Array<[string, Pointer | null, Pointer | null]>;
  bytes: number;
  ranges: Selection[];
};
export type EngineView = {
  metadataId: string;
  revision: number;
  importRevision?: number;
  snapshot: WorkbookSnapshot;
  filtered: Record<string, number[]>;
  used: Record<string, Rect>;
  validationListSheets?: string[];
  conditionalFormatSheets?: string[];
  hasValidationRules?: boolean;
  usesNamedFormulas?: boolean;
  canUndo: boolean;
  canRedo: boolean;
  bytes: number;
  cacheBytes: number;
  budget: number;
};
export type Progress = {
  phase: string;
  completed: number;
  total?: number;
  elapsedMs?: number;
  sortKeyCalculation?: { count: number; elapsedMs: number };
};
type PageReadTiming = {
  cacheHits: number;
  cacheMisses: number;
  absentPages: number;
  storageMs: number;
  decodeMs: number;
  inflateMs: number;
  pageDecodeMs: number;
};
export type ReadTiming = PageReadTiming & {
  formula?: {
    cells: number;
    elapsedMs: number;
    pages: PageReadTiming;
  };
};
export type CompactionTiming = {
  queueMs: number;
  executionMs: number;
  readMs: number;
  compressMs: number;
  writeMs: number;
  recordsRead: number;
  recordsRewritten: number;
  failed: boolean;
};
export function pageReadTiming(): PageReadTiming {
  return {
    cacheHits: 0,
    cacheMisses: 0,
    absentPages: 0,
    storageMs: 0,
    decodeMs: 0,
    inflateMs: 0,
    pageDecodeMs: 0,
  };
}
export const blockAddress = (sheet: string, row: number, column: number) =>
  `${sheet}/${Math.floor(row / BLOCK_ROWS)}/${Math.floor(column / BLOCK_COLUMNS)}`;
const UNPUBLISHED_WORKBOOK = 'unpublished-workbook-v1';
type WarningMasks = Map<string, Uint8Array>;
type ValidationReview = { instant: number; masks?: WarningMasks };
type PendingValidationWarning = {
  token: string;
  head: Head;
  inputs: (Command | CommandEnvelope)[];
  label: string;
  signature: string;
  masks: WarningMasks;
};

function sameWarningMasks(previous: WarningMasks, current: WarningMasks) {
  return (
    previous.size === current.size &&
    [...current].every(([id, mask]) => {
      const prior = previous.get(id);
      return prior?.length === mask.length && mask.every((byte, i) => byte === prior[i]);
    })
  );
}

export class Engine {
  private head!: Head;
  private metadata!: Metadata;
  private committedNameBinder: ReturnType<typeof nameBinder>;
  private usedBytes = 0;
  private allocations: string[] = [];
  private allocated = new Set<string>();
  private stagingBytes = 0;
  private axes = new WeakMap<number[], AxisIndex>();
  private axis(ids: number[]) {
    let index = this.axes.get(ids);
    if (!index) {
      index = new AxisIndex(ids);
      this.axes.set(ids, index);
    }
    return index;
  }
  private indices = new WeakMap<object, { rows: AxisIndex; cols: AxisIndex }>();
  private exportAddresses: string[] | undefined;
  private scanScope = new WeakMap<
    Head,
    { sheetId: string; range: Rect; rows: Set<number>; columns: Set<number>; addresses?: string[] }
  >();
  private searchResults = new WeakMap<
    Head,
    {
      sheetId: string;
      query: string;
      scope: string;
      caseSensitive: boolean;
      wholeCell: boolean;
      visibleOnly: boolean;
      formulasOnly: boolean;
      positions: Uint32Array;
    }
  >();
  private compressionQueue = new Set<string>();
  private directoryEntries = new Map<string, Record<string, Pointer>>();
  private observedHeadSignature?: string;
  private changed = new Set<string>();
  private references = new Map<string, number>();
  private histories = new Map<string, History>();
  private used: Record<string, Rect> = {};
  private sizes = new Map<string, number>();
  private cache: ByteCache<ColumnPage>;
  private cancelled = false;
  private importRead?: AbortController;
  private historyAudit?: AbortController;
  private headPublication?: AbortController;
  private conditionalRead?: AbortController;
  private pendingValidationWarning?: PendingValidationWarning;
  private validationListSheets = new WeakMap<NonNullable<Metadata['validation']>, string[]>();
  private poisoned = false;
  private writer = false;
  private release?: () => void;
  private writerRequest?: Promise<void>;
  private calculator: AsyncCalculation;
  private seen: ByteCache<{ signature: string; commit?: Commit }>;
  constructor(
    private db: Database,
    readonly id: string,
    cacheBytes = 64 * 1024 * 1024,
    private progress: (p: Progress) => void = () => {},
  ) {
    const retryBytes = Math.min(2 * 1024 * 1024, Math.floor(cacheBytes / 16));
    this.seen = new ByteCache(retryBytes);
    const calculationBytes = Math.min(4 * 1024 * 1024, Math.floor(cacheBytes / 8));
    this.cache = new ByteCache(Math.max(0, cacheBytes - calculationBytes - retryBytes));
    this.calculator = new AsyncCalculation(
      (s, r, c) => this.cell(s, r, c),
      (name) =>
        this.metadata.snapshot.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id,
      calculationBytes,
      (sheet, row, column) => this.formulaAST(sheet, row, column),
      () => this.metadata.snapshot.dateSystem,
      () => this.check(),
    );
  }
  get isWriter() {
    return this.writer;
  }
  async lock() {
    await new Promise<void>((resolve, reject) => {
      const request = requestWorkbookWriter(this.db.db.name, this.id, async (writer) => {
        this.writer = writer;
        resolve();
        if (writer)
          await new Promise<void>((release) => {
            this.release = release;
          });
      });
      this.writerRequest = request.catch(reject);
    });
  }
  private releaseWriter() {
    this.writer = false;
    this.release?.();
    this.release = undefined;
    const request = this.writerRequest;
    this.writerRequest = undefined;
    return request;
  }
  async tryAcquireWriteLock() {
    if (this.writer) return { writer: true, view: this.view() };
    await this.lock();
    if (!this.writer) return { writer: false };
    try {
      await this.reload();
      await this.recover();
      return { writer: true, view: this.view() };
    } catch (error) {
      await this.releaseWriter();
      throw error;
    }
  }
  private check() {
    assert(!this.cancelled, 'ABORTED', 'Operation cancelled');
  }
  begin() {
    assert(!this.poisoned, 'WORKER_FAILED', 'Reopen the workbook after an uncertain commit');
    this.cancelled = false;
  }
  cancel() {
    this.cancelled = true;
    const reason = new OpenSheetError('ABORTED', 'Operation cancelled');
    this.importRead?.abort(reason);
    this.historyAudit?.abort(reason);
    this.headPublication?.abort(reason);
    this.conditionalRead?.abort(reason);
  }
  private get creationKey() {
    return `${this.id}/new-workbook`;
  }
  async open(
    input?: WorkbookSnapshot | WorkbookFile,
    budget = 256 * 1024 * 1024,
    preserveOrphans = true,
  ) {
    assert(
      Number.isSafeInteger(budget) && budget > 0,
      'INVALID_ARGUMENT',
      'Storage budget must be a positive integer',
    );
    const snapshot =
      input &&
      ('sheetOrder' in input
        ? input
        : decodeFileMetadata({
            ...input,
            sheets: input.sheets.map((s) => ({ ...s, blocks: [] })),
          }));
    await this.lock();
    // Another tab can hold the writer lock before it has a head for readers to open.
    const waitUntil = Date.now() + 5000;
    while (!this.writer && !(await this.headExists())) {
      if (Date.now() >= waitUntil)
        throw new OpenSheetError(
          'REVISION_CONFLICT',
          'Another tab is still opening this workbook; try again',
        );
      await new Promise<void>((resolve) => setTimeout(resolve, 25));
      await this.lock();
    }
    if (!this.writer) {
      await this.loadReadOnly(true);
      return this.view();
    }
    const storedHead = await this.db.get<Head>('heads', this.id);
    const existing = storedHead !== undefined ? await this.restoreHead(storedHead) : undefined;
    if (existing) {
      this.head = existing;
      this.metadata = await this.readMetadata(this.head.meta);
      if (this.metadata.namedRanges) this.resetCommittedNameBinder();
      assert(this.metadata, 'CORRUPT_STORAGE', 'Workbook metadata is missing');
      this.checkDirectorySheets();
      // Visibility is derived from cells; scalar history entries can share metadata.
      await this.filters(this.head, this.metadata);
      await this.recover();
    } else {
      assert(snapshot && this.writer, 'INVALID_ARGUMENT', 'Workbook does not exist or is locked');
      const range = prefixRange(this.id);
      // The marker is removed with the first head write. Unmarked data may belong to a lost head.
      if (
        preserveOrphans &&
        (await this.db.get<string>('scratch', this.creationKey)) !== UNPUBLISHED_WORKBOOK
      ) {
        const [records, sizes, scratch] = await Promise.all([
          this.db.hasAny('records', range),
          this.db.hasAny('sizes', range),
          this.db.hasAny('scratch', range),
        ]);
        assert(
          !records && !sizes && !scratch,
          'CORRUPT_STORAGE',
          'Workbook head is missing but stored data remains; restore a backup',
        );
      }
      await this.db.write('records', [], [range]);
      await this.db.write('scratch', [[this.creationKey, UNPUBLISHED_WORKBOOK]], [range]);
      this.head = {
        meta: '',
        blocks: {},
        revision: snapshot.revision,
        past: [],
        future: [],
        historyBytes: 0,
        budget,
      };
      this.usedBytes = recordBytes(this.id, this.storedHead(this.head));
      this.metadata = {
        snapshot: { ...snapshot, sheets: snapshot.sheets.map((s) => ({ ...s, cells: {} })) },
        filtered: {},
      };
      if (input && !('sheetOrder' in input)) await this.importJSON(input, budget);
      else await this.replace(snapshot, budget);
    }
    return this.view();
  }
  private async liveIds(head = this.head) {
    const ids = new Set([
      head.meta,
      ...Object.values(head.blocks).map((p) => p.id),
      ...Object.values(head.directory ?? {}),
      ...head.past,
      ...head.future,
    ]);
    for (const id of [...head.past, ...head.future]) {
      const h = await this.readHistory(id);
      ids.add(h.before);
      ids.add(h.after);
      for (const [, a, b] of h.changes) {
        if (a) ids.add(a.id);
        if (b) ids.add(b.id);
      }
    }
    return ids;
  }
  private async liveBytes() {
    let total = recordBytes(this.id, this.storedHead(this.head));
    const ids = [...(await this.liveIds())];
    const sizes = await this.db.recordSizes(ids);
    ids.forEach((id, i) => {
      total += sizes[i] + recordBytes(id, sizes[i]);
    });
    return total;
  }
  private retain(id: string, delta: number) {
    if (!id) return;
    const count = (this.references.get(id) ?? 0) + delta;
    assert(count >= 0, 'CORRUPT_STORAGE', 'Negative record reference count');
    if (count) this.references.set(id, count);
    else this.references.delete(id);
  }
  private retainHistory(id: string, h: History, delta: number) {
    this.retain(id, delta);
    this.retain(h.before, delta);
    this.retain(h.after, delta);
    for (const [, a, b] of h.changes) {
      if (a) this.retain(a.id, delta);
      if (b) this.retain(b.id, delta);
    }
  }
  private validPointer(value: unknown): value is Pointer {
    if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
    const pointer = value as Pointer;
    return (
      Object.keys(pointer).every((key) =>
        [
          'id',
          'bytes',
          'count',
          'endRow',
          'endColumn',
          'formulas',
          'styles',
          'rowMask',
          'columnMask',
        ].includes(key),
      ) &&
      typeof pointer.id === 'string' &&
      pointer.id.startsWith(`${this.id}/`) &&
      Number.isSafeInteger(pointer.bytes) &&
      pointer.bytes > 0 &&
      Number.isInteger(pointer.count) &&
      pointer.count >= 0 &&
      pointer.count <= BLOCK_ROWS * BLOCK_COLUMNS &&
      Number.isInteger(pointer.endRow) &&
      pointer.endRow > 0 &&
      pointer.endRow <= LIMITS.rows &&
      Number.isInteger(pointer.endColumn) &&
      pointer.endColumn > 0 &&
      pointer.endColumn <= LIMITS.columns &&
      (pointer.rowMask === undefined ||
        (typeof pointer.rowMask === 'string' && /^[\da-f]{1,16}$/i.test(pointer.rowMask))) &&
      (pointer.columnMask === undefined ||
        (Number.isInteger(pointer.columnMask) &&
          pointer.columnMask >= 0 &&
          pointer.columnMask <= 0xffffffff)) &&
      (pointer.formulas === undefined ||
        (Array.isArray(pointer.formulas) &&
          pointer.formulas.every((name) => typeof name === 'string'))) &&
      (pointer.styles === undefined ||
        (Array.isArray(pointer.styles) &&
          pointer.styles.every((style) => typeof style === 'string')))
    );
  }
  private samePointer(a: Pointer | null | undefined, b: Pointer | null | undefined): boolean {
    if (!a || !b) return !a && !b;
    const sameList = (left: string[] | undefined, right: string[] | undefined) =>
      left === right ||
      (left !== undefined &&
        right !== undefined &&
        left.length === right.length &&
        left.every((value, index) => value === right[index]));
    return (
      a.id === b.id &&
      a.bytes === b.bytes &&
      a.count === b.count &&
      a.endRow === b.endRow &&
      a.endColumn === b.endColumn &&
      a.rowMask === b.rowMask &&
      a.columnMask === b.columnMask &&
      sameList(a.formulas, b.formulas) &&
      sameList(a.styles, b.styles)
    );
  }
  private async readHistory(id: string): Promise<History> {
    const history = await this.db.get<History>('records', id);
    const owned = (value: unknown) => typeof value === 'string' && value.startsWith(`${this.id}/`);
    const pointer = (value: unknown) => value === null || this.validPointer(value);
    const address = (value: unknown) => {
      if (typeof value !== 'string') return false;
      const match = /^[\w-]+\/(0|[1-9]\d*)\/(0|[1-9]\d*)$/.exec(value);
      return (
        !!match &&
        Number(match[1]) <= Math.floor(0xffffffff / BLOCK_ROWS) &&
        Number(match[2]) <= Math.floor(0xffffffff / BLOCK_COLUMNS)
      );
    };
    assert(
      history &&
        typeof history === 'object' &&
        !Array.isArray(history) &&
        Object.keys(history).every((key) =>
          ['before', 'after', 'changes', 'bytes', 'ranges'].includes(key),
        ) &&
        owned(history.before) &&
        owned(history.after) &&
        Number.isSafeInteger(history.bytes) &&
        history.bytes >= 0 &&
        history.bytes <= 32 * 1024 * 1024 &&
        Array.isArray(history.changes) &&
        history.changes.every(
          (change) =>
            Array.isArray(change) &&
            change.length === 3 &&
            address(change[0]) &&
            (change[1] !== null || change[2] !== null) &&
            pointer(change[1]) &&
            pointer(change[2]),
        ) &&
        new Set(history.changes.map((change) => change[0])).size === history.changes.length &&
        Array.isArray(history.ranges) &&
        history.ranges.every(
          (range) =>
            range &&
            typeof range === 'object' &&
            !Array.isArray(range) &&
            Object.keys(range).every((key) =>
              ['sheetId', 'startRow', 'endRow', 'startColumn', 'endColumn'].includes(key),
            ) &&
            typeof range.sheetId === 'string' &&
            Number.isInteger(range.startRow) &&
            range.startRow >= 0 &&
            Number.isInteger(range.endRow) &&
            range.endRow > range.startRow &&
            range.endRow <= LIMITS.rows &&
            Number.isInteger(range.startColumn) &&
            range.startColumn >= 0 &&
            Number.isInteger(range.endColumn) &&
            range.endColumn > range.startColumn &&
            range.endColumn <= LIMITS.columns,
        ),
      'CORRUPT_STORAGE',
      'Invalid workbook history; open with a compatible version or restore a backup',
    );
    return history;
  }
  private async initializeReferences(audit?: HistoryAudit) {
    this.references.clear();
    this.histories.clear();
    this.retain(this.head.meta, 1);
    for (const id of Object.values(this.head.directory ?? {})) this.retain(id, 1);
    for (const p of Object.values(this.head.blocks)) this.retain(p.id, 1);
    let pastBytes = 0;
    const checkedMetadata = new Set([this.head.meta]);
    for (const [index, id] of [...this.head.past, ...this.head.future].entries()) {
      audit?.signal.throwIfAborted();
      const h = await this.readHistory(id);
      for (const metadataId of [h.before, h.after]) {
        if (checkedMetadata.has(metadataId)) continue;
        // Refuse to open a history that this engine could neither restore nor safely prune.
        const stored = await this.readMetadataEnvelope(metadataId);
        const { snapshot } = stored;
        // Persisted metadata has no cell pages. Validate its compressed shape
        // without allocating the expanded row/column orders of each revision.
        assert(
          Array.isArray(snapshot.sheets) &&
            snapshot.sheets.every(
              (sheet) => Array.isArray(sheet?.blocks) && sheet.blocks.length === 0,
            ),
          'CORRUPT_STORAGE',
          'Invalid historical workbook metadata',
        );
        try {
          validateCompressedFileMetadata(legacyMetadataShape(snapshot));
        } catch (error) {
          if (!(error instanceof OpenSheetError)) throw error;
          throw new OpenSheetError(
            'CORRUPT_STORAGE',
            `Invalid historical workbook metadata (${error.message}). Restore a backup or open with a compatible version.`,
          );
        }
        this.validateStoredStyleIds(stored);
        this.checkStoredRules(stored);
        checkedMetadata.add(metadataId);
      }
      if (index < this.head.past.length) pastBytes += h.bytes;
      this.histories.set(id, h);
      this.retainHistory(id, h, 1);
    }
    assert(
      pastBytes === this.head.historyBytes,
      'CORRUPT_STORAGE',
      'Workbook history accounting differs; restore a backup',
    );
    await this.checkHistoricalDirectories(audit);
  }

  private async checkHistoricalDirectories(audit?: HistoryAudit) {
    // Reconstruct both branches from the current directory. Counts avoid scanning
    // every page for every revision while still checking unchanged pages when
    // a history entry changes the metadata.
    for (const redo of [false, true]) {
      const historyIds = redo ? this.head.future : this.head.past;
      if (!historyIds.length) continue;
      const blocks = { ...this.head.blocks };
      const sheets = new Map<string, number>();
      const styles = new Map<string, number>();
      const adjust = (counts: Map<string, number>, key: string, delta: number) => {
        const count = (counts.get(key) ?? 0) + delta;
        if (count) counts.set(key, count);
        else counts.delete(key);
      };
      const account = (address: string, pointer: Pointer, delta: number) => {
        adjust(sheets, address.slice(0, address.indexOf('/')), delta);
        for (const style of pointer.styles ?? []) adjust(styles, style, delta);
      };
      for (const [address, pointer] of Object.entries(blocks)) account(address, pointer, 1);
      let metadataId = this.head.meta;
      let auditMetadata = this.metadata;
      let validSheets = new Set(this.metadata.snapshot.sheets.map((sheet) => sheet.id));
      let validStyles = new Set(Object.keys(this.metadata.snapshot.styles));
      for (let i = historyIds.length - 1; i >= 0; i--) {
        audit?.signal.throwIfAborted();
        const history = this.histories.get(historyIds[i])!;
        let connected = metadataId === (redo ? history.before : history.after);
        for (const [address, before, after] of history.changes) {
          const current = Object.hasOwn(blocks, address) ? blocks[address] : undefined;
          connected &&= this.samePointer(current, redo ? before : after);
          if (Object.hasOwn(blocks, address)) account(address, blocks[address], -1);
          const pointer = redo ? after : before;
          if (pointer) {
            blocks[address] = pointer;
            account(address, pointer, 1);
          } else delete blocks[address];
        }
        const targetId = redo ? history.after : history.before;
        const changedMetadata = targetId !== metadataId;
        if (changedMetadata) {
          const stored = await this.readMetadataEnvelope(targetId);
          validSheets = new Set(stored.snapshot.sheets.map((sheet) => sheet.id));
          validStyles = new Set(stored.styleIds);
          metadataId = targetId;
          if (audit) auditMetadata = this.decodeStoredMetadata(stored);
        }
        for (const id of sheets.keys())
          assert(
            validSheets.has(id),
            'CORRUPT_STORAGE',
            'Block directory references an unknown sheet',
          );
        for (const id of styles.keys())
          assert(
            validStyles.has(id),
            'CORRUPT_STORAGE',
            'Block directory references an unknown style',
          );
        assert(
          connected,
          'CORRUPT_STORAGE',
          'Workbook history does not match the current revision; restore a backup',
        );
        if (audit)
          await audit.pages(
            blocks,
            auditMetadata,
            changedMetadata ? Object.keys(blocks) : history.changes.map(([address]) => address),
          );
      }
    }
  }
  private async recover() {
    await this.initializeReferences();
    for (const id of this.references.keys()) this.compressionQueue.add(id);
    const live = await this.liveIds();
    const liveList = [...live];
    const ledger = await this.db.recordSizes(liveList);
    this.usedBytes = recordBytes(this.id, this.storedHead(this.head));
    this.sizes.clear();
    liveList.forEach((id, i) => {
      const bytes = ledger[i] + recordBytes(id, ledger[i]);
      this.usedBytes += bytes;
      this.sizes.set(id, bytes);
    });
    // Validate the ledger before any reclamation; a late malformed entry must not
    // leave a partially cleaned database when recovery reports failure.
    for await (const batch of this.db.scan<number>('sizes', prefixRange(this.id))) {
      for (const [, value] of batch)
        assert(
          Number.isSafeInteger(value) && value > 0,
          'CORRUPT_STORAGE',
          'Invalid storage ledger; restore a backup',
        );
    }
    for await (const batch of this.db.scanKeys('sizes', prefixRange(this.id))) {
      const dead: string[] = [];
      for (const k of batch) {
        const id = String(k);
        if (!live.has(id)) dead.push(id);
      }
      if (dead.length) await this.db.write('records', [], dead);
    }
    await this.db.write('scratch', [], [prefixRange(this.id)]);
  }
  async reload() {
    if (!this.writer) {
      await this.loadReadOnly(false);
      return this.view();
    }
    const storedHead = await this.db.get<Head>('heads', this.id);
    assert(storedHead, 'CORRUPT_STORAGE', 'Workbook head is missing; restore a backup');
    this.head = await this.restoreHead(storedHead);
    this.metadata = await this.readMetadata(this.head.meta);
    this.resetCommittedNameBinder();
    this.checkDirectorySheets();
    this.exportAddresses = undefined;
    this.cache.clear();
    this.calculator.clear();
    this.usedBytes = await this.liveBytes();
    await this.initializeReferences();
    this.used = {};
    return this.view();
  }
  async reloadIfChanged() {
    const current = await this.db.get<Head>('heads', this.id);
    assert(current, 'CORRUPT_STORAGE', 'Workbook head is missing; restore a backup');
    if (JSON.stringify(current) === this.observedHeadSignature) return undefined;
    return this.reload();
  }
  async headExists() {
    return (await this.db.get<Head>('heads', this.id)) !== undefined;
  }
  private async loadReadOnly(deriveFilters: boolean) {
    const started = Date.now();
    for (let attempt = 0; attempt < 64; attempt++) {
      const stored = await this.db.get<Head>('heads', this.id);
      assert(stored, 'CORRUPT_STORAGE', 'Workbook head is missing; restore a backup');
      const signature = JSON.stringify(stored);
      let failed = false,
        failure: unknown;
      try {
        this.head = await this.restoreHead(stored);
        this.metadata = await this.readMetadata(this.head.meta);
        this.resetCommittedNameBinder();
        this.checkDirectorySheets();
        this.exportAddresses = undefined;
        this.cache.clear();
        this.calculator.clear();
        this.used = {};
        if (deriveFilters) await this.filters(this.head, this.metadata);
        this.usedBytes = await this.liveBytes();
        await this.initializeReferences();
      } catch (error) {
        failed = true;
        failure = error;
      }
      const current = await this.db.get<Head>('heads', this.id);
      if (JSON.stringify(current) !== signature) {
        if (attempt === 63 || Date.now() - started >= 5000)
          throw new OpenSheetError(
            'REVISION_CONFLICT',
            'Workbook changed while opening; try again',
          );
        await new Promise<void>((resolve) => setTimeout(resolve, 10));
        continue;
      }
      if (failed) throw failure;
      this.observedHeadSignature = signature;
      return;
    }
  }
  private async allocate(value: unknown, budget = this.head.budget) {
    this.check();
    const id = `${this.id}/${uid('record')}`;
    const rawBytes = recordBytes(id, value);
    const bytes = rawBytes + recordBytes(id, rawBytes);
    assert(
      this.usedBytes + this.stagingBytes + bytes <= budget,
      'STORAGE_BUDGET',
      'Application storage budget exceeded (including staging and history)',
    );
    await this.db.write('records', [[id, value]]);
    this.usedBytes += bytes;
    this.sizes.set(id, bytes);
    this.allocations.push(id);
    this.allocated.add(id);
    return id;
  }
  private async readMetadataEnvelope(id: string): Promise<StoredMetadata> {
    const stored = await this.db.get<StoredMetadata>('records', id);
    assert(stored, 'CORRUPT_STORAGE', 'Workbook metadata is missing');
    const engineVersion = this.head.engineFormatVersion ?? 1;
    assert(
      typeof stored === 'object' &&
        !Array.isArray(stored) &&
        Object.keys(stored).every(
          (key) =>
            ['snapshot', 'styleIds', 'filtered', 'importRevision'].includes(key) ||
            (key === 'validation' && engineVersion >= 2) ||
            (key === 'conditionalFormats' && engineVersion >= 3) ||
            (key === 'namedRanges' && engineVersion >= 4),
        ),
      'CORRUPT_STORAGE',
      'Unknown stored workbook metadata; open with a compatible version or restore a backup',
    );
    const version = stored.snapshot?.schemaVersion;
    assert(
      Number.isSafeInteger(version) && version > 0,
      'CORRUPT_STORAGE',
      'Invalid stored workbook schema',
    );
    assert(
      (version === 3 &&
        stored.validation === undefined &&
        stored.conditionalFormats === undefined) ||
        (version === 4 &&
          engineVersion >= 2 &&
          stored.validation !== undefined &&
          stored.conditionalFormats === undefined) ||
        (version === 5 && engineVersion >= 3 && stored.conditionalFormats !== undefined) ||
        (version === 6 && engineVersion >= 4 && stored.namedRanges !== undefined),
      'UNSUPPORTED_VERSION',
      `Stored workbook schema ${version} is unsupported; use a compatible version`,
    );
    assert(
      version === 6 || stored.namedRanges === undefined,
      'CORRUPT_STORAGE',
      'Unexpected stored named ranges',
    );
    return stored;
  }
  private validateStoredStyleIds(stored: StoredMetadata): void {
    assert(
      Array.isArray(stored.snapshot.styles) &&
        Array.isArray(stored.styleIds) &&
        stored.styleIds.length === stored.snapshot.styles.length &&
        new Set(stored.styleIds).size === stored.styleIds.length &&
        stored.styleIds.every(
          (id) =>
            typeof id === 'string' &&
            id.length <= 100 &&
            /^[-\w]+$/.test(id) &&
            !['__proto__', 'prototype', 'constructor'].includes(id),
        ),
      'CORRUPT_STORAGE',
      'Invalid stored style identities',
    );
  }
  private async readMetadata(id: string): Promise<Metadata> {
    return this.decodeStoredMetadata(await this.readMetadataEnvelope(id));
  }
  private decodeStoredMetadata(stored: StoredMetadata): Metadata {
    const snapshot = decodeFileMetadata(legacyMetadataShape(stored.snapshot));
    this.validateStoredStyleIds(stored);
    this.checkStoredRules(stored);
    snapshot.styles = Object.fromEntries(
      stored.styleIds.map((id, i) => [id, stored.snapshot.styles[i]]),
    );
    const { styleIds, ...metadata } = stored;
    return { ...metadata, snapshot };
  }
  private checkStoredRules(stored: StoredMetadata) {
    if (stored.namedRanges !== undefined) {
      try {
        validateNamedRangeFileGeometry(stored.namedRanges, stored.snapshot.sheets);
      } catch (error) {
        if (!(error instanceof OpenSheetError)) throw error;
        throw new OpenSheetError(
          'CORRUPT_STORAGE',
          `Invalid stored named ranges: ${error.message}`,
        );
      }
    }
    this.checkStoredRuleCollection(
      stored,
      stored.validation,
      validateValidationEntries,
      'validation',
    );
    this.checkStoredRuleCollection(
      stored,
      stored.conditionalFormats,
      validateConditionalRules,
      'conditional formatting',
    );
  }
  private checkStoredRuleCollection(
    stored: StoredMetadata,
    collection: Metadata['validation'] | Metadata['conditionalFormats'],
    validate: (input: unknown, rows: number, columns: number, names: boolean) => unknown,
    label: string,
  ) {
    if (collection === undefined) return;
    assert(
      collection && typeof collection === 'object' && !Array.isArray(collection),
      'CORRUPT_STORAGE',
      `Invalid stored ${label} rules`,
    );
    for (const [id, rules] of Object.entries(collection)) {
      const sheet = stored.snapshot.sheets.find((candidate) => candidate.id === id);
      assert(sheet, 'CORRUPT_STORAGE', `Stored ${label} references an unknown sheet`);
      try {
        validate(
          rules,
          sheet.rows.order.reduce((sum, run) => sum + run[1], 0),
          sheet.columns.order.reduce((sum, run) => sum + run[1], 0),
          stored.namedRanges !== undefined,
        );
      } catch (error) {
        if (!(error instanceof OpenSheetError)) throw error;
        throw new OpenSheetError(
          'CORRUPT_STORAGE',
          `Invalid stored ${label} rules: ${error.message}`,
        );
      }
    }
  }
  private compareAddress(a: string, b: string) {
    const [sa, ra, ca] = a.split('/'),
      [sb, rb, cb] = b.split('/');
    return sa < sb ? -1 : sa > sb ? 1 : +ra - +rb || +ca - +cb;
  }
  exportIndex(revision: number, after?: string, count = 32, sheetId?: string): string[] {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    assert(
      Number.isInteger(count) && count > 0 && count <= 64,
      'INVALID_ARGUMENT',
      'Invalid page batch',
    );
    const addresses = (this.exportAddresses ??= Object.keys(this.head.blocks).sort((a, b) =>
      this.compareAddress(a, b),
    ));
    let low = 0,
      high = addresses.length;
    const before = (address: string) =>
      after
        ? this.compareAddress(address, after) <= 0
        : sheetId
          ? address.split('/')[0] < sheetId
          : false;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (before(addresses[mid])) low = mid + 1;
      else high = mid;
    }
    const output: string[] = [];
    for (let i = low; i < addresses.length && output.length < count; i++) {
      const address = addresses[i];
      if (sheetId && !address.startsWith(`${sheetId}/`)) break;
      output.push(address);
    }
    return output;
  }
  validationRules(sheetId: string, revision: number): ValidationEntry[] {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    assert(
      this.metadata.snapshot.sheets.some((sheet) => sheet.id === sheetId),
      'INVALID_ARGUMENT',
      'Unknown sheet',
    );
    const rules = this.metadata.validation;
    return rules && Object.hasOwn(rules, sheetId) ? structuredClone(rules[sheetId]) : [];
  }
  namedRanges(revision: number): NamedRange[] {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return structuredClone(this.metadata.namedRanges ?? []);
  }
  private resetCommittedNameBinder() {
    this.committedNameBinder = nameBinder(this.metadata);
    this.calculator.setNameBinder(this.committedNameBinder);
  }
  resolveNamedRange(
    name: string,
    sheetId: string,
    localOnly: boolean,
    revision: number,
  ): NamedRange | undefined {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    assert(
      typeof name === 'string' &&
        name.length > 0 &&
        name.length <= 255 &&
        typeof sheetId === 'string' &&
        typeof localOnly === 'boolean',
      'INVALID_ARGUMENT',
      'Invalid named-range lookup',
    );
    const binder = this.committedNameBinder;
    if (binder && isFormulaName(name)) return binder.resolve(name, sheetId, localOnly);
    assert(
      this.metadata.snapshot.sheets.some(({ id }) => id === sheetId),
      'INVALID_ARGUMENT',
      'Unknown sheet',
    );
    return undefined;
  }
  conditionalFormatRules(sheetId: string, revision: number): ConditionalRule[] {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    assert(
      this.metadata.snapshot.sheets.some(({ id }) => id === sheetId),
      'INVALID_ARGUMENT',
      'Unknown sheet',
    );
    const formats = this.metadata.conditionalFormats;
    return formats && Object.hasOwn(formats, sheetId) ? structuredClone(formats[sheetId]) : [];
  }
  async readConditionalStyles(
    sheetId: string,
    range: Rect,
    revision: number,
  ): Promise<CellStyle[]> {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    validateRect(range);
    const sheet = this.metadata.snapshot.sheets.find(({ id }) => id === sheetId);
    assert(
      sheet && range.endRow <= sheet.rowOrder.length && range.endColumn <= sheet.columnOrder.length,
      'INVALID_RANGE',
      'Conditional formatting range exceeds sheet dimensions',
    );
    const area = (range.endRow - range.startRow) * (range.endColumn - range.startColumn);
    assert(area <= 10_000, 'LIMIT_EXCEEDED', 'Conditional formatting viewport exceeds work budget');
    const positions: { row: number; column: number }[] = [];
    for (let row = range.startRow; row < range.endRow; row++)
      for (let column = range.startColumn; column < range.endColumn; column++)
        positions.push({ row, column });
    const formats = this.metadata.conditionalFormats;
    const rules =
      formats && Object.hasOwn(formats, sheetId)
        ? formats[sheetId].filter((rule) => intersects(rule.range, range))
        : [];
    return this.resolveConditionalStyles(sheetId, rules, positions);
  }
  /** Resolve only painted cells covered by rules, including visible merge anchors. */
  async readViewportConditionalStyles(
    sheetId: string,
    positions: { row: number; column: number }[],
    revision: number,
  ) {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    assert(
      Array.isArray(positions) && positions.length <= 10_000,
      'LIMIT_EXCEEDED',
      'Conditional formatting viewport exceeds work budget',
    );
    const sheet = this.metadata.snapshot.sheets.find(({ id }) => id === sheetId);
    assert(sheet, 'INVALID_ARGUMENT', 'Unknown conditional formatting sheet');
    const formats = this.metadata.conditionalFormats;
    const rules = formats && Object.hasOwn(formats, sheetId) ? formats[sheetId] : [];
    for (const { row, column } of positions) {
      assert(
        Number.isInteger(row) &&
          row >= 0 &&
          row < sheet.rowOrder.length &&
          Number.isInteger(column) &&
          column >= 0 &&
          column < sheet.columnOrder.length,
        'INVALID_RANGE',
        'Conditional formatting cell is outside the sheet',
      );
    }
    const coverage = planConditionalCoverage(rules, positions);
    const covered = positions.filter(
      (_position, index) => coverage.cells[index].ruleIndexes.length,
    );
    if (!covered.length) return [];
    const styles = await this.resolveConditionalStyles(sheetId, rules, covered, {
      ...coverage,
      cells: coverage.cells.filter((cell) => cell.ruleIndexes.length),
    });
    return covered.map((position, index) => ({ ...position, style: styles[index] }));
  }
  private async resolveConditionalStyles(
    sheetId: string,
    rules: readonly ConditionalRule[],
    positions: { row: number; column: number }[],
    coverage?: ConditionalCoverage,
  ) {
    const controller = new AbortController();
    this.conditionalRead = controller;
    try {
      return await this.conditionalStagedViewport(
        this.head,
        this.metadata,
        sheetId,
        rules,
        positions,
        controller.signal,
        coverage,
      );
    } finally {
      this.conditionalRead = undefined;
    }
  }
  exportStyles(revision: number) {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    this.assertNoConditionalExportLoss();
    assert(
      !this.metadata.namedRanges,
      'UNSUPPORTED_FEATURE',
      'Named ranges require a schema-6 native backup',
    );
    assert(
      !Object.values(this.metadata.validation ?? {}).some((rules) => rules.length),
      'UNSUPPORTED_FEATURE',
      'Active validation rules cannot be exported to schema 3',
    );
    return this.usedExportStyles();
  }
  private usedExportStyles() {
    const used = new Set(
      Object.values(this.head.blocks).flatMap((pointer) => pointer.styles ?? []),
    );
    return Object.keys(this.metadata.snapshot.styles).filter((id) => used.has(id));
  }
  exportNativeMetadata(revision: number) {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    const validation = this.metadata.validation;
    return {
      ids: this.usedExportStyles(),
      validation:
        validation && Object.values(validation).some((rules) => rules.length)
          ? validation
          : undefined,
      conditionalFormats: this.metadata.conditionalFormats,
      namedRanges: this.metadata.namedRanges,
      pages: Object.keys(this.head.blocks).length,
    };
  }
  private assertNoConditionalExportLoss() {
    assert(
      !Object.values(this.metadata.conditionalFormats ?? {}).some((rules) => rules.length),
      'UNSUPPORTED_FEATURE',
      'Active conditional formatting requires a schema-5 native backup',
    );
  }
  async exportBlock(address: string, revision: number): Promise<EncodedBlock> {
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    const pointer = this.head.blocks[address];
    assert(pointer, 'INVALID_ARGUMENT', 'Unknown export block');
    const encoded = await this.db.get<EncodedBlock>('records', pointer.id);
    this.check();
    assert(encoded, 'CORRUPT_STORAGE', 'Export block is missing');
    assert(revision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    return this.inflate(encoded);
  }
  private async inflate(bytes: Uint8Array, signal?: AbortSignal) {
    if (bytes[0] !== 79 || bytes[1] !== 83 || bytes[2] !== 71) return bytes;
    assert(bytes.length >= 12 && bytes[3] === 3, 'CORRUPT_STORAGE', 'Invalid compressed page');
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const page = await unpackPage(
      bytes.subarray(12),
      1,
      view.getUint32(4, true),
      undefined,
      signal,
    );
    assert(
      crc32(page) === view.getUint32(8, true),
      'CORRUPT_STORAGE',
      'Stored page checksum differs',
    );
    return page;
  }
  get hasPendingCompaction() {
    return this.compressionQueue.size > 0;
  }
  async compact(count = 8, timing?: CompactionTiming) {
    if (!this.writer) return;
    const batch: string[] = [];
    for (const id of this.compressionQueue) {
      if (batch.length >= count) break;
      batch.push(id);
    }
    for (const id of batch) {
      this.compressionQueue.delete(id);
      if (!this.references.has(id)) continue;
      const readStarted = timing ? performance.now() : 0;
      const bytes = await this.db.get<unknown>('records', id);
      if (timing) {
        timing.readMs += performance.now() - readStarted;
        timing.recordsRead++;
      }
      if (!(bytes instanceof Uint8Array) || bytes.length < 512 || bytes[2] !== 80) continue;
      const compressStarted = timing ? performance.now() : 0;
      const compressed = await gzipPage(bytes);
      if (timing) timing.compressMs += performance.now() - compressStarted;
      if (compressed.codec === 0 || compressed.bytes.length + 12 > bytes.length * 0.9) continue;
      const record = new Uint8Array(compressed.bytes.length + 12),
        view = new DataView(record.buffer);
      record.set([79, 83, 71, 3]);
      view.setUint32(4, bytes.length, true);
      view.setUint32(8, crc32(bytes), true);
      record.set(compressed.bytes, 12);
      const raw = recordBytes(id, record),
        size = raw + recordBytes(id, raw),
        old = this.sizes.get(id)!;
      // Include replacement staging before the atomic record/ledger transaction.
      if (this.usedBytes + size > this.head.budget) continue;
      const writeStarted = timing ? performance.now() : 0;
      await this.db.write('records', [[id, record]]);
      if (timing) {
        timing.writeMs += performance.now() - writeStarted;
        timing.recordsRewritten++;
      }
      this.sizes.set(id, size);
      this.usedBytes += size - old;
    }
    return {
      bytes: this.usedBytes,
      cacheBytes: this.cache.bytes + this.calculator.cacheBytes + this.seen.bytes,
    };
  }
  private async collect(candidates: Iterable<string>) {
    if (this.poisoned) return;
    const dead = [...new Set(candidates)].filter((id) => !this.references.has(id));
    if (dead.length) await this.db.write('records', [], dead);
    for (const id of dead) {
      this.usedBytes -= this.sizes.get(id) ?? 0;
      this.sizes.delete(id);
      this.cache.delete(id);
    }
  }
  private async cleanup(candidates: Iterable<string>) {
    // Failed reclamation remains charged and is retried on reopen. It must not
    // replace either a successful commit or the original operation error.
    try {
      await this.collect(candidates);
    } catch {
      /* Keep unreclaimed bytes charged. */
    }
  }
  private bucket(address: string) {
    let hash = 2166136261;
    for (const c of address) hash = Math.imul(hash ^ c.charCodeAt(0), 16777619);
    return String((hash >>> 0) % 256);
  }
  private storedHead(head: Head) {
    const { blocks, ...rest } = head;
    return { ...rest, directory: head.directory ?? {} };
  }
  private checkDirectorySheets(head = this.head, metadata = this.metadata) {
    const sheetIds = new Set(metadata.snapshot.sheets.map((sheet) => sheet.id));
    for (const address in head.blocks) {
      if (!Object.hasOwn(head.blocks, address)) continue;
      const pointer = head.blocks[address];
      assert(
        sheetIds.has(address.slice(0, address.indexOf('/'))),
        'CORRUPT_STORAGE',
        'Block directory references an unknown sheet',
      );
      assert(
        pointer.styles === undefined ||
          pointer.styles.every((id) => Object.hasOwn(metadata.snapshot.styles, id)),
        'CORRUPT_STORAGE',
        'Block directory references an unknown style',
      );
    }
  }
  private async restoreHead(head: Head) {
    assert(
      head && typeof head === 'object' && !Array.isArray(head),
      'CORRUPT_STORAGE',
      'Invalid workbook head',
    );
    if (Object.hasOwn(head, 'engineFormatVersion')) {
      assert(
        Number.isSafeInteger(head.engineFormatVersion) && head.engineFormatVersion! > 0,
        'CORRUPT_STORAGE',
        'Invalid workbook engine format version',
      );
      assert(
        head.engineFormatVersion === 1 ||
          head.engineFormatVersion === 2 ||
          head.engineFormatVersion === 3 ||
          head.engineFormatVersion === 4,
        'UNSUPPORTED_VERSION',
        `Workbook engine format ${head.engineFormatVersion} is unsupported; use a compatible version`,
      );
    }
    assert(
      Object.keys(head).every((key) =>
        [
          'engineFormatVersion',
          'directory',
          'meta',
          'revision',
          'past',
          'future',
          'historyBytes',
          'budget',
        ].includes(key),
      ),
      'CORRUPT_STORAGE',
      'Unknown workbook head fields; open with a compatible version or restore a backup',
    );
    const owned = (value: unknown) => typeof value === 'string' && value.startsWith(`${this.id}/`);
    assert(
      owned(head.meta) &&
        Number.isSafeInteger(head.revision) &&
        head.revision >= 0 &&
        Number.isSafeInteger(head.budget) &&
        head.budget > 0 &&
        Number.isSafeInteger(head.historyBytes) &&
        head.historyBytes >= 0 &&
        head.historyBytes <= 32 * 1024 * 1024 &&
        Array.isArray(head.past) &&
        Array.isArray(head.future) &&
        head.past.length + head.future.length <= 100 &&
        [...head.past, ...head.future].every(owned) &&
        new Set([...head.past, ...head.future]).size === head.past.length + head.future.length,
      'CORRUPT_STORAGE',
      'Invalid workbook head history',
    );
    assert(
      head.directory &&
        typeof head.directory === 'object' &&
        !Array.isArray(head.directory) &&
        !Object.hasOwn(head, 'blocks') &&
        Object.entries(head.directory).every(
          ([bucket, id]) =>
            /^(0|[1-9]\d*)$/.test(bucket) &&
            Number(bucket) < 256 &&
            typeof id === 'string' &&
            id.startsWith(`${this.id}/`),
        ),
      'CORRUPT_STORAGE',
      'Unsupported workbook database format',
    );
    const blocks: Record<string, Pointer> = {};
    this.directoryEntries.clear();
    for (const [bucket, id] of Object.entries(head.directory)) {
      const entries = await this.db.get<Record<string, Pointer>>('records', id);
      assert(
        entries && typeof entries === 'object' && !Array.isArray(entries),
        'CORRUPT_STORAGE',
        'Invalid block directory',
      );
      for (const [address, pointer] of Object.entries(entries)) {
        const match = /^([\w-]+)\/(0|[1-9]\d*)\/(0|[1-9]\d*)$/.exec(address);
        assert(
          match &&
            Number(match[2]) <= Math.floor(0xffffffff / BLOCK_ROWS) &&
            Number(match[3]) <= Math.floor(0xffffffff / BLOCK_COLUMNS) &&
            this.bucket(address) === bucket &&
            !Object.hasOwn(blocks, address) &&
            this.validPointer(pointer),
          'CORRUPT_STORAGE',
          'Invalid block directory entry',
        );
      }
      this.directoryEntries.set(bucket, entries);
      Object.assign(blocks, entries);
    }
    return { ...head, blocks };
  }
  private async publish(
    next: Head,
    metadata: Metadata,
    ranges?: Selection[],
    signal?: AbortSignal,
    sourceHead?: SavedHeadCheck,
  ) {
    this.check();
    const previousDirectory = this.head.directory ?? {};
    const directory = { ...previousDirectory },
      dirty = new Map<string, Record<string, Pointer>>();
    for (const address of this.changed) {
      const bucket = this.bucket(address);
      if (!dirty.has(bucket)) dirty.set(bucket, { ...this.directoryEntries.get(bucket) });
      const entries = dirty.get(bucket)!;
      if (next.blocks[address]) entries[address] = next.blocks[address];
      else delete entries[address];
    }
    const oldDirectoryIds: string[] = [];
    for (const [bucket, entries] of dirty) {
      if (directory[bucket]) oldDirectoryIds.push(directory[bucket]);
      if (Object.keys(entries).length)
        directory[bucket] = await this.allocate(entries, next.budget);
      else delete directory[bucket];
    }
    next.directory = directory;
    next.engineFormatVersion = Math.max(
      this.head.engineFormatVersion ?? 1,
      metadata.namedRanges ? 4 : metadata.conditionalFormats ? 3 : metadata.validation ? 2 : 1,
    );
    const bytes =
      this.usedBytes -
      recordBytes(this.id, this.storedHead(this.head)) +
      recordBytes(this.id, this.storedHead(next));
    assert(bytes <= next.budget, 'STORAGE_BUDGET', 'Application storage budget exceeded');
    this.check();
    await this.db.write(
      'heads',
      [[this.id, this.storedHead(next)]],
      [],
      signal,
      this.head.meta ? undefined : this.creationKey,
      sourceHead,
    );
    try {
      const old = this.head;
      if ([...this.changed].some((a) => !!old.blocks[a] !== !!next.blocks[a]))
        this.exportAddresses = undefined;
      for (const id of Object.values(directory))
        if (!Object.values(previousDirectory).includes(id)) this.retain(id, 1);
      for (const id of oldDirectoryIds) this.retain(id, -1);
      for (const [bucket, entries] of dirty) {
        if (Object.keys(entries).length) this.directoryEntries.set(bucket, entries);
        else this.directoryEntries.delete(bucket);
      }
      const full = next.blocks !== old.blocks && !this.changed.size;
      if (full) {
        for (const p of Object.values(next.blocks)) this.retain(p.id, 1);
        for (const p of Object.values(old.blocks)) this.retain(p.id, -1);
      } else
        for (const address of this.changed) {
          const a = old.blocks[address],
            b = next.blocks[address];
          if (a?.id === b?.id) continue;
          if (b) this.retain(b.id, 1);
          if (a) this.retain(a.id, -1);
        }
      if (next.meta !== old.meta) {
        this.retain(next.meta, 1);
        this.retain(old.meta, -1);
      }
      const oldHistory = new Set([...old.past, ...old.future]),
        newHistory = new Set([...next.past, ...next.future]);
      for (const id of newHistory)
        if (!oldHistory.has(id)) {
          const h = this.histories.get(id) ?? (await this.readHistory(id));
          assert(h, 'CORRUPT_STORAGE', 'Missing new history');
          this.histories.set(id, h);
          this.retainHistory(id, h, 1);
        }
      for (const id of oldHistory)
        if (!newHistory.has(id)) {
          const h = this.histories.get(id)!;
          this.retainHistory(id, h, -1);
          this.histories.delete(id);
        }
      const priorSheets = new Map(this.metadata.snapshot.sheets.map((sh) => [sh.id, sh]));
      this.head = next;
      this.pendingValidationWarning = undefined;
      this.metadata = metadata;
      if (old.meta !== next.meta) {
        for (const sh of metadata.snapshot.sheets) {
          const prior = priorSheets.get(sh.id);
          // Compare identity order only when metadata changes; scalar commits skip this work.
          if (
            !prior ||
            prior.merges !== sh.merges ||
            prior.rowOrder.length !== sh.rowOrder.length ||
            prior.columnOrder.length !== sh.columnOrder.length ||
            prior.rowOrder.some((id, i) => id !== sh.rowOrder[i]) ||
            prior.columnOrder.some((id, i) => id !== sh.columnOrder[i])
          )
            delete this.used[sh.id];
        }
      }
      for (const a of this.changed)
        if (
          old.blocks[a]?.rowMask !== next.blocks[a]?.rowMask ||
          old.blocks[a]?.columnMask !== next.blocks[a]?.columnMask
        )
          delete this.used[a.split('/')[0]];
      this.usedBytes = bytes;
      if (old.meta !== next.meta && (metadata.namedRanges || this.calculator.hasNameBinder))
        this.resetCommittedNameBinder();
      else if (ranges) this.calculator.invalidate(ranges);
      else this.calculator.clear();
      await this.cleanup(oldDirectoryIds);
    } catch {
      this.poisoned = true;
      throw new OpenSheetError('WORKER_FAILED', 'Commit may have succeeded; reopen the workbook');
    }
  }
  view(): EngineView {
    const used = this.used;
    for (const s of this.metadata.snapshot.sheets) {
      if (Object.hasOwn(used, s.id)) continue;
      let endRow = 1,
        endColumn = 1;
      const rows = this.axis(s.rowOrder),
        cols = this.axis(s.columnOrder);
      for (const [address, p] of Object.entries(this.head.blocks))
        if (address.startsWith(`${s.id}/`)) {
          const [, br, bc] = address.split('/'),
            // Older directories can omit the occupancy masks. Include the
            // whole physical axis block rather than treating it as empty.
            mask = p.rowMask === undefined ? 0xffffffffffffffffn : BigInt('0x' + p.rowMask),
            columns = p.columnMask ?? 0xffffffff;
          for (let i = 0; i < 64; i++)
            if (mask & (1n << BigInt(i)))
              endRow = Math.max(endRow, (rows.get(+br * 64 + i) ?? -1) + 1);
          for (let i = 0; i < 32; i++)
            if (columns & (1 << i))
              endColumn = Math.max(endColumn, (cols.get(+bc * 32 + i) ?? -1) + 1);
        }
      for (const m of s.merges) {
        endRow = Math.max(endRow, m.endRow);
        endColumn = Math.max(endColumn, m.endColumn);
      }
      used[s.id] = { startRow: 0, startColumn: 0, endRow, endColumn };
    }
    const validation = this.metadata.validation;
    let validationListSheets = validation && this.validationListSheets.get(validation);
    if (validation && !validationListSheets) {
      validationListSheets = Object.entries(validation)
        .filter(([, entries]) => entries.some(({ rule }) => rule.kind === 'list'))
        .map(([sheetId]) => sheetId);
      this.validationListSheets.set(validation, validationListSheets);
    }
    return {
      snapshot: { ...this.metadata.snapshot, revision: this.head.revision },
      metadataId: this.head.meta,
      revision: this.head.revision,
      importRevision: this.metadata.importRevision,
      filtered: this.metadata.filtered,
      used,
      ...(validationListSheets?.length ? { validationListSheets } : {}),
      ...(this.metadata.conditionalFormats
        ? { conditionalFormatSheets: Object.keys(this.metadata.conditionalFormats) }
        : {}),
      ...(validation && Object.values(validation).some((rules) => rules.length)
        ? { hasValidationRules: true }
        : {}),
      ...(this.metadata.namedRanges ? { usesNamedFormulas: true } : {}),
      canUndo: !!this.head.past.length,
      canRedo: !!this.head.future.length,
      bytes: this.usedBytes,
      cacheBytes: this.cache.bytes + this.calculator.cacheBytes + this.seen.bytes,
      budget: this.head.budget,
    };
  }
  private async block(
    address: string,
    head = this.head,
    timing?: PageReadTiming,
  ): Promise<ColumnPage> {
    const p = head.blocks[address];
    if (!p) {
      if (timing) timing.absentPages++;
      return decodeBlock(encodeBlock({}, [], [], {}));
    }
    const cached = this.cache.get(p.id);
    if (cached) {
      if (timing) timing.cacheHits++;
      return cached;
    }
    if (timing) timing.cacheMisses++;
    let started = timing ? performance.now() : 0;
    const encoded = await this.db.get<EncodedBlock>('records', p.id);
    if (timing) {
      timing.storageMs += performance.now() - started;
      started = performance.now();
    }
    assert(encoded, 'CORRUPT_STORAGE', 'Data block is missing');
    const inflated = await this.inflate(encoded);
    if (timing) {
      const now = performance.now();
      timing.inflateMs += now - started;
      started = now;
    }
    const block = decodeBlock(inflated);
    if (timing) {
      const duration = performance.now() - started;
      timing.pageDecodeMs += duration;
      timing.decodeMs = timing.inflateMs + timing.pageDecodeMs;
    }
    this.cache.set(p.id, block, block.bytes);
    return block;
  }
  private async formulaAST(
    sheet: string,
    row: number,
    column: number,
    local?: StagedReadPage,
    timing?: PageReadTiming,
  ) {
    const sh = this.metadata.snapshot.sheets.find((item) => item.id === sheet)!;
    const rowId = sh.rowOrder[row];
    const columnId = sh.columnOrder[column];
    const page = await this.stagedPage(
      blockAddress(sheet, rowId, columnId),
      this.head,
      local,
      timing,
    );
    return page.dependencies[key(rowId, columnId)] as AST | null | undefined;
  }
  async cell(
    sheet: string,
    row: number,
    column: number,
    timing?: PageReadTiming,
  ): Promise<CellRecord | undefined> {
    return this.stagedCell(sheet, row, column, this.head, this.metadata, undefined, timing);
  }
  private async stagedCell(
    sheet: string,
    row: number,
    column: number,
    head: Head,
    metadata: Metadata,
    local?: StagedReadPage,
    timing?: PageReadTiming,
  ): Promise<CellRecord | undefined> {
    this.check();
    const sh = metadata.snapshot.sheets.find((s) => s.id === sheet);
    if (
      !sh ||
      row < 0 ||
      column < 0 ||
      row >= sh.rowOrder.length ||
      column >= sh.columnOrder.length
    )
      return { rowId: 0, columnId: 0, input: { type: 'error', code: '#REF!' } };
    const address = blockAddress(sheet, sh.rowOrder[row], sh.columnOrder[column]);
    const page = await this.stagedPage(address, head, local, timing);
    return page.cell((sh.rowOrder[row] % 64) * 32 + (sh.columnOrder[column] % 32));
  }
  private async stagedPage(
    address: string,
    head: Head,
    local?: StagedReadPage,
    timing?: PageReadTiming,
  ) {
    let page = local?.address === address ? local.page : undefined;
    if (page && timing) timing.cacheHits++;
    if (!page) {
      page = await this.block(address, head, timing);
      if (local && !local.pinned) {
        local.address = page.bytes <= CONDITIONAL_READ_PAGE_BUDGET ? address : undefined;
        local.page = page.bytes <= CONDITIONAL_READ_PAGE_BUDGET ? page : undefined;
      }
    }
    return page;
  }
  private projectedCalculation(
    active: StagedReadPage,
    minimumScratchBytes: number,
    timing?: PageReadTiming,
  ) {
    const { head, metadata } = this;
    return this.calculator.readSession(minimumScratchBytes, () => this.check(), {
      read: (id, row, column) => this.stagedCell(id, row, column, head, metadata, active, timing),
      persistedAST: (id, row, column) => this.formulaAST(id, row, column, active, timing),
    });
  }
  private validationReader(
    head: Head,
    metadata: Metadata,
    sheetId: string,
    signal?: AbortSignal,
    instant?: number,
  ) {
    const calculator = new AsyncCalculation(
      (id, row, column) => this.stagedCell(id, row, column, head, metadata),
      (name) =>
        metadata.snapshot.sheets.find(
          (candidate) => candidate.name.toLowerCase() === name.toLowerCase(),
        )?.id,
      this.calculator.cacheBudget,
      undefined,
      () => metadata.snapshot.dateSystem,
      () => this.check(),
      instant === undefined ? undefined : () => instant,
      nameBinder(metadata),
    );
    return calculator.validationSession(signal).forSheet(sheetId);
  }
  /** Internal bridge; caller must keep head and metadata immutable until validation returns. */
  private async validateStagedCells(
    head: Head,
    metadata: Metadata,
    sheetId: string,
    rules: readonly ValidationEntry[],
    positions: readonly { row: number; column: number }[],
    signal?: AbortSignal,
    warning?: ValidationWarningHooks,
    instant?: number,
    coverage?: ValidationCoverage,
  ) {
    this.check();
    signal?.throwIfAborted();
    const sheet = metadata.snapshot.sheets.find((candidate) => candidate.id === sheetId);
    assert(sheet, 'INVALID_ARGUMENT', 'Unknown validation sheet');
    const reader = this.validationReader(head, metadata, sheetId, signal, instant);
    const report = await checkStagedValidation(
      rules,
      positions,
      reader.read,
      signal,
      reader.evaluateFormula,
      {
        rows: sheet.rowOrder.length,
        columns: sheet.columnOrder.length,
        names: !!metadata.namedRanges,
      },
      warning,
      coverage,
    );
    this.check();
    signal?.throwIfAborted();
    return report;
  }
  private existingValidationWarning(
    sheet: SheetSnapshot,
    signal: AbortSignal | undefined,
    instant: number,
  ) {
    const committedHead = this.head;
    const committedMetadata = this.metadata;
    const collections = committedMetadata.validation;
    if (!collections || !Object.hasOwn(collections, sheet.id)) return;
    const before = committedMetadata.snapshot.sheets.find(({ id }) => id === sheet.id);
    if (!before) return;
    const entries = new Map(collections[sheet.id].map((entry) => [entry.id, entry]));
    const unchangedRules = new Map<string, boolean>();
    let reader: ReturnType<Engine['validationReader']> | undefined;
    let remainingText = 1_000_000;
    return async ({ position, entry, value }: ValidationWarningCandidate) => {
      const prior = entries.get(entry.id);
      if (!prior) return false;
      let unchanged = unchangedRules.get(entry.id);
      if (unchanged === undefined) {
        unchanged = JSON.stringify(prior.rule) === JSON.stringify(entry.rule);
        unchangedRules.set(entry.id, unchanged);
      }
      if (!unchanged) return false;
      const row =
        sheet.rowOrder === before.rowOrder
          ? position.row
          : this.axis(before.rowOrder).get(sheet.rowOrder[position.row]);
      const column =
        sheet.columnOrder === before.columnOrder
          ? position.column
          : this.axis(before.columnOrder).get(sheet.columnOrder[position.column]);
      const { range, rule } = prior;
      if (
        row === undefined ||
        column === undefined ||
        row < range.startRow ||
        row >= range.endRow ||
        column < range.startColumn ||
        column >= range.endColumn
      )
        return false;
      if (typeof value === 'string') {
        if (value.length > remainingText) return false;
        remainingText -= value.length;
      }
      reader ??= this.validationReader(committedHead, committedMetadata, sheet.id, signal, instant);
      const previous = await reader.read(row, column);
      if (value && typeof value === 'object')
        return previous !== null && typeof previous === 'object' && value.error === previous.error;
      if (!Object.is(previous, value)) return false;
      if (rule.kind !== 'formula' || value === null || value === '') return true;
      const result = await reader.evaluateFormula({
        expression: rule.expression,
        rowOffset: row - range.startRow,
        columnOffset: column - range.startColumn,
      });
      return (
        result !== true && !(result && typeof result === 'object' && result.error === '#LIMIT!')
      );
    };
  }
  /** Check explicit ranges, or omit them to cover formula dependents across the worksheet. */
  private async validateStagedRanges(
    head: Head,
    metadata: Metadata,
    sheetId: string,
    rules: readonly ValidationEntry[],
    ranges: readonly Rect[] | undefined,
    signal?: AbortSignal,
    review?: ValidationReview,
  ) {
    this.check();
    const sheet = metadata.snapshot.sheets.find((candidate) => candidate.id === sheetId);
    assert(sheet, 'INVALID_ARGUMENT', 'Unknown validation sheet');
    const selected = await validationCandidates(
      rules,
      ranges,
      {
        rows: sheet.rowOrder.length,
        columns: sheet.columnOrder.length,
        names: !!metadata.namedRanges,
      },
      signal,
    );
    this.check();
    const masks = review?.masks;
    const warning: ValidationWarningHooks | undefined = masks && {
      isExisting: this.existingValidationWarning(sheet, signal, review.instant),
      mark(index) {
        let mask = masks.get(sheetId);
        if (!mask) {
          mask = new Uint8Array(Math.ceil(selected.coverage.pairCount / 8));
          masks.set(sheetId, mask);
        }
        mask[index >> 3] |= 1 << (index & 7);
      },
    };
    return this.validateStagedCells(
      head,
      metadata,
      sheetId,
      selected.rules,
      selected.positions,
      signal,
      warning,
      review?.instant,
      selected.coverage,
    );
  }
  private async checkWorkbookValidation(
    head: Head,
    metadata: Metadata,
    signal: AbortSignal,
    masks?: WarningMasks,
  ) {
    const review: ValidationWarningDetails = {
      revision: this.head.revision,
      warnings: 0,
      details: [],
      truncated: false,
    };
    const context: ValidationReview = { instant: Date.now(), masks };
    for (const [sheetId, rules] of Object.entries(metadata.validation ?? {})) {
      if (!rules.length) continue;
      // A cell outside the rule rectangles can still affect a formula inside them.
      const report = await this.validateStagedRanges(
        head,
        metadata,
        sheetId,
        rules,
        undefined,
        signal,
        context,
      );
      if (report.rejected)
        throw new OpenSheetError('VALIDATION_REJECTED', 'Staged values violate data validation', {
          sheetId,
          ...report,
        });
      review.warnings += report.warnings;
      for (const { row, column, ruleId } of report.details.slice(0, 32 - review.details.length))
        review.details.push({ sheetId, row, column, ruleId });
    }
    review.truncated = review.warnings > review.details.length;
    return review;
  }
  /** Internal bridge; caller owns an immutable head and metadata until completion. */
  private async conditionalStagedViewport(
    head: Head,
    metadata: Metadata,
    sheetId: string,
    rules: readonly ConditionalRule[],
    positions: readonly { row: number; column: number }[],
    signal?: AbortSignal,
    planned?: ConditionalCoverage,
  ): Promise<CellStyle[]> {
    this.check();
    signal?.throwIfAborted();
    const sheet = metadata.snapshot.sheets.find((candidate) => candidate.id === sheetId);
    assert(sheet, 'INVALID_ARGUMENT', 'Unknown conditional formatting sheet');
    // A viewport plan comes from the validated, immutable worksheet metadata.
    const checked = planned
      ? rules
      : validateConditionalRules(
          rules,
          sheet.rowOrder.length,
          sheet.columnOrder.length,
          !!metadata.namedRanges,
        );
    assert(
      Array.isArray(positions) && positions.length <= 10_000,
      'LIMIT_EXCEEDED',
      'Conditional formatting viewport exceeds work budget',
    );
    const snapshot = positions.map(({ row, column }) => {
      assert(
        Number.isInteger(row) &&
          row >= 0 &&
          row < sheet.rowOrder.length &&
          Number.isInteger(column) &&
          column >= 0 &&
          column < sheet.columnOrder.length,
        'INVALID_ARGUMENT',
        'Conditional formatting cell is outside the sheet',
      );
      return { row, column };
    });
    const coverage = planned ?? planConditionalCoverage(checked, snapshot);
    let current: { row: number; column: number; cell: CellRecord | undefined } | undefined;
    // Retain only scalar inputs already read for this bounded viewport. Formula
    // cells are deliberately excluded: cycle errors depend on traversal context.
    const scalarMemo = coverage.usesFormulas
      ? new Map<number, CellRecord | undefined>()
      : undefined;
    let reuseScalars = false;
    const calculator = new AsyncCalculation(
      (id, row, column) => {
        if (id === sheetId && current?.row === row && current.column === column)
          return Promise.resolve(current.cell);
        const address = row * LIMITS.columns + column;
        if (id === sheetId && reuseScalars && scalarMemo?.has(address))
          return Promise.resolve(scalarMemo.get(address));
        return this.stagedCell(id, row, column, head, metadata);
      },
      (name) =>
        metadata.snapshot.sheets.find(
          (candidate) => candidate.name.toLowerCase() === name.toLowerCase(),
        )?.id,
      this.calculator.cacheBudget,
      undefined,
      () => metadata.snapshot.dateSystem,
      () => this.check(),
      undefined,
      nameBinder(metadata),
    );
    const reader = calculator.validationSession(signal).forSheet(sheetId);
    const cells: Array<{ row: number; column: number; value: CellValue; base: CellStyle }> = [];
    const viewportPage: StagedReadPage = {};
    let valueText = 0;
    for (const { row, column } of snapshot) {
      this.check();
      signal?.throwIfAborted();
      const cell = await abortable(
        this.stagedCell(sheetId, row, column, head, metadata, viewportPage),
        signal,
      );
      current = { row, column, cell };
      let value: CellValue;
      try {
        value = await abortable(reader.read(row, column), signal);
      } finally {
        current = undefined;
      }
      signal?.throwIfAborted();
      assert(
        !(value && typeof value === 'object' && value.error === '#LIMIT!'),
        'LIMIT_EXCEEDED',
        'Conditional formatting calculation exceeded its work budget',
      );
      if (typeof value === 'string') {
        valueText += value.length;
        assert(
          valueText <= 10_000_000,
          'LIMIT_EXCEEDED',
          'Conditional formatting viewport exceeds text work budget',
        );
      }
      if (scalarMemo && (!cell || cell.input.type !== 'formula'))
        scalarMemo.set(
          row * LIMITS.columns + column,
          cell ? { rowId: cell.rowId, columnId: cell.columnId, input: cell.input } : undefined,
        );
      cells.push({
        row,
        column,
        value,
        base: cell?.styleId ? (metadata.snapshot.styles[cell.styleId] ?? {}) : {},
      });
    }
    reuseScalars = true;
    const result = await conditionalViewportWithFormulas(
      checked,
      cells,
      reader.evaluateFormula,
      signal,
      !!metadata.namedRanges,
      coverage,
    );
    this.check();
    signal?.throwIfAborted();
    return result;
  }
  /** Find the next occupied-region boundary using stored inputs, not calculated display values. */
  async navigateData(
    sheetId: string,
    row: number,
    column: number,
    axis: 'row' | 'column',
    direction: -1 | 1,
  ) {
    validateNavigationArguments(sheetId, row, column, axis, direction);
    const sh = this.metadata.snapshot.sheets.find((s) => s.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Unknown sheet');
    assert(
      row < sh.rowOrder.length && column < sh.columnOrder.length,
      'INVALID_ARGUMENT',
      'Invalid navigation position',
    );
    const head = this.head,
      revision = head.revision;
    const vertical = axis === 'row',
      start = vertical ? row : column;
    const order = vertical ? sh.rowOrder : sh.columnOrder;
    const axisMeta = vertical ? sh.rows : sh.columns;
    const filtered = vertical
      ? new Set(
          Object.hasOwn(this.metadata.filtered, sheetId) ? this.metadata.filtered[sheetId] : [],
        )
      : undefined;
    const intervals = sh.merges
      .filter((m) =>
        vertical
          ? column >= m.startColumn && column < m.endColumn
          : row >= m.startRow && row < m.endRow,
      )
      .map((m) => ({
        start: vertical ? m.startRow : m.startColumn,
        end: vertical ? m.endRow : m.endColumn,
        row: m.startRow,
        column: m.startColumn,
      }))
      .sort((a, b) => a.start - b.start);
    const mergeAt = (index: number) => {
      let lo = 0,
        hi = intervals.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (intervals[mid].start <= index) lo = mid + 1;
        else hi = mid;
      }
      const merge = intervals[lo - 1];
      return merge && index < merge.end ? merge : undefined;
    };
    const visible = (index: number) =>
      !filtered?.has(index) &&
      !axisMeta[order[index]]?.hidden &&
      axisMeta[order[index]]?.size !== 0;
    let pageRow = -1,
      pageColumn = -1,
      address = '',
      present = false,
      lowRows = 0,
      highRows = 0,
      columns = 0,
      cachedPage: ColumnPage | undefined;
    const occupied = (index: number): boolean | Promise<boolean> => {
      const merge = mergeAt(index),
        r = merge?.row ?? (vertical ? index : row),
        c = merge?.column ?? (vertical ? column : index);
      const rowId = sh.rowOrder[r],
        columnId = sh.columnOrder[c],
        blockRow = Math.floor(rowId / BLOCK_ROWS),
        blockColumn = Math.floor(columnId / BLOCK_COLUMNS);
      if (blockRow !== pageRow || blockColumn !== pageColumn) {
        pageRow = blockRow;
        pageColumn = blockColumn;
        address = blockAddress(sheetId, rowId, columnId);
        const pointer = head.blocks[address];
        const mask = pointer?.rowMask;
        present = !!pointer;
        cachedPage = undefined;
        // Legacy pages may lack these masks. Fall back to checking their data.
        lowRows = mask === undefined ? -1 : Number.parseInt(mask.slice(-8), 16);
        highRows = mask === undefined ? -1 : Number.parseInt(mask.slice(0, -8) || '0', 16);
        columns = pointer?.columnMask ?? -1;
      }
      const rowOffset = rowId % BLOCK_ROWS,
        columnOffset = columnId % BLOCK_COLUMNS;
      const rows = rowOffset < 32 ? lowRows : highRows;
      if (!present || !(rows & (1 << rowOffset % 32)) || !(columns & (1 << columnOffset)))
        return false;
      const offset = rowOffset * BLOCK_COLUMNS + columnOffset;
      if (cachedPage) return (cachedPage.cell(offset)?.input.type ?? 'blank') !== 'blank';
      return this.block(address, head).then((page) => {
        cachedPage = page;
        return (page.cell(offset)?.input.type ?? 'blank') !== 'blank';
      });
    };
    const first = occupied(start),
      initial = typeof first === 'boolean' ? first : await first,
      startMerge = mergeAt(start);
    this.check();
    let index = startMerge
      ? direction > 0
        ? startMerge.end
        : startMerge.start - 1
      : start + direction;
    let last = start,
      phase: 'first' | 'occupied' | 'search' = 'first',
      checked = 0;
    while (index >= 0 && index < order.length) {
      this.check();
      if (++checked % 1024 === 0) {
        await yieldToTask();
        this.check();
      }
      if (!visible(index)) {
        index += direction;
        continue;
      }
      const current = occupied(index);
      const filled = typeof current === 'boolean' ? current : await current;
      this.check();
      if (phase === 'first') phase = initial && filled ? 'occupied' : 'search';
      if (phase === 'occupied' && !filled) break;
      last = index;
      if (phase === 'search' && filled) break;
      index += direction;
    }
    return { revision, row: vertical ? last : row, column: vertical ? column : last };
  }
  private async visitRangeCells(
    sheetId: string,
    range: Rect,
    values: boolean,
    render: boolean,
    visit: RangeCellVisitor,
    timing?: ReadTiming,
    expectedRevision?: number,
    omitPlainDisplay = false,
  ) {
    assert(
      expectedRevision === undefined || expectedRevision === this.head.revision,
      'REVISION_CONFLICT',
      'Workbook changed before range read',
    );
    const sh = this.metadata.snapshot.sheets.find((s) => s.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Unknown sheet');
    checkBounds(sh, range);
    assert(
      (range.endRow - range.startRow) * (range.endColumn - range.startColumn) <= 16384,
      'LIMIT_EXCEEDED',
      'Read ranges in batches of at most 16384 cells',
    );
    // Viewport replies omit empty slots. Check stable IDs before treating a
    // logical tile as one physical page, since axis edits can split a tile.
    if (
      omitPlainDisplay &&
      range.endRow - range.startRow <= BLOCK_ROWS &&
      range.endColumn - range.startColumn <= BLOCK_COLUMNS &&
      !this.head.blocks[
        blockAddress(sheetId, sh.rowOrder[range.startRow], sh.columnOrder[range.startColumn])
      ] &&
      insideAxisBlock(sh.rowOrder, range.startRow, range.endRow, BLOCK_ROWS) &&
      insideAxisBlock(sh.columnOrder, range.startColumn, range.endColumn, BLOCK_COLUMNS)
    ) {
      this.check();
      if (timing) timing.absentPages++;
      return;
    }
    const recentPages =
      range.endRow - range.startRow > 1 && range.endColumn - range.startColumn > 1
        ? new ByteCache<ColumnPage>(RANGE_READ_PAGE_BUDGET)
        : undefined;
    const active: StagedReadPage = { pinned: true };
    let missingViewportPages: Set<string> | undefined;
    let calculate: ReturnType<AsyncCalculation['readSession']> | undefined;
    let formula: ReadTiming['formula'];
    let visited = 0;
    let nextYield = 1024;
    for (let row = range.startRow; row < range.endRow; row++)
      for (let column = range.startColumn; column < range.endColumn; column++) {
        this.check();
        if (++visited >= nextYield) {
          nextYield += 1024;
          await yieldToTask();
          this.check();
        }
        const rowId = sh.rowOrder[row],
          columnId = sh.columnOrder[column],
          address = blockAddress(sheetId, rowId, columnId);
        if (address !== active.address) {
          if (omitPlainDisplay && !this.head.blocks[address]) {
            if (timing) {
              missingViewportPages ??= new Set();
              if (!missingViewportPages.has(address)) {
                missingViewportPages.add(address);
                timing.absentPages++;
              }
            }
            // Leave the last populated page pinned. A logical row can cross a
            // missing physical page and then return to that same stored page.
            const firstColumnId = columnId - (columnId % BLOCK_COLUMNS);
            const endColumnId = firstColumnId + BLOCK_COLUMNS;
            while (column + 1 < range.endColumn) {
              const nextColumnId = sh.columnOrder[column + 1];
              if (nextColumnId < firstColumnId || nextColumnId >= endColumnId) break;
              column++;
              visited++;
            }
            continue;
          }
          active.page = recentPages?.get(address);
          if (!active.page) {
            active.page = await this.block(address, this.head, timing);
            if (active.page.bytes <= RANGE_READ_PAGE_BUDGET)
              recentPages?.set(address, active.page, active.page.bytes);
          }
          active.address = address;
        }
        const cell = active.page!.cell((rowId % 64) * 32 + (columnId % 32));
        let value: CellValue | undefined;
        let text: string | undefined;
        if (values) {
          const format = render
            ? (cell?.numberFormat ??
              this.metadata.snapshot.styles[cell?.styleId ?? '']?.numberFormat)
            : undefined;
          // The viewport cache can derive plain values and displays from immutable input.
          if (
            omitPlainDisplay &&
            !format &&
            cell?.input.type !== 'formula' &&
            cell?.input.type !== 'error'
          ) {
            visit(row, column, rowId, columnId, cell, undefined, undefined);
            continue;
          }
          if (cell?.input.type === 'formula') {
            if (!calculate) {
              if (timing)
                formula = timing.formula ??= { cells: 0, elapsedMs: 0, pages: pageReadTiming() };
              const pages = formula?.pages;
              calculate = this.projectedCalculation(active, 16 * 1024, pages);
            }
            const started = formula ? performance.now() : 0;
            value = await calculate(sheetId, row, column);
            if (formula) {
              formula.cells++;
              formula.elapsedMs += performance.now() - started;
            }
          } else value = cell ? scalarValue(cell.input) : null;
          if (render)
            text =
              value &&
              typeof value === 'object' &&
              cell?.cached &&
              this.head.revision === this.metadata.importRevision
                ? formatValue(
                    scalarValue(cell.cached),
                    cell.numberFormat,
                    this.metadata.snapshot.dateSystem,
                  ) + ' †'
                : formatValue(value, format, this.metadata.snapshot.dateSystem);
        }
        visit(row, column, rowId, columnId, cell, value, text);
      }
    this.check();
  }
  async read(
    sheetId: string,
    range: Rect,
    values = true,
    render = true,
    timing?: ReadTiming,
    expectedRevision?: number,
    omitPlainDisplay = false,
  ) {
    const cells: Record<string, CellRecord> = {},
      calculated: Record<string, CellValue> = {},
      display: Record<string, string> = {};
    const atImportRevision = this.head.revision === this.metadata.importRevision;
    await this.visitRangeCells(
      sheetId,
      range,
      values,
      render,
      (_row, _column, rowId, columnId, cell, value, text) => {
        const k = key(rowId, columnId);
        if (cell) {
          if (!atImportRevision && cell.cached) {
            cells[k] = { ...cell };
            delete cells[k].cached;
          } else cells[k] = cell;
        }
        if (value !== undefined) calculated[k] = value;
        if (text !== undefined) display[k] = text;
      },
      timing,
      expectedRevision,
      omitPlainDisplay,
    );
    return { sheetId, range, cells, calculated, display, revision: this.head.revision };
  }
  async readCells(sheetId: string, range: Rect, fields: import('./workbook.js').CellField[]) {
    const render = fields.includes('display');
    const cells: import('./workbook.js').CellData[] = [];
    await this.visitRangeCells(
      sheetId,
      range,
      render || fields.includes('value'),
      render,
      (row, column, _rowId, _columnId, cell, value, text) => {
        cells.push(this.selectCell(row, column, cell, fields, value, text));
      },
    );
    return { revision: this.head.revision, sheetId, range, cells };
  }
  private selectCell(
    row: number,
    column: number,
    cell: CellRecord | undefined,
    fields: import('./workbook.js').CellField[],
    value?: CellValue,
    display?: string,
  ) {
    const output: import('./workbook.js').CellData = { row, column };
    for (const field of fields) {
      if (field === 'input') output.input = cell?.input ?? { type: 'blank' };
      else if (field === 'value') output.value = value ?? null;
      else if (field === 'display') output.display = display ?? '';
      else if (field === 'style')
        output.style = cell?.styleId ? this.metadata.snapshot.styles[cell.styleId] : {};
      else if (field === 'numberFormat')
        output.numberFormat =
          cell?.numberFormat ?? this.metadata.snapshot.styles[cell?.styleId ?? '']?.numberFormat;
      else if (field === 'note') output.note = cell?.note;
      else if (field === 'link') output.link = cell?.link;
    }
    return output;
  }
  private scanRangePages(sheet: SheetSnapshot, range: Rect, head = this.head) {
    const cached = head === this.head ? this.scanScope.get(head) : undefined;
    if (cached?.sheetId === sheet.id && sameScanRange(cached.range, range)) return cached;
    const rows = scanPageBands(sheet.rowOrder, range.startRow, range.endRow, BLOCK_ROWS);
    const columns = scanPageBands(
      sheet.columnOrder,
      range.startColumn,
      range.endColumn,
      BLOCK_COLUMNS,
    );
    const scope = {
      sheetId: sheet.id,
      range,
      rows,
      columns,
      addresses: smallScanDirectory(sheet.id, rows, columns, head.blocks),
    };
    // Staged axes and page pointers can change between commands at the same head.
    if (head === this.head) this.scanScope.set(head, scope);
    return scope;
  }
  private smallRangePages(sheet: SheetSnapshot, range: Rect, head: Head) {
    // Contiguous identities need at least this many bands, even before edits fragment them.
    const minimumRows = Math.ceil((range.endRow - range.startRow) / BLOCK_ROWS);
    const minimumColumns = Math.ceil((range.endColumn - range.startColumn) / BLOCK_COLUMNS);
    if (minimumRows * minimumColumns <= SMALL_SCAN_DIRECTORY_LIMIT)
      return this.scanRangePages(sheet, range, head);
  }
  private async nextScopedScanPage(
    revision: number,
    scope: ReturnType<Engine['scanRangePages']>,
    after?: string,
  ) {
    if (scope.addresses) return scope.addresses[after ? scope.addresses.indexOf(after) + 1 : 0];
    const batch = 64;
    for (;;) {
      const candidates = this.exportIndex(revision, after, batch, scope.sheetId);
      const match = candidates.find((address) => {
        const [, row, column] = address.split('/');
        return scope.rows.has(Number(row)) && scope.columns.has(Number(column));
      });
      if (match || candidates.length < batch) return match;
      after = candidates[batch - 1];
      await yieldToTask();
      this.check();
    }
  }
  async scanCells(
    sheetId: string,
    options: {
      cursor?: import('./workbook.js').CellCursor;
      limit?: number;
      fields?: import('./workbook.js').CellField[];
      range?: Rect;
    },
  ) {
    const sh = this.metadata.snapshot.sheets.find((s) => s.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Unknown sheet');
    // Durable metadata distinguishes stored workbooks even when their public IDs match.
    const { revision, meta: metadataId } = this.head;
    const limit = options.limit ?? 1024,
      fields = options.fields ?? ['input'];
    assert(
      Number.isInteger(limit) && limit > 0 && limit <= 2048,
      'INVALID_ARGUMENT',
      'Cell page limit must be 1..2048',
    );
    const cursor = options.cursor;
    if (cursor)
      assert(
        cursor.revision === revision &&
          cursor.metadataId === metadataId &&
          cursor.sheetId === sheetId,
        'REVISION_CONFLICT',
        'Cell cursor expired',
      );
    if (cursor)
      assert(
        Number.isInteger(cursor.offset) &&
          cursor.offset >= 0 &&
          typeof cursor.address === 'string' &&
          cursor.address.startsWith(`${sheetId}/`) &&
          !!this.head.blocks[cursor.address],
        'INVALID_ARGUMENT',
        'Invalid cell cursor',
      );
    const requested = validateScanRange(options.range);
    const bound = validateScanRange(cursor?.range);
    if (cursor && requested)
      assert(
        sameScanRange(requested, bound),
        'REVISION_CONFLICT',
        'Cell cursor is for a different range',
      );
    const range = cursor ? bound : requested;
    if (range) checkBounds(sh, range);
    const scope = range ? this.scanRangePages(sh, range) : undefined;
    if (cursor && scope) {
      const [, row, column] = cursor.address.split('/');
      assert(
        scope.rows.has(Number(row)) && scope.columns.has(Number(column)),
        'INVALID_ARGUMENT',
        'Cell cursor points outside the scan range',
      );
    }
    const address =
      cursor?.address ??
      (scope
        ? await this.nextScopedScanPage(revision, scope)
        : this.exportIndex(revision, undefined, 1, sheetId)[0]);
    this.check();
    if (!address) return { revision, cells: [] };
    const recordId = this.head.blocks[address].id;
    const page = await this.block(address);
    this.check();
    const decodedBytes = page.bytes;
    const source = page.scanOffsets();
    if (page.bytes !== decodedBytes) this.cache.set(recordId, page, page.bytes);
    const start = cursor?.offset ?? 0;
    assert(start <= source.length, 'INVALID_ARGUMENT', 'Invalid cell cursor offset');
    const cells: import('./workbook.js').CellData[] = [];
    const active: StagedReadPage = { pinned: true, address, page };
    let calculate: ReturnType<AsyncCalculation['readSession']> | undefined;
    const wantDisplay = fields.includes('display');
    const wantValue = wantDisplay || fields.includes('value');
    let textUnits = 0;
    let textAtLastYield = 0;
    let offset = start;
    const rows = this.axis(sh.rowOrder),
      columns = this.axis(sh.columnOrder);
    for (; offset < source.length && cells.length < limit; offset++) {
      this.check();
      const slot = source[offset];
      const row = rows.get(page.row * BLOCK_ROWS + Math.floor(slot / BLOCK_COLUMNS))!,
        column = columns.get(page.column * BLOCK_COLUMNS + (slot % BLOCK_COLUMNS))!;
      if (
        range &&
        (row < range.startRow ||
          row >= range.endRow ||
          column < range.startColumn ||
          column >= range.endColumn)
      )
        continue;
      const cell = page.cell(slot)!;
      let value: CellValue | undefined;
      if (wantValue) {
        if (cell.input.type === 'formula') {
          calculate ??= this.projectedCalculation(active, 0);
          value = await calculate(sheetId, row, column);
        } else value = scalarValue(cell.input);
      }
      let display: string | undefined;
      if (wantDisplay) {
        const cached =
          value && typeof value === 'object' && this.head.revision === this.metadata.importRevision
            ? cell.cached
            : undefined;
        display =
          formatValue(
            cached ? scalarValue(cached) : (value ?? null),
            cell.numberFormat ?? this.metadata.snapshot.styles[cell.styleId ?? '']?.numberFormat,
            this.metadata.snapshot.dateSystem,
          ) + (cached ? ' †' : '');
      }
      const output = this.selectCell(row, column, cell, fields, value, display);
      const units = scanCellTextUnits(output);
      if (textUnits + units > SCAN_TEXT_LIMIT) {
        assert(cells.length > 0, 'LIMIT_EXCEEDED', 'Cell text exceeds the scan output budget');
        // Revisit the first record that did not fit when the caller resumes.
        break;
      }
      cells.push(output);
      textUnits += units;
      if (cells.length % 1024 === 0 || textUnits - textAtLastYield >= 256 * 1024) {
        textAtLastYield = textUnits;
        await yieldToTask();
      }
    }
    this.check();
    const nextAddress =
      offset < source.length
        ? address
        : scope
          ? await this.nextScopedScanPage(revision, scope, address)
          : this.exportIndex(revision, address, 1, sheetId)[0];
    this.check();
    return {
      revision,
      cells,
      ...(nextAddress
        ? {
            cursor: {
              revision,
              metadataId,
              sheetId,
              address: nextAddress,
              offset: nextAddress === address ? offset : 0,
              ...(range ? { range } : {}),
            },
          }
        : {}),
    };
  }
  private async storeBlock(
    address: string,
    cells: Record<string, CellRecord>,
    head: Head,
    metadata: Metadata,
    warmCache = true,
  ) {
    const sheetId = address.split('/')[0],
      sh = metadata.snapshot.sheets.find((s) => s.id === sheetId)!;
    let index = this.indices.get(sh);
    if (!index) {
      index = {
        rows: this.axis(sh.rowOrder),
        cols: this.axis(sh.columnOrder),
      };
      this.indices.set(sh, index);
    }
    const { rows, cols } = index;
    this.changed.add(address);
    const previous = head.blocks[address];
    const discardPrevious = async () => {
      if (previous && this.allocated.has(previous.id)) {
        await this.db.write('records', [], [previous.id]);
        this.usedBytes -= this.sizes.get(previous.id) ?? 0;
        this.sizes.delete(previous.id);
        this.cache.delete(previous.id);
        this.allocated.delete(previous.id);
      }
    };
    const formulas = new Set<string>();
    const styles = new Set<string>();
    const visit = (node: AST) => {
      if (node.kind === 'ref') formulas.add(node.sheet ?? sh.name);
      else if (node.kind === 'name' && node.sheet !== undefined) formulas.add(node.sheet);
      else if (node.kind === 'range') {
        formulas.add(node.start.sheet ?? sh.name);
        formulas.add(node.end.sheet ?? sh.name);
      } else if (node.kind === 'unary') visit(node.value);
      else if (node.kind === 'binary') {
        visit(node.left);
        visit(node.right);
      } else if (node.kind === 'call') node.args.forEach(visit);
    };
    let retained = 0,
      rowLow = 0,
      rowHigh = 0,
      columnMask = 0,
      count = 0,
      endRow = 1,
      endColumn = 1;
    for (const [k, c] of Object.entries(cells)) {
      if (
        c.input.type === 'blank' &&
        c.styleId === undefined &&
        c.numberFormat === undefined &&
        c.link === undefined &&
        c.note === undefined
      ) {
        delete cells[k];
        continue;
      }
      retained++;
      const rowBit = c.rowId % 64;
      if (rowBit < 32) rowLow |= 1 << rowBit;
      else rowHigh |= 1 << (rowBit - 32);
      columnMask |= 1 << c.columnId % 32;
      if (c.styleId !== undefined) styles.add(c.styleId);
      if (c.input.type !== 'blank') count++;
      endRow = Math.max(endRow, rows.get(c.rowId)! + 1);
      endColumn = Math.max(endColumn, cols.get(c.columnId)! + 1);
      if (c.input.type === 'formula') {
        try {
          visit((metadata.namedRanges ? parseNamedFormula : parseFormula)(c.input.expression));
        } catch {
          formulas.add('*');
        }
      }
    }
    if (!retained) {
      delete head.blocks[address];
      await discardPrevious();
      return;
    }
    const encoded = encodeBlock(cells, [], [], {});
    const id = await this.allocate(encoded, head.budget);
    this.compressionQueue.add(id);
    const low = (rowLow >>> 0).toString(16);
    head.blocks[address] = {
      id,
      bytes: this.sizes.get(id)!,
      count,
      endRow,
      endColumn,
      rowMask: rowHigh ? (rowHigh >>> 0).toString(16) + low.padStart(8, '0') : low,
      columnMask: columnMask >>> 0,
      ...(formulas.size ? { formulas: [...formulas] } : {}),
      ...(styles.size ? { styles: [...styles] } : {}),
    };
    if (warmCache) {
      const page = decodeBlock(encoded);
      this.cache.set(id, page, page.bytes);
    }
    await discardPrevious();
  }
  async replace(snapshot: WorkbookSnapshot, budget = this.head.budget) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    this.cancelled = false;
    this.allocations = [];
    this.changed.clear();
    this.allocated.clear();
    // Validate metadata separately; each cell is validated by the importer in bounded batches.
    const metadata: Metadata = {
      importRevision: snapshot.revision,
      snapshot: validateSnapshot({
        ...snapshot,
        sheets: snapshot.sheets.map((s) => ({ ...s, cells: {} })),
      }),
      filtered: {},
    };
    const next: Head = {
      meta: '',
      blocks: {},
      revision: snapshot.revision,
      past: [],
      future: [],
      historyBytes: 0,
      budget,
    };
    const old = await this.liveIds();
    for (const address of Object.keys(this.head.blocks)) this.changed.add(address);
    try {
      for (const sh of snapshot.sheets) {
        const rows = new Map(sh.rowOrder.map((id, i) => [id, i])),
          cols = new Map(sh.columnOrder.map((id, i) => [id, i]));
        const grouped = new Map<string, Record<string, CellRecord>>();
        // Snapshot import is an explicit full-memory compatibility boundary; generation uses generate().
        for (const [k, c] of Object.entries(sh.cells)) {
          const r = rows.get(c.rowId),
            col = cols.get(c.columnId);
          assert(
            r !== undefined && col !== undefined && k === key(c.rowId, c.columnId),
            'INVALID_ARGUMENT',
            'Invalid cell identity',
          );
          const a = blockAddress(sh.id, c.rowId, c.columnId);
          if (!grouped.has(a)) grouped.set(a, {});
          grouped.get(a)![k] = c;
        }
        let n = 0;
        for (const [address, cells] of grouped) {
          validateSnapshot({
            ...metadata.snapshot,
            sheets: metadata.snapshot.sheets.map((s) => (s.id === sh.id ? { ...s, cells } : s)),
          });
          await this.storeBlock(address, cells, next, metadata);
          this.progress({ phase: 'import', completed: ++n, total: grouped.size });
        }
      }
      await this.filters(next, metadata);
      next.meta = await this.allocate(encodeMetadata(metadata), budget);
      await this.publish(next, metadata);
      await this.cleanup([...old, ...this.allocations]);
      return this.view();
    } catch (error) {
      await this.cleanup(this.allocations);
      throw error;
    }
  }
  async importJSON(input: NativeWorkbookFile | JSONSource, budget = this.head.budget) {
    return this.importStaged({ json: input }, budget);
  }
  /** Internal migration path with an explicit rule-free downgrade guard. */
  async importRuleFreeValidationBackup(input: JSONSource, budget = this.head.budget) {
    assert(
      typeof input === 'string' || input instanceof Blob || input instanceof ReadableStream,
      'INVALID_ARGUMENT',
      'Migration requires a JSON source',
    );
    return this.importStaged({ json: input }, budget, (file) =>
      decodeValidationMetadata(file, false),
    );
  }
  async importMigrationBackup(
    sourceId: string,
    sourceRevision: number,
    backup: Blob,
    upgradeToNamedRanges = false,
  ) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    assert(
      sourceId !== this.id && typeof sourceId === 'string' && backup instanceof Blob,
      'INVALID_ARGUMENT',
      'Migration requires a separate source workbook and a native backup',
    );
    assert(
      typeof upgradeToNamedRanges === 'boolean',
      'INVALID_ARGUMENT',
      'Invalid named-range upgrade option',
    );
    const { sourceHead } = await this.auditHistory(
      sourceId,
      sourceRevision,
      backup,
      upgradeToNamedRanges,
    );
    return this.importStaged(
      { binary: backup, upgradeToNamedRanges },
      this.head.budget,
      undefined,
      sourceHead,
    );
  }
  /** Internal round trip for the experimental validation format. */
  async importVerifiedValidationUpgrade(
    sourceId: string,
    sourceRevision: number,
    backup: Blob,
    candidate: Blob,
    retainRules = false,
  ) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    assert(
      sourceId !== this.id && backup instanceof Blob && candidate instanceof Blob,
      'INVALID_ARGUMENT',
      'Upgrade requires a separate source workbook and two backup files',
    );
    const { sourceHead } = await this.auditHistory(sourceId, sourceRevision, backup);
    this.check();
    const controller = new AbortController();
    this.historyAudit = controller;
    try {
      await verifyValidationUpgrade(backup, candidate, controller.signal, retainRules);
    } finally {
      this.historyAudit = undefined;
    }
    return this.importStaged(
      { json: candidate },
      this.head.budget,
      (file) => decodeValidationMetadata(file, retainRules),
      sourceHead,
    );
  }
  private async importStaged(
    source: ImportSource,
    budget: number,
    convertMetadata?: (input: unknown) => ImportMetadata,
    sourceHead?: SavedHeadCheck,
  ) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    this.check();
    this.allocations = [];
    this.changed.clear();
    this.allocated.clear();
    const old = await this.liveIds();
    this.check();
    for (const address of Object.keys(this.head.blocks)) this.changed.add(address);
    let file: unknown,
      validation: Metadata['validation'],
      conditionalFormats: Metadata['conditionalFormats'],
      namedRanges: Metadata['namedRanges'],
      decodedSnapshot: WorkbookSnapshot | undefined,
      nativeValidationSnapshot = false,
      staged = 0;
    const scratch = `${this.id}/import`;
    let scratchWriteMs = 0;
    const sourceStageStart = performance.now();
    const reader = new AbortController();
    this.importRead = reader;
    const readJSONMetadata = (input: unknown) => {
      if (convertMetadata) ({ file, validation } = convertMetadata(input));
      else if ((input as { schemaVersion?: unknown } | null)?.schemaVersion === 6) {
        ({
          snapshot: decodedSnapshot,
          validation,
          conditionalFormats,
          namedRanges,
        } = decodeNamedRangeMetadata(input));
        file = input;
        nativeValidationSnapshot = true;
      } else
        ({
          file,
          validation,
          conditionalFormats,
          ruleSnapshot: nativeValidationSnapshot,
        } = decodeNativeRuleMetadata(input));
    };
    const stage = async (value: unknown, suffix = '') => {
      this.check();
      const record: [IDBValidKey, unknown] = [
        `${scratch}/${String(staged++).padStart(10, '0')}${suffix}`,
        value,
      ];
      this.stagingBytes += recordBytes(record[0], record[1]);
      assert(
        this.usedBytes + this.stagingBytes <= budget,
        'STORAGE_BUDGET',
        'Import staging exceeds storage budget',
      );
      const writeStart = performance.now();
      await this.db.write('scratch', [record], [], reader.signal);
      scratchWriteMs += performance.now() - writeStart;
      this.progress({ phase: 'import-parse', completed: staged });
    };
    try {
      const input = 'json' in source ? source.json : undefined;
      if ('binary' in source) {
        for await (const item of readBinary(source.binary, {
          signal: reader.signal,
        })) {
          if ('metadata' in item) {
            file = item.metadata;
            decodedSnapshot = item.snapshot;
            validation = item.validation;
            conditionalFormats = item.conditionalFormats;
            namedRanges = item.namedRanges ?? (source.upgradeToNamedRanges ? [] : undefined);
            nativeValidationSnapshot = item.metadata.schemaVersion !== 3;
          } else {
            await stage(item.bytes, `/${item.sheet}/${item.row}/${item.column}`);
          }
        }
      } else if (
        typeof input === 'string' ||
        input instanceof Blob ||
        input instanceof ReadableStream
      ) {
        for await (const item of parseWorkbookJSON(input, { signal: reader.signal })) {
          if ('block' in item) await stage(item);
          else readJSONMetadata(item.metadata);
        }
      } else {
        assert(input && Array.isArray(input.sheets), 'INVALID_ARGUMENT', 'Invalid workbook file');
        readJSONMetadata({ ...input, sheets: input.sheets.map((sh) => ({ ...sh, blocks: [] })) });
        for (let i = 0; i < input.sheets.length; i++)
          for (const block of input.sheets[i].blocks) await stage({ sheet: i, block });
      }
      this.progress({
        phase: 'import-source-stage',
        completed: staged,
        elapsedMs: performance.now() - sourceStageStart,
      });
      this.progress({
        phase: 'import-scratch-write',
        completed: staged,
        elapsedMs: scratchWriteMs,
      });
      this.check();
      assert(file, 'INVALID_ARGUMENT', 'Missing workbook metadata');
      const snapshot = decodedSnapshot ?? decodeFileMetadata(file);
      snapshot.workbookId = this.id;
      // Import is a logical change even if the source revision is older.
      snapshot.revision = this.head.meta ? this.head.revision + 1 : snapshot.revision;
      const metadata: Metadata = {
        snapshot,
        importRevision: snapshot.revision,
        filtered: {},
        ...(validation && { validation }),
        ...(conditionalFormats && { conditionalFormats }),
        ...(namedRanges && { namedRanges }),
      };
      const next: Head = {
        meta: '',
        blocks: {},
        revision: snapshot.revision,
        past: [],
        future: [],
        historyBytes: 0,
        budget,
      };
      const styles = Object.keys(snapshot.styles),
        styleSet = 'binary' in source ? new Set(styles) : undefined,
        rows = snapshot.sheets.map((sh) => new Set(sh.rowOrder)),
        columns = snapshot.sheets.map((sh) => new Set(sh.columnOrder));
      // Filters may immediately read staged pages (including cross-sheet references).
      // Otherwise let the first actual read populate the cache.
      const warmCache = snapshot.sheets.some((sheet) => !!sheet.filter);
      let completed = 0;
      const seen = new Set<string>();
      const times = {
        'import-scratch-read': 0,
        'import-decode': 0,
        'import-pages': 0,
        'import-scratch-delete': 0,
      };
      let previous = performance.now();
      for await (const batch of this.db.scan<
        | Uint8Array
        | {
            sheet: number;
            block: import('./file-codec.js').FileBlock;
          }
      >('scratch', prefixRange(scratch), 16, 1024 * 1024)) {
        const received = performance.now();
        times['import-scratch-read'] += received - previous;
        for (const [id, item] of batch) {
          const decoding = performance.now();
          this.check();
          const binary = item instanceof Uint8Array;
          const [sheet, row, column] = binary
            ? String(id).split('/').slice(-3).map(Number)
            : [item.sheet, item.block.row, item.block.column];
          assert(
            Number.isInteger(sheet) && !!snapshot.sheets[sheet] && binary === 'binary' in source,
            'INVALID_ARGUMENT',
            'Unknown imported sheet',
          );
          const sh = snapshot.sheets[sheet],
            address = `${sh.id}/${row}/${column}`;
          assert(!seen.has(address), 'INVALID_ARGUMENT', 'Duplicate imported block');
          seen.add(address);
          const cells = binary
            ? decodeVerifiedBinaryPage(item, row, column, rows[sheet], columns[sheet], styleSet!)
            : decodeFileCells(item.block, styles, rows[sheet], columns[sheet]);
          const decoded = performance.now();
          times['import-decode'] += decoded - decoding;
          await this.storeBlock(address, cells, next, metadata, warmCache);
          const stored = performance.now();
          times['import-pages'] += stored - decoded;
          await this.db.write('scratch', [], [id]);
          times['import-scratch-delete'] += performance.now() - stored;
          this.stagingBytes -= recordBytes(id, item);
          this.progress({ phase: 'import-store', completed: ++completed, total: staged });
        }
        previous = performance.now();
      }
      times['import-scratch-read'] += performance.now() - previous;
      for (const [phase, elapsedMs] of Object.entries(times))
        this.progress({ phase, elapsedMs, completed, total: staged });
      const review = await this.checkWorkbookValidation(next, metadata, reader.signal);
      if (review.warnings && !nativeValidationSnapshot)
        throw new OpenSheetError(
          'VALIDATION_WARNING',
          'Staged values require validation approval',
          review,
        );
      await this.filters(next, metadata);
      next.meta = await this.allocate(encodeMetadata(metadata), budget);
      await this.publish(next, metadata, undefined, reader.signal, sourceHead);
      await this.cleanup([...old, ...this.allocations]);
      return this.view();
    } catch (error) {
      await this.cleanup(this.allocations);
      throw error;
    } finally {
      this.importRead = undefined;
      try {
        await this.db.write('scratch', [], [prefixRange(scratch)]);
        this.stagingBytes = 0;
      } catch {
        // Keep failed staging charged. Reopen reclaims it before another import
        // can reuse these keys. Preserve the original operation result.
        this.poisoned = true;
      }
    }
  }
  importBinary(input: BinaryImportSource) {
    return this.importStaged({ binary: input }, this.head.budget);
  }
  async generate(count: number, budget: number, sheetName?: string) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    assert(
      Number.isSafeInteger(count) && count > 0 && count <= 10_000_000,
      'INVALID_ARGUMENT',
      'Count exceeds the 100-column dimension boundary',
    );
    this.cancelled = false;
    this.allocations = [];
    this.changed.clear();
    this.allocated.clear();
    const metadata: Metadata =
      sheetName === undefined
        ? structuredClone(this.metadata)
        : {
            snapshot: { ...createSnapshot({ sheets: [{ name: sheetName }] }), workbookId: this.id },
            filtered: {},
          };
    const sh = metadata.snapshot.sheets[0];
    sh.rowOrder = Array.from({ length: Math.ceil(count / 100) }, (_, i) => i);
    sh.columnOrder = Array.from({ length: 100 }, (_, i) => i);
    sh.nextRowId = sh.rowOrder.length;
    sh.nextColumnId = sh.columnOrder.length;
    sh.cells = {};
    sh.rows = {};
    sh.columns = {};
    sh.merges = [];
    sh.freeze = { rows: 0, columns: 0 };
    sh.filter = null;
    delete sh.printSettings;
    metadata.snapshot.sheets = [sh];
    metadata.snapshot.sheetOrder = [sh.id];
    metadata.snapshot.styles = {};
    metadata.filtered = {};
    delete metadata.validation;
    delete metadata.conditionalFormats;
    delete metadata.namedRanges;
    const next: Head = {
      meta: '',
      blocks: {},
      revision: this.head.revision + 1,
      past: [],
      future: [],
      historyBytes: 0,
      budget,
    };
    const old = await this.liveIds();
    for (const address of Object.keys(this.head.blocks)) this.changed.add(address);
    const publication = new AbortController();
    this.headPublication = publication;
    try {
      for (let r = 0; r < sh.rowOrder.length; r += BLOCK_ROWS)
        for (let c = 0; c < 100; c += BLOCK_COLUMNS) {
          const cells: Record<string, CellRecord> = {};
          for (let row = r; row < Math.min(r + BLOCK_ROWS, sh.rowOrder.length); row++)
            for (let column = c; column < Math.min(c + BLOCK_COLUMNS, 100); column++) {
              const n = row * 100 + column;
              if (n >= count) break;
              const v = fixtureValue(n);
              cells[key(sh.rowOrder[row], sh.columnOrder[column])] = {
                rowId: sh.rowOrder[row],
                columnId: sh.columnOrder[column],
                input:
                  typeof v === 'number'
                    ? { type: 'number', value: v }
                    : typeof v === 'boolean'
                      ? { type: 'boolean', value: v }
                      : { type: 'string', value: v },
              };
            }
          await this.storeBlock(blockAddress(sh.id, r, c), cells, next, metadata);
          this.progress({
            phase: 'generate',
            completed: Math.min(count, (r + BLOCK_ROWS) * 100),
            total: count,
          });
        }
      next.meta = await this.allocate(encodeMetadata(metadata), budget);
      await this.publish(next, metadata, undefined, publication.signal);
      await this.cleanup([...old, ...this.allocations]);
      return this.view();
    } catch (error) {
      await this.cleanup(this.allocations);
      throw error;
    } finally {
      this.headPublication = undefined;
    }
  }
  private async filters(head: Head, metadata: Metadata) {
    metadata.filtered = await this.computeFilters(head, metadata, metadata.snapshot.sheets);
  }
  private async computeFilters(head: Head, metadata: Metadata, sheets: readonly SheetSnapshot[]) {
    const filtered: Metadata['filtered'] = {};
    if (!sheets.some((sheet) => sheet.filter)) return filtered;
    this.calculator.clear();
    const calculator = new AsyncCalculation(
      (sheet, row, column) => this.stagedCell(sheet, row, column, head, metadata),
      (name) =>
        metadata.snapshot.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id,
      this.calculator.cacheBudget,
      undefined,
      () => metadata.snapshot.dateSystem,
      () => this.check(),
      undefined,
      nameBinder(metadata),
    );
    const calculate = calculator.readSession();
    let comparisons = 0;
    let textUnits = 0;
    function filterCheckpoint(value: CellValue) {
      comparisons++;
      if (typeof value === 'string') textUnits += value.length;
      if (comparisons < 1024 && textUnits < 256 * 1024) return false;
      comparisons = 0;
      textUnits = 0;
      return true;
    }
    for (const sh of sheets)
      if (sh.filter) {
        const hidden: number[] = [];
        const filter = sh.filter;
        const query = 'column' in filter ? filter.query.toLowerCase() : undefined;
        const criteria =
          'criteria' in filter
            ? filter.criteria.map((criterion) => ({
                criterion,
                foldedQuery:
                  'value' in criterion && typeof criterion.value === 'string'
                    ? criterion.value.toLowerCase()
                    : undefined,
              }))
            : [];
        try {
          const range = 'range' in filter ? filter.range : undefined;
          const first = (range?.startRow ?? 0) + ('column' in filter ? 1 : filter.headerRows);
          const end = range?.endRow ?? sh.rowOrder.length;
          for (let row = first; row < end; row++) {
            this.check();
            let matches: boolean;
            if ('column' in filter) {
              const c = await this.stagedCell(sh.id, row, filter.column, head, metadata);
              const value = await calculate(sh.id, row, filter.column);
              assert(
                !(value && typeof value === 'object' && value.error === '#LIMIT!'),
                'LIMIT_EXCEEDED',
                'Filter calculation exceeded its work budget',
              );
              const display = formatValue(
                value,
                c?.numberFormat ?? metadata.snapshot.styles[c?.styleId ?? '']?.numberFormat,
                metadata.snapshot.dateSystem,
              );
              if (filterCheckpoint(display)) {
                await yieldToTask();
                this.check();
              }
              matches = display.toLowerCase().includes(query!);
            } else {
              matches = filter.mode === 'all';
              const values = new Map<number, CellValue>();
              for (const { criterion, foldedQuery } of criteria) {
                if (!values.has(criterion.column)) {
                  const value = await calculate(sh.id, row, criterion.column);
                  assert(
                    !(value && typeof value === 'object' && value.error === '#LIMIT!'),
                    'LIMIT_EXCEEDED',
                    'Filter calculation exceeded its work budget',
                  );
                  values.set(criterion.column, value);
                }
                const value = values.get(criterion.column)!;
                if (filterCheckpoint(value)) {
                  await yieldToTask();
                  this.check();
                }
                const match = matchesFilter(value, criterion, foldedQuery);
                if (filter.mode === 'all' ? !match : match) {
                  matches = match;
                  break;
                }
              }
            }
            if (!matches) hidden.push(row);
          }
        } finally {
          calculator.clear();
        }
        filtered[sh.id] = hidden;
      }
    return filtered;
  }
  private addresses(sh: SheetSnapshot, range: Rect) {
    const rows = new Set(
      sh.rowOrder.slice(range.startRow, range.endRow).map((id) => Math.floor(id / BLOCK_ROWS)),
    );
    const columns = new Set(
      sh.columnOrder
        .slice(range.startColumn, range.endColumn)
        .map((id) => Math.floor(id / BLOCK_COLUMNS)),
    );
    const out: string[] = [];
    for (const r of rows) for (const c of columns) out.push(`${sh.id}/${r}/${c}`);
    return out;
  }
  private async applyLocal(command: Command, head: Head, metadata: Metadata) {
    const p = command.payload as any,
      sh = metadata.snapshot.sheets.find((s) => s.id === p.sheetId);
    const destinationSheet =
      p.targetSheetId === undefined
        ? sh
        : metadata.snapshot.sheets.find((s) => s.id === p.targetSheetId);
    if (p.targetSheetId !== undefined)
      assert(destinationSheet, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    let initialCellCount = 0;
    let initialCellBytes = 0;
    if (command.type === 'core.sheet.add') {
      for (const position in p.sheet.cells) {
        if (!Object.hasOwn(p.sheet.cells, position)) continue;
        initialCellCount++;
        initialCellBytes += encodedBytes(p.sheet.cells[position]) * 4;
        assert(
          initialCellCount * 512 <= 32 * 1024 * 1024 && initialCellBytes <= 32 * 1024 * 1024,
          'LIMIT_EXCEEDED',
          'Initial sheet cells exceed the 32 MiB command budget; import as a new workbook',
        );
        if (initialCellCount % 1024 === 0) {
          await yieldToTask();
          this.check();
        }
      }
    }
    const traversalCells =
      (p.cells?.length ?? 0) +
      initialCellCount +
      [p.range, p.target].reduce(
        (total, range) =>
          total +
          (range ? (range.endRow - range.startRow) * (range.endColumn - range.startColumn) : 0),
        0,
      );
    let expectedTextBytes = 0;
    if (command.type === 'core.cells.set') {
      for (const item of p.cells) {
        const input = item.expected?.input;
        if (input?.type === 'string') expectedTextBytes += input.value.length * 2;
        else if (input?.type === 'formula') expectedTextBytes += input.expression.length * 2;
        else if (input?.type === 'error') expectedTextBytes += input.code.length * 2;
      }
    }
    assert(
      traversalCells * 512 + expectedTextBytes <= 32 * 1024 * 1024,
      'LIMIT_EXCEEDED',
      'Command exceeds the 32 MiB traversal planning budget; use a streamed operation',
    );
    const addresses = new Set<string>();
    const destinations = new Set<string>();
    if (sh) {
      if (p.cells)
        for (const c of p.cells)
          addresses.add(blockAddress(sh.id, sh.rowOrder[c.row], sh.columnOrder[c.column]));
      if (p.range) {
        checkBounds(sh, p.range);
        // Unmerge only replaces the merge list. Keep the existing cell pages.
        if (command.type !== 'core.cells.unmerge')
          for (const address of this.addresses(sh, p.range)) addresses.add(address);
      }
      if (p.target && destinationSheet) {
        checkBounds(destinationSheet, p.target);
        for (const address of this.addresses(destinationSheet, p.target)) {
          addresses.add(address);
          destinations.add(address);
        }
      }
    }
    let bytes = 0;
    const snapshot: WorkbookSnapshot = {
      ...metadata.snapshot,
      sheetOrder: [...metadata.snapshot.sheetOrder],
      styles: changesStyles(command) ? { ...metadata.snapshot.styles } : metadata.snapshot.styles,
      sheets: metadata.snapshot.sheets.map((s) => ({
        ...s,
        cells: {},
        rows:
          command.type === 'core.axis.meta' ||
          command.type === 'core.axis.visibility' ||
          command.type === 'core.axis.visibilityAll' ||
          command.type === 'core.axis.resize'
            ? { ...s.rows }
            : s.rows,
        columns:
          command.type === 'core.axis.meta' ||
          command.type === 'core.axis.visibility' ||
          command.type === 'core.axis.visibilityAll' ||
          command.type === 'core.axis.resize'
            ? { ...s.columns }
            : s.columns,
        merges: command.type === 'core.cells.merge' ? s.merges.map((m) => ({ ...m })) : s.merges,
        freeze: s.freeze,
        filter: s.filter,
      })),
    };
    const source = snapshot.sheets.find((s) => s.id === p.sheetId);
    const target =
      destinationSheet === sh ? source : snapshot.sheets.find((s) => s.id === p.targetSheetId);
    // Merging changes metadata even when every covered cell is already blank.
    // Keep untouched page pointers rather than rewriting those pages.
    const mergeDirty = command.type === 'core.cells.merge' ? new Set<string>() : undefined;
    if (mergeDirty) assert(target, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    const mergeRows =
      mergeDirty && new Set(target!.rowOrder.slice(p.range.startRow, p.range.endRow));
    const mergeColumns =
      mergeDirty && new Set(target!.columnOrder.slice(p.range.startColumn, p.range.endColumn));
    const mergeAnchorRow = mergeDirty && target!.rowOrder[p.range.startRow];
    const mergeAnchorColumn = mergeDirty && target!.columnOrder[p.range.startColumn];
    for (const address of addresses) {
      const block = await this.block(address, head);
      bytes += block.editPlanningBytes() * 4;
      assert(
        bytes <= 32 * 1024 * 1024,
        'LIMIT_EXCEEDED',
        'Command working set exceeds 32 MiB; use a streamed operation',
      );
      if (mergeDirty)
        for (const cell of Object.values(block.cells))
          if (
            mergeRows!.has(cell.rowId) &&
            mergeColumns!.has(cell.columnId) &&
            (cell.rowId !== mergeAnchorRow || cell.columnId !== mergeAnchorColumn) &&
            (cell.input.type !== 'blank' || cell.cached !== undefined)
          ) {
            mergeDirty.add(address);
            break;
          }
      const owner = destinations.has(address) ? target : source;
      Object.assign(owner!.cells, structuredClone(block.cells));
    }
    reduceCommand(snapshot, command, !!metadata.namedRanges);
    if (command.type === 'core.sheet.add') {
      const index = snapshot.sheets.findIndex((sheet) => sheet.id === p.sheet.id);
      const added = snapshot.sheets[index];
      const initialPages = new Map<string, Record<string, CellRecord>>();
      let grouped = 0;
      for (const [position, cell] of Object.entries(added.cells)) {
        const address = blockAddress(added.id, cell.rowId, cell.columnId);
        let page = initialPages.get(address);
        if (!page) initialPages.set(address, (page = {}));
        page[position] = cell;
        if (++grouped % 1024 === 0) {
          await yieldToTask();
          this.check();
        }
      }
      // Do not clear the sheet object retained in the returned command payload.
      snapshot.sheets[index] = { ...added, cells: {} };
      metadata.snapshot = snapshot;
      for (const [address, cells] of initialPages) {
        this.check();
        await this.storeBlock(address, cells, head, metadata);
      }
    }
    const pages = new Map<string, Record<string, CellRecord>>();
    if (target && (!mergeDirty || mergeDirty.size)) {
      for (const cell of Object.values(target.cells)) {
        const address = blockAddress(target.id, cell.rowId, cell.columnId);
        if (mergeDirty && !mergeDirty.has(address)) continue;
        let page = pages.get(address);
        if (!page) pages.set(address, (page = {}));
        page[key(cell.rowId, cell.columnId)] = cell;
      }
    }
    for (const address of target === source ? addresses : destinations) {
      if (mergeDirty && !mergeDirty.has(address)) continue;
      await this.storeBlock(address, pages.get(address) ?? {}, head, metadata);
    }
    for (const s of snapshot.sheets) s.cells = {};
    metadata.snapshot = snapshot;
  }
  async confirmValidationWarning(token: string) {
    const pending = this.pendingValidationWarning;
    assert(
      pending && pending.token === token && pending.head === this.head,
      'REVISION_CONFLICT',
      'Validation approval expired. Try the edit again.',
    );
    this.pendingValidationWarning = undefined;
    const result = await this.execute(pending.inputs, pending.label, pending);
    const [input] = pending.inputs;
    return {
      ...result,
      envelope:
        'protocolVersion' in input
          ? { commandId: input.commandId, signature: pending.signature }
          : undefined,
    };
  }
  async execute(
    inputs: Array<Command | CommandEnvelope>,
    label = 'edit',
    approved?: PendingValidationWarning,
  ) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    this.cancelled = false;
    this.allocations = [];
    this.changed.clear();
    this.allocated.clear();
    const envelope =
      inputs.length === 1 && 'protocolVersion' in inputs[0]
        ? (inputs[0] as CommandEnvelope)
        : undefined;
    let signature = '';
    if (envelope) {
      assert(
        envelope.protocolVersion === 1 &&
          envelope.workbookId === this.id &&
          typeof envelope.commandId === 'string' &&
          envelope.commandId.length > 0 &&
          envelope.commandId.length <= 100,
        'INVALID_ARGUMENT',
        'Invalid command envelope',
      );
      signature = approved?.signature ?? commandEnvelopeSignature(envelope);
      const old = this.seen.get(envelope.commandId);
      if (old) {
        assert(old.signature === signature, 'INVALID_ARGUMENT', 'Command id reused');
        return { view: this.view(), commit: old.commit, duplicate: true };
      }
      assert(envelope.baseRevision === this.head.revision, 'REVISION_CONFLICT', 'Workbook changed');
    }
    const commands = inputs.map(validateCommand),
      old = this.head,
      metadata: Metadata = {
        ...this.metadata,
        snapshot: {
          ...this.metadata.snapshot,
          sheetOrder: [...this.metadata.snapshot.sheetOrder],
          styles: this.metadata.snapshot.styles,
          sheets: this.metadata.snapshot.sheets.map((sh) => ({
            ...sh,
            cells: {},
            rows: sh.rows,
            columns: sh.columns,
            merges: sh.merges,
            freeze: sh.freeze,
            filter: sh.filter,
          })),
        },
      },
      transaction = overlay(old.blocks),
      next: Head = {
        ...old,
        blocks: transaction.record,
        past: [...old.past],
        future: [...old.future],
      };
    // Resolve a standalone visibility command against the queued Worker revision.
    // A no-op must not create history or discard redo, including for envelopes.
    if (
      commands.length === 1 &&
      (commands[0].type === 'core.axis.visibility' ||
        commands[0].type === 'core.axis.visibilityAll')
    ) {
      const p = commands[0].payload as {
        sheetId: string;
        axis: 'row' | 'column';
        index: number;
        count: number;
        hidden: boolean;
      };
      const sheet = metadata.snapshot.sheets.find((item) => item.id === p.sheetId);
      assert(sheet, 'INVALID_ARGUMENT', 'Sheet no longer exists');
      const order = p.axis === 'row' ? sheet.rowOrder : sheet.columnOrder;
      const axisMetadata = p.axis === 'row' ? sheet.rows : sheet.columns;
      const start = commands[0].type === 'core.axis.visibilityAll' ? 0 : p.index;
      const end = commands[0].type === 'core.axis.visibilityAll' ? order.length : p.index + p.count;
      assert(end <= order.length, 'INVALID_RANGE', 'Unknown row/column');
      let changes = false;
      for (let i = start; i < end && !changes; i++)
        changes = !!axisMetadata[order[i]]?.hidden !== p.hidden;
      if (!changes) {
        if (envelope) this.seen.set(envelope.commandId, { signature });
        return { view: this.view() };
      }
    }
    const candidates = new Set<string>(this.allocations);
    let metadataDirty = false;
    const ranges: Selection[] = [];
    const publication = new AbortController();
    this.headPublication = publication;
    try {
      for (const command of commands) {
        this.check();
        if (command.type === 'core.sheet.move') {
          const { sheetId, index } = command.payload as { sheetId: string; index: number };
          if (moveSheetInOrder(metadata.snapshot.sheetOrder, sheetId, index)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.visibility') {
          const { sheetId, hidden } = command.payload as {
            sheetId: string;
            hidden: boolean | 'veryHidden';
          };
          if (setSheetVisibility(metadata.snapshot, sheetId, hidden)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.tabColor') {
          const { sheetId, color } = command.payload as { sheetId: string; color: string | null };
          if (setSheetTabColor(metadata.snapshot, sheetId, color)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.gridLines') {
          const { sheetId, visible } = command.payload as { sheetId: string; visible: boolean };
          if (setSheetGridLines(metadata.snapshot, sheetId, visible)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.formulaView') {
          const { sheetId, visible } = command.payload as { sheetId: string; visible: boolean };
          if (setSheetFormulaView(metadata.snapshot, sheetId, visible)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.zeroView') {
          const { sheetId, visible } = command.payload as { sheetId: string; visible: boolean };
          if (setSheetZeroView(metadata.snapshot, sheetId, visible)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.headers') {
          const { sheetId, visible } = command.payload as { sheetId: string; visible: boolean };
          if (setSheetHeaders(metadata.snapshot, sheetId, visible)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.viewZoom') {
          const { sheetId, percent } = command.payload as {
            sheetId: string;
            percent: number | null;
          };
          if (setSheetViewZoom(metadata.snapshot, sheetId, percent)) metadataDirty = true;
          continue;
        }
        if (command.type === 'core.sheet.printSettings') {
          const { sheetId, settings } = command.payload as {
            sheetId: string;
            settings: PrintSettings | null;
          };
          const sheet = metadata.snapshot.sheets.find(({ id }) => id === sheetId);
          assert(sheet, 'INVALID_ARGUMENT', 'Unknown sheet');
          if (setSheetPrintSettings(sheet, settings)) metadataDirty = true;
          continue;
        }
        const direction = fillDirection(command.type);
        metadataDirty ||=
          !direction &&
          !(
            ['core.cells.paste', 'core.cells.pasteTile'].includes(command.type) &&
            !changesStyles(command) &&
            !(command.type === 'core.cells.pasteTile' && (command.payload as PasteTile).merges)
          ) &&
          ![
            'core.cells.set',
            'core.cells.annotation',
            'core.cells.copy',
            'core.cells.fillSeries',
            'core.cells.clear',
            'core.cells.clearFormats',
            'core.cells.replace',
            'core.sheet.sort',
            'core.workbook.renameNamedRange',
          ].includes(command.type);
        const p = command.payload as any;
        const workbookReplacement =
          command.type === 'core.cells.replace' && p.scope === 'visibleWorksheets';
        if (p.sheetId && !workbookReplacement) {
          const sh = metadata.snapshot.sheets.find((s) => s.id === p.sheetId)!;
          if (p.target) ranges.push({ sheetId: p.targetSheetId ?? p.sheetId, ...p.target });
          if (p.range) ranges.push({ sheetId: p.sheetId, ...p.range });
          else if (p.cells?.length) {
            let startRow = Infinity,
              endRow = 0,
              startColumn = Infinity,
              endColumn = 0;
            for (const cell of p.cells) {
              startRow = Math.min(startRow, cell.row);
              endRow = Math.max(endRow, cell.row + 1);
              startColumn = Math.min(startColumn, cell.column);
              endColumn = Math.max(endColumn, cell.column + 1);
            }
            ranges.push({
              sheetId: p.sheetId,
              startRow,
              endRow,
              startColumn,
              endColumn,
            });
          } else if (sh)
            ranges.push({
              sheetId: sh.id,
              startRow: 0,
              startColumn: 0,
              endRow: sh.rowOrder.length,
              endColumn: sh.columnOrder.length,
            });
        }
        if (
          [
            'core.axis.insert',
            'core.axis.delete',
            'core.sheet.rename',
            'core.sheet.remove',
          ].includes(command.type)
        )
          await this.structural(command, next, metadata);
        else if (command.type === 'core.cells.paste')
          await this.pasteCells(command, next, metadata);
        else if (command.type === 'core.cells.pasteTile')
          await this.pasteTile(command, next, metadata);
        else if (command.type === 'core.cells.copySpecial')
          await this.copySpecial(command, next, metadata);
        else if (direction) await this.fill(command, direction, next, metadata);
        else if (command.type === 'core.cells.fillSeries')
          await this.fillSeries(command, next, metadata);
        else if (command.type === 'core.cells.style' || command.type === 'core.cells.clearFormats')
          await this.applyStyle(command, next, metadata);
        else if (command.type === 'core.cells.replace') {
          const replaced = await this.replaceText(command, next, metadata, command !== commands[0]);
          if (workbookReplacement) ranges.push(...replaced);
        } else if (command.type === 'core.sheet.sort') await this.sort(command, next, metadata);
        else if (command.type === 'core.sheet.validation') {
          const sheet = metadata.snapshot.sheets.find(({ id }) => id === p.sheetId);
          assert(sheet, 'INVALID_ARGUMENT', 'Unknown sheet');
          const rules = validateValidationEntries(
            p.rules,
            sheet.rowOrder.length,
            sheet.columnOrder.length,
            !!metadata.namedRanges,
          );
          if (rules.length) metadata.validation = { ...metadata.validation, [sheet.id]: rules };
          else if (metadata.validation && Object.hasOwn(metadata.validation, sheet.id)) {
            metadata.validation = { ...metadata.validation };
            delete metadata.validation[sheet.id];
          }
        } else if (command.type === 'core.sheet.conditionalFormats') {
          const sheet = metadata.snapshot.sheets.find(({ id }) => id === p.sheetId);
          assert(sheet, 'INVALID_ARGUMENT', 'Unknown sheet');
          const rules = validateConditionalRules(
            p.rules,
            sheet.rowOrder.length,
            sheet.columnOrder.length,
            !!metadata.namedRanges,
          );
          const formats = { ...metadata.conditionalFormats };
          if (rules.length) formats[sheet.id] = rules;
          else delete formats[sheet.id];
          metadata.conditionalFormats = Object.keys(formats).length ? formats : undefined;
          if (metadata.conditionalFormats === undefined) delete metadata.conditionalFormats;
        } else if (command.type === 'core.workbook.namedRanges') {
          metadata.namedRanges = await validateStagedNamedRanges(
            p.names,
            namedRangeSheets(metadata.snapshot),
            publication.signal,
          );
        } else if (command.type === 'core.workbook.renameNamedRange') {
          const renamed = await this.editNamedRange(
            p.id,
            p.name,
            next,
            metadata,
            publication.signal,
          );
          metadataDirty ||= renamed;
        } else if (command.type === 'core.workbook.removeNamedRange') {
          await this.editNamedRange(p.id, null, next, metadata, publication.signal);
        } else await this.applyLocal(command, next, metadata);
      }
      this.check();
      if (
        commands.length &&
        !this.changed.size &&
        commands.every(
          (command) =>
            command.type === 'core.cells.replace' ||
            command.type === 'core.cells.clearFormats' ||
            (command.type === 'core.cells.pasteTile' &&
              (command.payload as PasteTile).cells.every((cell) => cell === null)) ||
            ((command.type === 'core.workbook.renameNamedRange' ||
              command.type === 'core.sheet.move' ||
              command.type === 'core.sheet.visibility' ||
              command.type === 'core.sheet.tabColor' ||
              command.type === 'core.sheet.gridLines' ||
              command.type === 'core.sheet.formulaView' ||
              command.type === 'core.sheet.zeroView' ||
              command.type === 'core.sheet.headers' ||
              command.type === 'core.sheet.viewZoom' ||
              command.type === 'core.sheet.printSettings') &&
              !metadataDirty) ||
            fillDirection(command.type),
        )
      ) {
        if (envelope) this.seen.set(envelope.commandId, { signature });
        return { view: this.view() };
      }
      if (
        metadata.validation &&
        commands.some(
          ({ type }) =>
            type !== 'core.sheet.move' &&
            type !== 'core.sheet.visibility' &&
            type !== 'core.sheet.tabColor' &&
            type !== 'core.sheet.gridLines' &&
            type !== 'core.sheet.formulaView' &&
            type !== 'core.sheet.zeroView' &&
            type !== 'core.sheet.headers' &&
            type !== 'core.sheet.viewZoom' &&
            type !== 'core.sheet.printSettings' &&
            type !== 'core.cells.clearFormats',
        )
      ) {
        const masks: WarningMasks = new Map();
        const review = await this.checkWorkbookValidation(
          next,
          metadata,
          publication.signal,
          masks,
        );
        if (review.warnings && (!approved || !sameWarningMasks(approved.masks, masks))) {
          this.pendingValidationWarning = undefined;
          // Retain at most one bounded, normalized request in this Worker.
          const replayBytes = (signature.length + label.length) * 2 + encodedBytes(commands) * 4;
          if (replayBytes <= 16 * 1024 * 1024) {
            const token = uid('validation');
            review.approval = token;
            this.pendingValidationWarning = {
              token,
              head: old,
              inputs: envelope
                ? [
                    {
                      ...commands[0],
                      protocolVersion: 1,
                      workbookId: this.id,
                      commandId: envelope.commandId,
                      baseRevision: envelope.baseRevision,
                    },
                  ]
                : commands,
              label,
              signature,
              masks,
            };
          }
          throw new OpenSheetError(
            'VALIDATION_WARNING',
            'Staged values require validation approval',
            review,
          );
        }
      }
      await this.filters(next, metadata);
      next.revision++;
      next.meta = !metadataDirty ? old.meta : await this.allocate(encodeMetadata(metadata));
      const changes: History['changes'] = [];
      for (const a of this.changed)
        if (old.blocks[a] !== next.blocks[a])
          changes.push([a, old.blocks[a] ?? null, next.blocks[a] ?? null]);
      const bytes =
        changes.reduce((n, [, a, b]) => n + (a?.bytes ?? 0) + (b?.bytes ?? 0), 0) +
        (next.meta === old.meta
          ? 0
          : encodedBytes(encodeMetadata(metadata)) + encodedBytes(encodeMetadata(this.metadata)));
      assert(
        bytes <= 32 * 1024 * 1024,
        'LIMIT_EXCEEDED',
        'Change exceeds the 32 MiB undo budget; import as a new workbook',
      );
      const history: History = { before: old.meta, after: next.meta, changes, bytes, ranges };
      next.past.push(await this.allocate(history));
      for (const id of old.future) {
        const h = this.histories.get(id)!;
        candidates.add(id);
        candidates.add(h.before);
        candidates.add(h.after);
        for (const [, a, b] of h.changes) {
          if (a) candidates.add(a.id);
          if (b) candidates.add(b.id);
        }
      }
      next.future = [];
      next.historyBytes = old.historyBytes + bytes;
      while (next.past.length > 100 || next.historyBytes > 32 * 1024 * 1024) {
        const expired = next.past.shift()!;
        const h = this.histories.get(expired)!;
        next.historyBytes -= h.bytes;
        candidates.add(expired);
        candidates.add(h.before);
        candidates.add(h.after);
        for (const [, a, b] of h.changes) {
          if (a) candidates.add(a.id);
          if (b) candidates.add(b.id);
        }
      }
      await this.publish(next, metadata, metadataDirty ? undefined : ranges, publication.signal);
      await this.cleanup([...candidates, ...this.allocations]);
      for (const [address, pointer] of transaction.changed) {
        if (pointer) old.blocks[address] = pointer;
        else delete old.blocks[address];
      }
      this.head.blocks = old.blocks;
      const commit: Commit = {
        commandId: envelope?.commandId ?? uid('cmd'),
        previousRevision: old.revision,
        revision: next.revision,
        source: label,
        commands,
        changedRanges: ranges,
      };
      if (envelope) this.seen.set(envelope.commandId, { signature, commit });
      return { view: this.view(), commit };
    } catch (error) {
      await this.cleanup(this.allocations);
      throw error;
    } finally {
      this.headPublication = undefined;
    }
  }
  private async pasteTile(command: Command, next: Head, metadata: Metadata) {
    const tile = command.payload as PasteTile;
    const sh = metadata.snapshot.sheets.find((sheet) => sheet.id === tile.sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    let units = validatePasteTile(sh, tile);
    const merges = pasteTileMerges(sh, tile);
    const charge = (extra: number) => {
      units += extra;
      assert(
        units <= 32 * 1024 * 1024,
        'LIMIT_EXCEEDED',
        'Expanded clipboard content is too large',
      );
    };
    if (changesStyles(command)) metadata.snapshot.styles = { ...metadata.snapshot.styles };
    const offset = createTileOffsetter(!!metadata.namedRanges);
    const rowGroups = groupAxis(sh.rowOrder, tile.range.startRow, tile.range.endRow, BLOCK_ROWS);
    const columnGroups = groupAxis(
      sh.columnOrder,
      tile.range.startColumn,
      tile.range.endColumn,
      BLOCK_COLUMNS,
    );
    for (const rows of rowGroups.values())
      for (const columns of columnGroups.values()) {
        this.check();
        const address = blockAddress(tile.sheetId, rows[0].id, columns[0].id);
        let cells: Block['cells'] | undefined;
        for (const row of rows)
          for (const column of columns) {
            const item = tileCell(tile, row.index, column.index, charge, offset);
            if (!item) continue;
            cells ??= structuredClone((await this.block(address, next)).cells);
            const position = key(row.id, column.id);
            const target =
              cells[position] ??
              (cells[position] = { rowId: row.id, columnId: column.id, input: { type: 'blank' } });
            applyPastedCell(metadata.snapshot, target, item);
          }
        if (cells) await this.storeBlock(address, cells, next, metadata);
      }
    if (merges) sh.merges = merges;
  }
  private async copySpecial(command: Command, next: Head, metadata: Metadata) {
    const {
      sheetId,
      targetSheetId = sheetId,
      range,
      target,
      mode,
    } = command.payload as {
      sheetId: string;
      targetSheetId?: string;
      range: Rect;
      target: Rect;
      mode: 'values' | 'formulas' | 'formats';
    };
    const sheet = metadata.snapshot.sheets.find((item) => item.id === sheetId);
    const destination = metadata.snapshot.sheets.find((item) => item.id === targetSheetId);
    assert(sheet && destination, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    checkBounds(sheet, range);
    checkBounds(destination, target);
    const rows = range.endRow - range.startRow;
    const columns = range.endColumn - range.startColumn;
    assert(
      rows === target.endRow - target.startRow && columns === target.endColumn - target.startColumn,
      'INVALID_RANGE',
      'Copy ranges must have equal dimensions',
    );
    assert(rows * columns <= LIMITS.rangeCells, 'LIMIT_EXCEEDED', 'Copy exceeds the cell limit');
    assert(
      !sheet.merges.some((merge) => intersects(merge, range)) &&
        !destination.merges.some((merge) => intersects(merge, target)),
      'INVALID_RANGE',
      'Unmerge before copying',
    );
    const calculate =
      mode === 'values'
        ? new AsyncCalculation(
            (id, row, column) => this.stagedCell(id, row, column, next, metadata),
            (name) =>
              metadata.snapshot.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id,
            this.calculator.cacheBudget,
            undefined,
            () => metadata.snapshot.dateSystem,
            () => this.check(),
            undefined,
            nameBinder(metadata),
          ).readSession()
        : undefined;
    const page: StagedReadPage = {};
    const cells: PasteCell[] = [];
    let bytes = 0;
    let visited = 0;
    for (let row = range.startRow; row < range.endRow; row++) {
      for (let column = range.startColumn; column < range.endColumn; column++) {
        this.check();
        if (++visited % 1024 === 0) {
          await yieldToTask();
          this.check();
        }
        const cell = await this.stagedCell(sheetId, row, column, next, metadata, page);
        const style = cell?.styleId ? metadata.snapshot.styles[cell.styleId] : {};
        const item = selectiveCopyCell(
          {
            row,
            column,
            ...(mode === 'values'
              ? {
                  value:
                    cell?.input.type === 'formula'
                      ? await calculate!(sheetId, row, column)
                      : cell
                        ? scalarValue(cell.input)
                        : null,
                }
              : {}),
            ...(mode === 'formulas' ? { input: cell?.input } : {}),
            ...(mode === 'formats'
              ? { style, numberFormat: cell?.numberFormat ?? style?.numberFormat }
              : {}),
          },
          mode,
          target.startRow - range.startRow,
          target.startColumn - range.startColumn,
          !!metadata.namedRanges,
        );
        bytes += JSON.stringify(item).length * 2;
        assert(bytes <= 32 * 1024 * 1024, 'LIMIT_EXCEEDED', 'Copy working set is too large');
        cells.push(item);
      }
    }
    const paste = validateCommand({
      type: 'core.cells.paste',
      payload: { sheetId: targetSheetId, cells },
    });
    await this.pasteCells(paste, next, metadata);
  }
  private async pasteCells(command: Command, next: Head, metadata: Metadata) {
    const { sheetId, cells: incoming } = command.payload as { sheetId: string; cells: PasteCell[] };
    const sh = metadata.snapshot.sheets.find((sheet) => sheet.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    const pages = new Map<string, PasteCell[]>();
    let startRow = Infinity,
      endRow = 0,
      startColumn = Infinity,
      endColumn = 0;
    for (const item of incoming) {
      assert(
        item.row < sh.rowOrder.length && item.column < sh.columnOrder.length,
        'INVALID_RANGE',
        'Range exceeds sheet dimensions',
      );
      startRow = Math.min(startRow, item.row);
      endRow = Math.max(endRow, item.row + 1);
      startColumn = Math.min(startColumn, item.column);
      endColumn = Math.max(endColumn, item.column + 1);
      const address = blockAddress(sheetId, sh.rowOrder[item.row], sh.columnOrder[item.column]);
      let page = pages.get(address);
      if (!page) pages.set(address, (page = []));
      page.push(item);
    }
    const merges = sh.merges.filter((merge) =>
      intersects(merge, { startRow, endRow, startColumn, endColumn }),
    );
    let checks = 0;
    for (const item of incoming)
      for (const merge of merges) {
        assert(++checks <= 2_000_000, 'LIMIT_EXCEEDED', 'Paste merge-check budget exceeded');
        assert(
          !(
            item.row >= merge.startRow &&
            item.row < merge.endRow &&
            item.column >= merge.startColumn &&
            item.column < merge.endColumn
          ),
          'INVALID_RANGE',
          'Unmerge before pasting cell inputs or formats',
        );
      }
    if (changesStyles(command)) metadata.snapshot.styles = { ...metadata.snapshot.styles };
    for (const [address, page] of pages) {
      this.check();
      const cells = structuredClone((await this.block(address, next)).cells);
      for (const item of page) {
        const rowId = sh.rowOrder[item.row],
          columnId = sh.columnOrder[item.column];
        const position = key(rowId, columnId);
        const target =
          cells[position] ?? (cells[position] = { rowId, columnId, input: { type: 'blank' } });
        applyPastedCell(metadata.snapshot, target, item);
      }
      await this.storeBlock(address, cells, next, metadata);
    }
  }
  private async fillSeries(command: Command, next: Head, metadata: Metadata) {
    const { sheetId, range, start, step, axis, calendar } = command.payload as {
      sheetId: string;
      range: Rect;
      start: number;
      step: number;
      axis: 'row' | 'column';
      calendar?: 'month' | 'year';
    };
    const sh = metadata.snapshot.sheets.find((sheet) => sheet.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    checkBounds(sh, range);
    assert(
      (range.endRow - range.startRow) * (range.endColumn - range.startColumn) <= LIMITS.rangeCells,
      'LIMIT_EXCEEDED',
      'Series exceeds the cell limit',
    );
    assert(
      !sh.merges.some((merge) => intersects(merge, range)),
      'INVALID_RANGE',
      'Unmerge before filling a series',
    );
    const count =
      axis === 'row' ? range.endRow - range.startRow : range.endColumn - range.startColumn;
    const values = calendar
      ? calendarSeries(start, step, count, calendar, metadata.snapshot.dateSystem)
      : numericSeries(start, step, count);
    const rowGroups = groupAxis(sh.rowOrder, range.startRow, range.endRow, BLOCK_ROWS);
    const columnGroups = groupAxis(
      sh.columnOrder,
      range.startColumn,
      range.endColumn,
      BLOCK_COLUMNS,
    );
    for (const rows of rowGroups.values()) {
      for (const columns of columnGroups.values()) {
        this.check();
        const address = blockAddress(sheetId, rows[0].id, columns[0].id);
        const cells = structuredClone((await this.block(address, next)).cells);
        for (const row of rows)
          for (const column of columns) {
            const position = key(row.id, column.id);
            const target =
              cells[position] ??
              (cells[position] = {
                rowId: row.id,
                columnId: column.id,
                input: { type: 'blank' },
              });
            target.input = {
              type: 'number',
              value:
                values[
                  axis === 'row' ? row.index - range.startRow : column.index - range.startColumn
                ],
            };
            delete target.cached;
          }
        await this.storeBlock(address, cells, next, metadata);
      }
    }
  }
  private async applyStyle(command: Command, next: Head, metadata: Metadata) {
    const { sheetId, range, style, properties } = command.payload as {
      sheetId: string;
      range: Rect;
      style?: CellStyle;
      properties?: readonly (keyof CellStyle)[];
    };
    const sh = metadata.snapshot.sheets.find((sheet) => sheet.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    checkBounds(sh, range);
    assert(
      (range.endRow - range.startRow) * (range.endColumn - range.startColumn) <= LIMITS.rangeCells,
      'LIMIT_EXCEEDED',
      'Style range exceeds the cell limit',
    );
    assert(
      sh.merges.every((merge) => !intersects(merge, range) || contains(range, merge)),
      'INVALID_RANGE',
      'Operation cuts through a merged cell',
    );
    if (style || properties) metadata.snapshot.styles = { ...metadata.snapshot.styles };
    const clear = stylePropertyClearer(metadata.snapshot, properties);
    const styles = new Map<string, string>();
    const rowGroups = groupAxis(sh.rowOrder, range.startRow, range.endRow, BLOCK_ROWS);
    const columnGroups = groupAxis(
      sh.columnOrder,
      range.startColumn,
      range.endColumn,
      BLOCK_COLUMNS,
    );
    for (const rows of rowGroups.values()) {
      for (const columns of columnGroups.values()) {
        this.check();
        const address = blockAddress(sheetId, rows[0].id, columns[0].id);
        if (!style && !next.blocks[address]) continue;
        const cells = structuredClone((await this.block(address, next)).cells);
        let changed = false;
        for (const row of rows)
          for (const column of columns) {
            const position = key(row.id, column.id);
            if (!style) {
              if (clear(cells[position])) changed = true;
              continue;
            }
            const target =
              cells[position] ??
              (cells[position] = {
                rowId: row.id,
                columnId: column.id,
                input: { type: 'blank' },
              });
            const prior = target.styleId ?? '';
            let nextStyle = styles.get(prior);
            if (!nextStyle) {
              nextStyle = styleId(metadata.snapshot, {
                ...(target.styleId ? metadata.snapshot.styles[target.styleId] : {}),
                ...style,
              });
              styles.set(prior, nextStyle);
            }
            target.styleId = nextStyle;
            if (style.numberFormat !== undefined) delete target.numberFormat;
          }
        if (style || changed) await this.storeBlock(address, cells, next, metadata);
      }
    }
  }
  private async fill(command: Command, direction: FillDirection, next: Head, metadata: Metadata) {
    const { sheetId, range, sourceSize } = command.payload as {
      sheetId: string;
      range: Rect;
      sourceSize?: number;
    };
    const sh = metadata.snapshot.sheets.find((sheet) => sheet.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Sheet no longer exists');
    checkBounds(sh, range);
    assert(
      !sh.merges.some((merge) => intersects(merge, range)),
      'INVALID_RANGE',
      'Unmerge before copying or filling',
    );
    const { horizontal, source, target } = fillBounds(range, direction, sourceSize);
    const order = horizontal ? sh.columnOrder : sh.rowOrder;
    const [start, end] = horizontal
      ? [source.startColumn, source.endColumn]
      : [source.startRow, source.endRow];
    const rowGroups = groupAxis(sh.rowOrder, target.startRow, target.endRow, BLOCK_ROWS);
    const columnGroups = groupAxis(
      sh.columnOrder,
      target.startColumn,
      target.endColumn,
      BLOCK_COLUMNS,
    );
    const sourceGroups = horizontal ? rowGroups : columnGroups;
    const targetGroups = horizontal ? columnGroups : rowGroups;
    if (!targetGroups.size) return;
    // Each stripe keeps at most one source page. The source rectangle is disjoint from writes.
    let checkpoint = performance.now();
    for (const sourceAxis of sourceGroups.values()) {
      this.check();
      const first = sourceAxis[0].id;
      let sourceAddress: string | undefined;
      let previousSourceId: number | undefined;
      let sourceCells: Block['cells'] = {};
      for (const targetAxis of targetGroups.values()) {
        if (performance.now() - checkpoint >= 8) {
          await yieldToTask();
          checkpoint = performance.now();
        }
        this.check();
        const axisStart = targetAxis[0].id;
        const address = blockAddress(
          sheetId,
          horizontal ? first : axisStart,
          horizontal ? axisStart : first,
        );
        const cells = (await this.block(address, next)).cells;
        let changed = false;
        for (const positionOnAxis of targetAxis) {
          const origin = fillSourceIndex(start, end, positionOnAxis.index);
          const sourceId = order[origin];
          if (sourceId !== previousSourceId) {
            previousSourceId = sourceId;
            const addressOfOrigin = blockAddress(
              sheetId,
              horizontal ? first : sourceId,
              horizontal ? sourceId : first,
            );
            if (addressOfOrigin !== sourceAddress) {
              this.check();
              sourceCells = (await this.block(addressOfOrigin, next)).cells;
              sourceAddress = addressOfOrigin;
            }
          }
          for (const stripePosition of sourceAxis) {
            const row = horizontal ? stripePosition : positionOnAxis;
            const column = horizontal ? positionOnAxis : stripePosition;
            const position = key(row.id, column.id);
            const original =
              sourceCells[horizontal ? key(row.id, sourceId) : key(sourceId, column.id)];
            const current = cells[position];
            if (!original) {
              if (current) {
                delete cells[position];
                changed = true;
              }
              continue;
            }
            const input =
              original.input.type === 'formula'
                ? {
                    type: 'formula' as const,
                    expression: offsetCellFormula(
                      original.input.expression,
                      horizontal ? 0 : row.index - origin,
                      horizontal ? column.index - origin : 0,
                      !!metadata.namedRanges,
                    ),
                  }
                : original.input;
            if (
              current &&
              current.cached === undefined &&
              sameInput(current.input, input) &&
              current.styleId === original.styleId &&
              current.numberFormat === original.numberFormat &&
              current.note === original.note &&
              current.link?.target === original.link?.target &&
              current.link?.tooltip === original.link?.tooltip
            )
              continue;
            const value = { ...original, rowId: row.id, columnId: column.id, input };
            delete value.cached;
            cells[position] = value;
            changed = true;
          }
        }
        if (changed) await this.storeBlock(address, cells, next, metadata);
      }
    }
  }
  private blockAxisScope(order: number[], start: number, end: number, pageSize: number) {
    if (start === 0 && end === order.length) return;
    const pages = new Set<number>();
    for (let index = start; index < end; index++) pages.add(Math.floor(order[index] / pageSize));
    const axis = this.axis(order);
    return {
      pages,
      contains(id: number) {
        const index = axis.get(id);
        return index !== undefined && index >= start && index < end;
      },
    };
  }
  private async *scanReplacementPages(
    command: Command,
    head: Head,
    metadata: Metadata,
    sheets: readonly SheetSnapshot[],
    replacement: TextReplacement,
    preview = false,
    staged = false,
  ) {
    const range = command.payload.range as Rect | undefined;
    if (range) checkBounds(sheets[0], range);
    if (replacement.noOp) return;
    const filtered = command.payload.visibleOnly
      ? staged
        ? await this.computeFilters(head, metadata, sheets)
        : metadata.filtered
      : undefined;
    const scopes = new Map(
      sheets.map((sheet) => {
        const isVisible = filtered
          ? searchVisibility(sheet, Object.hasOwn(filtered, sheet.id) ? filtered[sheet.id] : [])
          : undefined;
        return [
          sheet.id,
          {
            isVisible,
            rowPositions: isVisible ? this.axis(sheet.rowOrder) : undefined,
            columnPositions: isVisible ? this.axis(sheet.columnOrder) : undefined,
            rows:
              range &&
              this.blockAxisScope(sheet.rowOrder, range.startRow, range.endRow, BLOCK_ROWS),
            columns:
              range &&
              this.blockAxisScope(
                sheet.columnOrder,
                range.startColumn,
                range.endColumn,
                BLOCK_COLUMNS,
              ),
          },
        ] as const;
      }),
    );
    const direct = range && this.smallRangePages(sheets[0], range, head)?.addresses;
    let checkpoint = performance.now();
    let visitedAddresses = 0;
    let textUnits = 0;
    for (const a of direct ?? Object.keys(head.blocks)) {
      if (!direct && ++visitedAddresses % DIRECTORY_YIELD_ENTRIES === 0) {
        await yieldToTask();
        this.check();
        checkpoint = performance.now();
      }
      const sheetId = a.slice(0, a.indexOf('/'));
      const scope = scopes.get(sheetId);
      if (scope) {
        const { isVisible, rowPositions, columnPositions, rows, columns } = scope;
        if (performance.now() - checkpoint >= 8) {
          await yieldToTask();
          checkpoint = performance.now();
        }
        this.check();
        if (!direct && (rows || columns)) {
          const [, rowPage, columnPage] = a.split('/');
          if (
            (rows && !rows.pages.has(Number(rowPage))) ||
            (columns && !columns.pages.has(Number(columnPage)))
          )
            continue;
        }
        const page = await this.block(a, head);
        let cells: Record<string, CellRecord> | undefined;
        let changed = 0;
        let visitedCells = 0;
        // Once a page needs a write, its materialized records already hold the decoded inputs.
        for (const cell of page.records(
          false,
          preview ? undefined : (position) => cells?.[position],
        )) {
          if (
            cell.input.type !== 'string' ||
            (rows && !rows.contains(cell.rowId)) ||
            (columns && !columns.contains(cell.columnId)) ||
            (isVisible &&
              !isVisible(rowPositions!.get(cell.rowId)!, columnPositions!.get(cell.columnId)!))
          )
            continue;
          textUnits += cell.input.value.length;
          if (
            textUnits >= SCAN_YIELD_TEXT_UNITS ||
            (++visitedCells % 64 === 0 && performance.now() - checkpoint >= 8)
          ) {
            await yieldToTask();
            this.check();
            checkpoint = performance.now();
            textUnits = 0;
          }
          if (preview) {
            if (replacement.inspect(cell.input.value)) changed++;
          } else {
            const value = replacement.apply(cell.input.value);
            if (value === undefined) continue;
            cells ??= page.cells;
            cells[key(cell.rowId, cell.columnId)] = { ...cell, input: { type: 'string', value } };
            changed++;
          }
        }
        if (changed) yield { address: a, sheetId, cells, changed };
      }
    }
  }
  async previewReplaceText(payload: Command['payload'], revision: number) {
    this.check();
    assert(
      this.head.revision === revision,
      'REVISION_CONFLICT',
      'Workbook changed during replacement preview',
    );
    const command = validateCommand({ type: 'core.cells.replace', payload });
    const sheets = replacementSheets(
      this.metadata.snapshot,
      String(command.payload.sheetId),
      command.payload.scope,
    );
    const replacement = this.textReplacement(command);
    let cells = 0;
    for await (const { changed } of this.scanReplacementPages(
      command,
      this.head,
      this.metadata,
      sheets,
      replacement,
      true,
    ))
      cells += changed;
    this.check();
    return { revision, cells };
  }
  private async replaceText(command: Command, next: Head, metadata: Metadata, staged: boolean) {
    const sheets = replacementSheets(
      metadata.snapshot,
      String(command.payload.sheetId),
      command.payload.scope,
    );
    const replacement = this.textReplacement(command);
    const affected = new Set<string>();
    for await (const { address, sheetId, cells } of this.scanReplacementPages(
      command,
      next,
      metadata,
      sheets,
      replacement,
      false,
      staged,
    )) {
      affected.add(sheetId);
      if (cells) await this.storeBlock(address, cells, next, metadata);
    }
    return sheets
      .filter(({ id }) => affected.has(id))
      .map((sheet) => ({
        sheetId: sheet.id,
        startRow: 0,
        startColumn: 0,
        endRow: sheet.rowOrder.length,
        endColumn: sheet.columnOrder.length,
      }));
  }
  private textReplacement(command: Command) {
    const { query, replacement, wholeCell, caseSensitive } = command.payload;
    return createTextReplacement(String(query), String(replacement), {
      wholeCell: wholeCell === true,
      caseSensitive: caseSensitive !== false,
    });
  }
  private async editNamedRange(
    id: string,
    name: string | null,
    next: Head,
    metadata: Metadata,
    signal: AbortSignal,
  ) {
    const before = metadata.namedRanges ?? [];
    const edited = before.find((entry) => entry.id === id);
    assert(edited, 'INVALID_ARGUMENT', 'Unknown named range');
    if (edited.name === name) return false;
    const sheets = namedRangeSheets(metadata.snapshot);
    const after = await validateStagedNamedRanges(
      name === null
        ? before.filter((entry) => entry.id !== id)
        : before.map((entry) => (entry.id === id ? { ...entry, name } : entry)),
      sheets,
      signal,
    );
    const rewrite = namedRangeReferenceEdit(edited, name, before, after, sheets);
    const checkpoint = verificationYield(signal);
    const validation = metadata.validation && { ...metadata.validation };
    const conditionalFormats = metadata.conditionalFormats && { ...metadata.conditionalFormats };
    for (const { id: sheetId, rows, columns } of sheets) {
      await checkpoint();
      if (validation && Object.hasOwn(validation, sheetId)) {
        validation[sheetId] = validateValidationEntries(
          validation[sheetId].map((entry) => {
            if (entry.rule.kind !== 'formula') return entry;
            const expression = rewrite(sheetId, entry.rule.expression);
            return expression === undefined
              ? entry
              : { ...entry, rule: { ...entry.rule, expression } };
          }),
          rows,
          columns,
          true,
        );
      }
      if (conditionalFormats && Object.hasOwn(conditionalFormats, sheetId)) {
        conditionalFormats[sheetId] = validateConditionalRules(
          conditionalFormats[sheetId].map((entry) => {
            if (entry.condition.kind !== 'formula') return entry;
            const expression = rewrite(sheetId, entry.condition.expression);
            return expression === undefined
              ? entry
              : { ...entry, condition: { ...entry.condition, expression } };
          }),
          rows,
          columns,
          true,
        );
      }
    }
    for (const address of Object.keys(next.blocks)) {
      await checkpoint();
      this.check();
      const sheetId = address.split('/')[0];
      const page = await this.block(address, next);
      const edits = new Map<string, string>();
      let textBytes = 0;
      for (const cell of page.records(true)) {
        await checkpoint();
        if (cell.input.type !== 'formula') continue;
        const expression = rewrite(sheetId, cell.input.expression);
        if (expression === undefined) continue;
        textBytes += expression.length * 2;
        assert(
          textBytes <= 32 * 1024 * 1024,
          'LIMIT_EXCEEDED',
          'Rewritten formulas exceed the page working budget',
        );
        edits.set(key(cell.rowId, cell.columnId), expression);
      }
      if (!edits.size) continue;
      const cells = page.cells;
      for (const [position, expression] of edits) {
        const cell = cells[position];
        cell.input = { type: 'formula', expression };
        delete cell.cached;
      }
      await this.storeBlock(address, cells, next, metadata);
    }
    metadata.namedRanges = after;
    if (validation) metadata.validation = validation;
    if (conditionalFormats) metadata.conditionalFormats = conditionalFormats;
    return true;
  }

  private async structural(command: Command, next: Head, metadata: Metadata) {
    const original = metadata.snapshot;
    const transformed = structuredClone(original);
    // Axes are copied only for a structural operation. Stable identity pages stay in place.
    reduceCommand(transformed, command);
    const axisPayload = command.payload as any;
    if (command.type === 'core.axis.insert' || command.type === 'core.axis.delete') {
      const before = original.sheets.find((s) => s.id === axisPayload.sheetId)!,
        after = transformed.sheets.find((s) => s.id === axisPayload.sheetId)!;
      const field = axisPayload.axis === 'row' ? 'rowOrder' : 'columnOrder',
        index = this.axis(before[field]).clone();
      index.splice(
        axisPayload.index,
        command.type === 'core.axis.delete' ? axisPayload.count : 0,
        command.type === 'core.axis.insert' ? axisPayload.ids : [],
      );
      assert(
        index.toArray().every((id, i) => id === after[field][i]),
        'CORRUPT_STORAGE',
        'Axis sequence differs',
      );
      this.axes.set(after[field], index);
    }
    const payload = command.payload as any,
      sourceSheet = original.sheets.find((s) => s.id === payload.sheetId)!;
    const sourceName = sourceSheet.name.toLowerCase();
    const names = new Map(original.sheets.map((sheet) => [sheet.id, sheet.name]));
    const rewrite = createCellFormulaTransformer(
      structuralReferences(command, sourceSheet.name),
      structuralRangeReferences(command, sourceSheet.name),
      !!metadata.namedRanges,
      (name) => {
        if (command.type === 'core.sheet.rename')
          return rewriteNameQualifier(name, sourceName, payload.name);
        if (command.type === 'core.sheet.remove')
          return rewriteNameQualifier(name, sourceName, null);
        return name;
      },
    );
    const axisEdit = command.type === 'core.axis.insert' || command.type === 'core.axis.delete';
    const nextName = transformed.sheets.find((sheet) => sheet.id === sourceSheet.id)?.name ?? null;
    const axisChange = [
      payload.axis as 'row' | 'column',
      command.type === 'core.axis.insert' ? 'insert' : 'delete',
      payload.index as number,
      (command.type === 'core.axis.insert' ? payload.ids.length : payload.count) as number,
    ] as const;
    const editedSheet = axisEdit
      ? {
          name: sourceSheet.name,
          axisLength:
            payload.axis === 'row' ? sourceSheet.rowOrder.length : sourceSheet.columnOrder.length,
        }
      : undefined;
    if (metadata.namedRanges) {
      const sheets = namedRangeSheets(original);
      if (axisEdit)
        metadata.namedRanges = transformNamedRanges(
          metadata.namedRanges,
          sheets,
          sourceSheet.id,
          ...axisChange,
        );
      else if (command.type === 'core.sheet.remove')
        metadata.namedRanges = removeNamedRangeSheet(metadata.namedRanges, sheets, sourceSheet.id);
    }
    if (metadata.validation) {
      const validation: Record<string, ValidationEntry[]> = {};
      for (const sheet of original.sheets) {
        if (!Object.hasOwn(metadata.validation, sheet.id)) continue;
        const rules = metadata.validation[sheet.id];
        if (!rules.length || (command.type === 'core.sheet.remove' && sheet.id === sourceSheet.id))
          continue;
        validation[sheet.id] = axisEdit
          ? transformValidationEntries(
              rules,
              sheet.rowOrder.length,
              sheet.columnOrder.length,
              ...axisChange,
              sheet.name,
              editedSheet,
              !!metadata.namedRanges,
            )
          : rewriteValidationSheetReferences(
              rules,
              sheet.rowOrder.length,
              sheet.columnOrder.length,
              sourceSheet.name,
              nextName,
              !!metadata.namedRanges,
            );
      }
      metadata.validation = validation;
    }
    if (metadata.conditionalFormats) {
      const formats: Record<string, ConditionalRule[]> = {};
      for (const sheet of original.sheets) {
        if (
          !Object.hasOwn(metadata.conditionalFormats, sheet.id) ||
          (nextName === null && sheet.id === sourceSheet.id)
        )
          continue;
        const rules = metadata.conditionalFormats[sheet.id];
        const rows = sheet.rowOrder.length;
        const columns = sheet.columnOrder.length;
        const revised = axisEdit
          ? transformConditionalRules(
              rules,
              rows,
              columns,
              ...axisChange,
              sheet.name,
              editedSheet,
              !!metadata.namedRanges,
            )
          : rewriteConditionalSheetReferences(
              rules,
              rows,
              columns,
              sourceSheet.name,
              nextName,
              !!metadata.namedRanges,
            );
        if (revised.length) formats[sheet.id] = revised;
      }
      if (Object.keys(formats).length) metadata.conditionalFormats = formats;
      else delete metadata.conditionalFormats;
    }
    const deleted =
      command.type === 'core.axis.delete'
        ? new Set(
            (payload.axis === 'row' ? sourceSheet.rowOrder : sourceSheet.columnOrder).slice(
              payload.index,
              payload.index + payload.count,
            ),
          )
        : new Set<number>();
    const deletedBuckets = new Set(
      [...deleted].map((id) => Math.floor(id / (payload.axis === 'row' ? 64 : 32))),
    );
    const remainingBuckets = new Set<number>();
    if (command.type === 'core.axis.delete') {
      const sheet = transformed.sheets.find((item) => item.id === payload.sheetId)!;
      const order = payload.axis === 'row' ? sheet.rowOrder : sheet.columnOrder;
      const size = payload.axis === 'row' ? BLOCK_ROWS : BLOCK_COLUMNS;
      for (const id of order) {
        const bucket = Math.floor(id / size);
        if (deletedBuckets.has(bucket)) remainingBuckets.add(bucket);
        if (remainingBuckets.size === deletedBuckets.size) break;
      }
    }
    metadata.snapshot = transformed;
    for (const [address, pointer] of Object.entries(next.blocks)) {
      this.check();
      const [sheetId, br, bc] = address.split('/');
      const removedSheet = command.type === 'core.sheet.remove' && sheetId === sourceSheet.id;
      const deletion =
        sheetId === sourceSheet.id && deletedBuckets.has(payload.axis === 'row' ? +br : +bc);
      const formula = pointer.formulas?.some(
        (name) => name === '*' || name.toLowerCase() === sourceName,
      );
      if (removedSheet) {
        this.changed.add(address);
        delete next.blocks[address];
        continue;
      }
      if (deletion && !remainingBuckets.has(payload.axis === 'row' ? +br : +bc)) {
        this.changed.add(address);
        delete next.blocks[address];
        continue;
      }
      if (!deletion && !formula) continue;
      const cells = structuredClone((await this.block(address, next)).cells);
      if (deletion) {
        const field = payload.axis === 'row' ? 'rowId' : 'columnId';
        for (const [key, cell] of Object.entries(cells))
          if (deleted.has(cell[field])) delete cells[key];
      }
      rewrite(cells, axisEdit ? names.get(sheetId) : undefined);
      await this.storeBlock(address, cells, next, metadata);
    }
  }
  private async sort(command: Command, next: Head, metadata: Metadata) {
    const p = command.payload as any,
      sh = metadata.snapshot.sheets.find((s) => s.id === p.sheetId)!;
    checkBounds(sh, p.range);
    // Validate range/merge constraints using the existing semantic reducer.
    const keys = sortColumns(p, p.range);
    assert(
      !sh.merges.some((m) => intersects(m, p.range)),
      'INVALID_RANGE',
      'Unmerge before sorting',
    );
    let runs: Array<{ id: string; count: number; bytes: number; maxRowBytes: number }> = [];
    let scratchBytes = 0;
    let outputComplete = false;
    type SortRow = {
      row: number;
      cells: Array<CellRecord | null>;
      values: CellValue[];
      negativeZeroColumns?: number[];
    };
    const rowKey = (run: string, index: number) => `${run}/${String(index).padStart(8, '0')}`;
    const compare = (a: SortRow, b: SortRow) =>
      compareSortKeys(a.values, b.values, keys) || a.row - b.row;
    const calculationBytes = Math.min(4 * 1024 * 1024, this.cache.budget);
    const workingBudget =
      32 * 1024 * 1024 - calculationBytes - 2 * Math.min(calculationBytes, 64 * 1024);
    // Commands run serially, and this stage's pages stay unchanged until every key
    // has been written to an initial run.
    const calculator = new AsyncCalculation(
      (sheet, row, column) => this.stagedCell(sheet, row, column, next, metadata),
      (name) =>
        metadata.snapshot.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id,
      calculationBytes,
      undefined,
      () => metadata.snapshot.dateSystem,
      () => this.check(),
      undefined,
      nameBinder(metadata),
    );
    const calculate = calculator.readSession();
    try {
      let stageStart = performance.now();
      const sortKeyCalculation = { count: 0, elapsedMs: 0 };
      const totalRows = p.range.endRow - p.range.startRow;
      const runRows = Math.max(
        1,
        Math.min(256, Math.floor(8192 / (p.range.endColumn - p.range.startColumn))),
      );
      let batch: SortRow[] = [];
      let batchBytes = 8; // Array brackets, charged at four bytes per serialized byte.
      let maxRowBytes = 0;
      let rowBytes = 0;
      const account = (value: unknown) => {
        rowBytes += encodedBytes(value) * 4;
        assert(
          rowBytes <= workingBudget,
          'LIMIT_EXCEEDED',
          'Sort row exceeds the operation working-set budget',
        );
        return batch.length && batchBytes + rowBytes > workingBudget;
      };
      const writeRun = async () => {
        this.check();
        batch.sort(compare);
        const run = `${this.id}/sort/0/${runs.length}`;
        const puts: Array<[IDBValidKey, unknown]> = batch.map((v, i) => [rowKey(run, i), v]);
        const runBytes = puts.reduce((total, [id, value]) => total + recordBytes(id, value), 0);
        scratchBytes += runBytes;
        this.stagingBytes = scratchBytes;
        assert(
          this.usedBytes + scratchBytes <= next.budget,
          'STORAGE_BUDGET',
          'Sort staging exceeds the storage budget',
        );
        await this.db.write('scratch', puts);
        runs.push({
          id: run,
          count: batch.length,
          bytes: runBytes,
          maxRowBytes,
        });
        batch = [];
        batchBytes = 8;
        maxRowBytes = 0;
      };
      for (let r = p.range.startRow; r < p.range.endRow; r++) {
        this.check();
        rowBytes = 0;
        const cells: Array<CellRecord | null> = [];
        let negativeZeroColumns: number[] | undefined;
        for (let c = p.range.startColumn; c < p.range.endColumn; c++) {
          const cell =
            (await this.block(blockAddress(sh.id, sh.rowOrder[r], sh.columnOrder[c]), next)).cell(
              (sh.rowOrder[r] % 64) * 32 + (sh.columnOrder[c] % 32),
            ) ?? null;
          if (account(cell)) await writeRun();
          cells.push(cell);
          if (cell?.input.type === 'number' && Object.is(cell.input.value, -0))
            (negativeZeroColumns ??= []).push(c);
        }
        const values: CellValue[] = [];
        for (const { column } of keys) {
          const input = cells[column - p.range.startColumn]?.input;
          let value: CellValue = null;
          if (input?.type === 'formula') {
            const started = performance.now();
            value = await calculate(sh.id, r, column);
            sortKeyCalculation.elapsedMs += performance.now() - started;
            sortKeyCalculation.count++;
          } else if (input) value = scalarValue(input);
          const keyValue = sortKey(value);
          if (account(keyValue)) await writeRun();
          values.push(keyValue);
        }
        // Scratch rows are JSON, which represents both signs of zero as 0.
        const entry = { row: r, cells, values, negativeZeroColumns };
        const bytes = encodedBytes(entry) * 4;
        assert(
          bytes + 8 <= workingBudget,
          'LIMIT_EXCEEDED',
          'Sort row exceeds the operation working-set budget',
        );
        if (batch.length && batchBytes + bytes + 4 > workingBudget) await writeRun();
        batchBytes += bytes + (batch.length ? 4 : 0);
        maxRowBytes = Math.max(maxRowBytes, bytes + 1024);
        batch.push(entry);
        if (batch.length === runRows) await writeRun();
      }
      if (batch.length) await writeRun();
      calculator.clear();
      this.progress({
        phase: 'sort-runs',
        completed: totalRows,
        total: totalRows,
        elapsedMs: performance.now() - stageStart,
        sortKeyCalculation,
      });
      stageStart = performance.now();
      // Pairwise merge buffers are sized by the largest persisted row, not just row count.
      let pass = 1;
      while (runs.length > 1) {
        const merged: typeof runs = [];
        for (let i = 0; i < runs.length; i += 2) {
          if (!runs[i + 1]) {
            merged.push(runs[i]);
            continue;
          }
          const left = runs[i],
            right = runs[i + 1],
            id = `${this.id}/sort/${pass}/${i}`;
          const maxRowBytes = Math.max(left.maxRowBytes, right.maxRowBytes);
          assert(
            left.maxRowBytes + right.maxRowBytes <= workingBudget,
            'LIMIT_EXCEEDED',
            'Sort merge rows exceed the operation working-set budget',
          );
          // Reserve six buffer shares for both readers, pending output and transient
          // encoded IndexedDB results and write copies. Oversized rows retain the two-row path.
          const buffered = maxRowBytes <= workingBudget / 6;
          const batchSize = buffered
            ? Math.min(64, Math.floor(workingBudget / 6 / maxRowBytes))
            : 1;
          const db = this.db;
          async function* rows(run: (typeof runs)[number]) {
            if (batchSize === 1) {
              for (let index = 0; index < run.count; index++) {
                const value = await db.get<SortRow>('scratch', rowKey(run.id, index));
                assert(value, 'CORRUPT_STORAGE', 'Missing sort row');
                yield value;
              }
            } else {
              for (let index = 0; index < run.count; index += batchSize) {
                const count = Math.min(batchSize, run.count - index);
                const ids = Array.from({ length: count }, (_, offset) =>
                  rowKey(run.id, index + offset),
                );
                yield* await db.readScratchBatch<SortRow>(ids, count * run.maxRowBytes);
              }
            }
          }
          const leftRows = rows(left),
            rightRows = rows(right);
          let output = 0,
            bytes = 0;
          let pending: Array<[IDBValidKey, unknown]> = [];
          const flushMerge = async () => {
            if (pending.length) await this.db.write('scratch', pending);
            pending = [];
          };
          try {
            let x = await leftRows.next(),
              y = await rightRows.next();
            while (!x.done || !y.done) {
              this.check();
              const takeLeft = !x.done && (y.done || compare(x.value, y.value) <= 0);
              const value = takeLeft ? x.value! : y.value!;
              const record: [IDBValidKey, unknown] = [rowKey(id, output++), value];
              const size = recordBytes(...record);
              scratchBytes += size;
              bytes += size;
              this.stagingBytes = scratchBytes;
              assert(
                this.usedBytes + scratchBytes <= next.budget,
                'STORAGE_BUDGET',
                'Sort merge exceeds the storage budget',
              );
              pending.push(record);
              if (pending.length >= batchSize) await flushMerge();
              if (takeLeft) x = await leftRows.next();
              else y = await rightRows.next();
            }
            await flushMerge();
            assert(output === left.count + right.count, 'CORRUPT_STORAGE', 'Incomplete sort run');
          } finally {
            await leftRows.return(undefined);
            await rightRows.return(undefined);
          }
          await this.db.write('scratch', [], [prefixRange(left.id), prefixRange(right.id)]);
          scratchBytes -= left.bytes + right.bytes;
          this.stagingBytes = scratchBytes;
          merged.push({ id, count: output, bytes, maxRowBytes });
        }
        runs = merged;
        pass++;
      }
      this.progress({
        phase: 'sort-merge',
        completed: totalRows,
        total: totalRows,
        elapsedMs: performance.now() - stageStart,
      });
      stageStart = performance.now();
      const finalRun = runs[0];
      let position = 0;
      let bufferedRows: SortRow[] = [],
        scalarUntil = 0;
      const bufferedBytes = () => bufferedRows.length * finalRun.maxRowBytes;
      const nextOutputRow = async () => {
        if (!bufferedRows.length && position >= scalarUntil) {
          // Leave room for the encoded IndexedDB result and its decoded rows.
          const count = Math.min(
            64,
            finalRun.count - position,
            Math.floor(
              Math.min(workingBudget / 8, (workingBudget - groupedBytes) / 2) /
                finalRun.maxRowBytes,
            ),
          );
          if (count > 1) {
            const ids = Array.from({ length: count }, (_, offset) =>
              rowKey(finalRun.id, position + offset),
            );
            bufferedRows = await this.db.readScratchBatch<SortRow>(
              ids,
              count * finalRun.maxRowBytes,
            );
          }
        }
        const index = position++;
        const row = bufferedRows.length
          ? bufferedRows.shift()
          : await this.db.get<SortRow>('scratch', rowKey(finalRun.id, index));
        assert(row, 'CORRUPT_STORAGE', 'Missing sort output row');
        return row;
      };
      const grouped = new Map<string, Record<string, CellRecord>>();
      let groupedBytes = 0,
        rowBand = -1;
      const flush = async () => {
        for (const [address, cells] of grouped) {
          this.check();
          await this.storeBlock(address, cells, next, metadata);
        }
        grouped.clear();
        groupedBytes = 0;
      };
      for (let row = p.range.startRow; row < p.range.endRow; row++) {
        this.check();
        const band = Math.floor(sh.rowOrder[row] / 64);
        if (rowBand !== band) await flush();
        rowBand = band;
        const entry = await nextOutputRow();
        this.check();
        const entryBytes = encodedBytes(entry) * 4;
        assert(
          entryBytes <= workingBudget,
          'LIMIT_EXCEEDED',
          'Sort output row exceeds the operation budget',
        );
        if (groupedBytes + entryBytes + bufferedBytes() > workingBudget) await flush();
        const pageFor = async (address: string, extra = 0) => {
          if (
            grouped.has(address) &&
            groupedBytes + entryBytes + extra + bufferedBytes() > workingBudget
          )
            await flush();
          if (!grouped.has(address)) {
            const cells = (await this.block(address, next)).cells;
            const bytes = encodedBytes(cells) * 4;
            if (groupedBytes + bytes + entryBytes + extra + bufferedBytes() > workingBudget)
              await flush();
            if (bytes + entryBytes + extra + bufferedBytes() > workingBudget) {
              // Re-read the unconsumed rows one at a time when a destination page needs the room.
              scalarUntil = Math.max(scalarUntil, position + bufferedRows.length);
              bufferedRows = [];
            }
            assert(
              bytes + entryBytes + extra <= workingBudget,
              'LIMIT_EXCEEDED',
              'Sort output page exceeds the operation budget',
            );
            grouped.set(address, structuredClone(cells));
            groupedBytes += bytes;
          }
          return grouped.get(address)!;
        };
        let zeroIndex = 0;
        for (let c = p.range.startColumn; c < p.range.endColumn; c++) {
          const a = blockAddress(sh.id, sh.rowOrder[row], sh.columnOrder[c]);
          let cells = await pageFor(a);
          const k = key(sh.rowOrder[row], sh.columnOrder[c]);
          const cell = entry.cells[c - p.range.startColumn];
          if (!cell) {
            if (cells[k]) groupedBytes -= encodedBytes(cells[k]) * 4;
            delete cells[k];
          } else {
            const copied = structuredClone(cell);
            copied.rowId = sh.rowOrder[row];
            copied.columnId = sh.columnOrder[c];
            delete copied.cached;
            if (entry.negativeZeroColumns?.[zeroIndex] === c) {
              assert(
                copied.input.type === 'number' && copied.input.value === 0,
                'CORRUPT_STORAGE',
                'Invalid signed zero in sort output',
              );
              copied.input.value = -0;
              zeroIndex++;
            }
            if (copied.input.type === 'formula')
              copied.input.expression = offsetCellFormula(
                copied.input.expression,
                row - entry.row,
                0,
                !!metadata.namedRanges,
              );
            const growth =
              (encodedBytes(copied) -
                (cells[k] ? encodedBytes(cells[k]) : 0) +
                (cells[k] ? 0 : k.length + 4)) *
              4;
            cells = await pageFor(a, Math.max(0, growth));
            cells[k] = copied;
            groupedBytes += growth;
          }
        }
      }
      await flush();
      this.progress({
        phase: 'sort-output',
        completed: totalRows,
        total: totalRows,
        elapsedMs: performance.now() - stageStart,
      });
      outputComplete = true;
    } finally {
      calculator.clear();
      try {
        await this.db.write('scratch', [], [prefixRange(`${this.id}/sort`)]);
        this.stagingBytes = 0;
      } catch {
        this.poisoned = true;
        if (outputComplete)
          throw new OpenSheetError('WORKER_FAILED', 'Reopen the workbook to recover sort staging');
      }
    }
  }
  private async verifyHistoricalPage(
    address: string,
    pointer: Pointer,
    metadata: Metadata,
    signal?: AbortSignal,
  ) {
    this.check();
    signal?.throwIfAborted();
    const [sheetId, row, column] = address.split('/');
    const sheet = metadata.snapshot.sheets.find((item) => item.id === sheetId)!;
    const rows = this.axis(sheet.rowOrder),
      columns = this.axis(sheet.columnOrder);
    let page: ColumnPage;
    try {
      page = decodeBlock(await this.inflate(await this.db.readAccountedPage(pointer.id), signal));
    } catch (error) {
      signal?.throwIfAborted();
      if (!(error instanceof OpenSheetError)) throw error;
      throw new OpenSheetError(
        'CORRUPT_STORAGE',
        `Invalid historical page (${error.message}). Restore a backup.`,
      );
    }
    this.check();
    signal?.throwIfAborted();
    assert(
      page.row === +row && page.column === +column,
      'CORRUPT_STORAGE',
      'Historical page address differs',
    );
    let count = 0,
      retained = 0,
      lowRows = 0,
      highRows = 0,
      columnMask = 0;
    const styles = new Set<string>();
    for (const cell of page.records()) {
      assert(
        rows.get(cell.rowId) !== undefined && columns.get(cell.columnId) !== undefined,
        'CORRUPT_STORAGE',
        'Historical page contains a cell outside the sheet axes',
      );
      if (cell.styleId !== undefined) {
        assert(
          Object.hasOwn(metadata.snapshot.styles, cell.styleId),
          'CORRUPT_STORAGE',
          'Historical page references an unknown style',
        );
        styles.add(cell.styleId);
      }
      retained++;
      if (cell.input.type !== 'blank') count++;
      const rowBit = cell.rowId % BLOCK_ROWS;
      if (rowBit < 32) lowRows |= 1 << rowBit;
      else highRows |= 1 << (rowBit - 32);
      columnMask |= 1 << cell.columnId % BLOCK_COLUMNS;
    }
    const rowMask = (BigInt(highRows >>> 0) << 32n) | BigInt(lowRows >>> 0);
    assert(
      retained > 0 &&
        count === pointer.count &&
        (pointer.rowMask === undefined || BigInt(`0x${pointer.rowMask}`) === rowMask) &&
        (pointer.columnMask === undefined || pointer.columnMask === columnMask >>> 0) &&
        (pointer.styles === undefined ||
          (styles.size === pointer.styles.length &&
            pointer.styles.every((style) => styles.delete(style)))),
      'CORRUPT_STORAGE',
      'Historical page differs from its directory entry',
    );
    this.cache.set(pointer.id, page, page.bytes);
    return page;
  }

  async verifyHistory(revision: number, backup?: Blob) {
    return (await this.auditHistory(this.id, revision, backup)).verification;
  }

  private async auditHistory(
    workbookId: string,
    revision: number,
    backup?: Blob,
    upgradeToNamedRanges = false,
  ) {
    this.check();
    const stored = await this.db.get<Head>('heads', workbookId);
    this.check();
    assert(
      stored?.revision === revision,
      'REVISION_CONFLICT',
      'Workbook changed before history verification',
    );
    const signature = JSON.stringify(stored);
    const stable = async () => {
      const current = await this.db.get<Head>('heads', workbookId);
      assert(
        JSON.stringify(current) === signature,
        'REVISION_CONFLICT',
        'Workbook changed during history verification',
      );
    };
    // Keep the reconstructed directory, metadata and reference counts private to the audit.
    // The detached engine shares the read connection and never opens, closes or writes it.
    const reader = new Engine(this.db, workbookId, 0);
    const controller = new AbortController();
    this.historyAudit = controller;
    let pageChecks = 0;
    const checkedPages = new Set<string>();
    const audit: HistoryAudit = {
      signal: controller.signal,
      pages: async (blocks, metadata, addresses, compare) => {
        for (const address of addresses) {
          const pointer = blocks[address];
          if (!pointer) continue;
          const page = await reader.verifyHistoricalPage(
            address,
            pointer,
            metadata,
            controller.signal,
          );
          if (compare) await compare(address, page);
          checkedPages.add(pointer.id);
          if (++pageChecks % 64 === 0)
            this.progress({ phase: 'verify-history', completed: pageChecks });
        }
      },
    };
    try {
      reader.head = await reader.restoreHead(stored);
      reader.metadata = await reader.readMetadata(reader.head.meta);
      reader.checkDirectorySheets();
      const addresses = Object.keys(reader.head.blocks);
      let compare;
      if (backup !== undefined) {
        const file = encodeWorkbookFile({ ...reader.metadata.snapshot, revision });
        const { ids, validation, conditionalFormats, namedRanges } =
          reader.exportNativeMetadata(revision);
        file.styles = ids.map((id) => reader.metadata.snapshot.styles[id]);
        const expected = withNativeMetadata(file, validation, conditionalFormats, namedRanges);
        const comparePage = await openMigrationBackup(
          backup,
          expected,
          addresses.length,
          new Map(ids.map((id, index) => [id, `s${index}`])),
          reader.metadata.importRevision === revision,
          controller.signal,
        );
        compare = comparePage;
        if (upgradeToNamedRanges && !namedRanges) {
          const checkpoint = verificationYield(controller.signal);
          for (const rules of Object.values(validation ?? {}))
            for (const { id, rule } of rules)
              if (rule.kind === 'formula') {
                await checkpoint();
                requireUnchangedFormulaOnNamedUpgrade(
                  rule.expression,
                  () => `validation rule ${id}`,
                );
              }
          for (const rules of Object.values(conditionalFormats ?? {}))
            for (const { id, condition } of rules)
              if (condition.kind === 'formula') {
                await checkpoint();
                requireUnchangedFormulaOnNamedUpgrade(
                  condition.expression,
                  () => `conditional format rule ${id}`,
                );
              }
          compare = async (address: string, page: ColumnPage) => {
            await comparePage(address, page);
            for (const { input, rowId, columnId } of page.records())
              if (input.type === 'formula') {
                await checkpoint();
                requireUnchangedFormulaOnNamedUpgrade(input.expression, () => {
                  const sheet = reader.metadata.snapshot.sheets.find(({ id }) =>
                    address.startsWith(`${id}/`),
                  )!;
                  const row = reader.axis(sheet.rowOrder).get(rowId)!;
                  const column = reader.axis(sheet.columnOrder).get(columnId)!;
                  return `${sheet.name}!${cellAddress(row, column)}`;
                });
              }
          };
        }
      }
      await audit.pages(reader.head.blocks, reader.metadata, addresses, compare);
      await reader.initializeReferences(audit);
      controller.signal.throwIfAborted();
      await this.db.recordSizes(
        [...reader.references.keys()].filter((id) => !checkedPages.has(id)),
      );
      controller.signal.throwIfAborted();
      await stable();
      controller.signal.throwIfAborted();
      this.progress({ phase: 'verify-history', completed: pageChecks });
      return {
        sourceHead: { id: workbookId, signature },
        verification: {
          revision,
          undoEntries: reader.head.past.length,
          redoEntries: reader.head.future.length,
          pageChecks,
        },
      };
    } catch (error) {
      controller.signal.throwIfAborted();
      await stable();
      throw error;
    } finally {
      this.historyAudit = undefined;
    }
  }
  async history(redo: boolean) {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    this.cancelled = false;
    this.changed.clear();
    const next = {
        ...this.head,
        blocks: { ...this.head.blocks },
        past: [...this.head.past],
        future: [...this.head.future],
      },
      from = redo ? next.future : next.past,
      to = redo ? next.past : next.future;
    const id = from.pop();
    if (!id) return { view: this.view(), commit: undefined };
    const h = this.histories.get(id) ?? (await this.readHistory(id));
    assert(h, 'CORRUPT_STORAGE', 'Missing history');
    assert(
      this.head.meta === (redo ? h.before : h.after) &&
        h.changes.every(([address, before, after]) => {
          const current = Object.hasOwn(this.head.blocks, address)
            ? this.head.blocks[address]
            : undefined;
          return this.samePointer(current, redo ? before : after);
        }),
      'CORRUPT_STORAGE',
      'Workbook history does not match the current revision; restore a backup',
    );
    for (const [a, before, after] of h.changes) {
      this.changed.add(a);
      const p = redo ? after : before;
      if (p) next.blocks[a] = p;
      else delete next.blocks[a];
    }
    next.meta = redo ? h.after : h.before;
    next.revision++;
    to.push(id);
    next.historyBytes += redo ? h.bytes : -h.bytes;
    const metadata = {
      ...(next.meta === this.head.meta ? this.metadata : await this.readMetadata(next.meta)),
    };
    // Historical pages and metadata must agree before the new head is published.
    this.checkDirectorySheets(next, metadata);
    for (const [address, before, after] of h.changes) {
      const pointer = redo ? after : before;
      if (pointer && !this.samePointer(pointer, this.head.blocks[address]))
        await this.verifyHistoricalPage(address, pointer, metadata);
    }
    await this.filters(next, metadata);
    this.allocations = [];
    this.allocated.clear();
    try {
      await this.publish(next, metadata, next.meta === this.head.meta ? h.ranges : undefined);
    } catch (error) {
      // Reclaim staged directories after a failed head write. A poisoned engine
      // may already have committed the head, so cleanup defers to reopen.
      await this.cleanup(this.allocations);
      throw error;
    }
    return {
      view: this.view(),
      commit: {
        commandId: uid('cmd'),
        previousRevision: next.revision - 1,
        revision: next.revision,
        source: redo ? 'redo' : 'undo',
        commands: [],
        changedRanges: h.ranges,
      } as Commit,
    };
  }
  async search(
    sheetId: string,
    query: string,
    after = -1,
    cooperative = false,
    direction: 'next' | 'previous' = 'next',
    rangeInput?: Rect,
    caseSensitive = false,
    wholeCell = false,
    visibleOnly = false,
    formulasOnly = false,
  ) {
    this.check();
    validateSearchArguments(
      sheetId,
      query,
      after,
      direction,
      caseSensitive,
      wholeCell,
      visibleOnly,
      formulasOnly,
    );
    assert(
      typeof cooperative === 'boolean',
      'INVALID_ARGUMENT',
      'Invalid search cancellation mode',
    );
    const sh = this.metadata.snapshot.sheets.find((s) => s.id === sheetId);
    assert(sh, 'INVALID_ARGUMENT', 'Unknown search sheet');
    const range = validateSearchRange(rangeInput);
    if (range) checkBounds(sh, range);
    const scope = range
      ? `${range.startRow}:${range.endRow}:${range.startColumn}:${range.endColumn}`
      : '';
    const q = caseSensitive ? query : query.toLowerCase();
    const reverse = direction === 'previous';
    const precedes = (a: number, b: number) => (reverse ? a > b : a < b);
    const width = sh.columnOrder.length;
    const toResult = (position: number | undefined, count: number) => ({
      match:
        position === undefined
          ? undefined
          : { row: Math.floor(position / width), column: position % width },
      count,
    });
    const head = this.head;
    const metadata = this.metadata;
    const cached = this.searchResults.get(head);
    if (
      cached?.sheetId === sheetId &&
      cached.query === q &&
      cached.scope === scope &&
      cached.caseSensitive === caseSensitive &&
      cached.wholeCell === wholeCell &&
      cached.visibleOnly === visibleOnly &&
      cached.formulasOnly === formulasOnly
    ) {
      const { positions } = cached;
      let low = 0,
        high = positions.length;
      while (low < high) {
        const mid = (low + high) >>> 1;
        if (reverse ? positions[mid] < after : positions[mid] <= after) low = mid + 1;
        else high = mid;
      }
      return toResult(
        reverse ? (positions[low - 1] ?? positions.at(-1)) : (positions[low] ?? positions[0]),
        positions.length,
      );
    }
    let positions: number[] | undefined = q.length <= 1024 ? [] : undefined;
    const isVisible = visibleOnly
      ? searchVisibility(
          sh,
          Object.hasOwn(metadata.filtered, sheetId) ? metadata.filtered[sheetId] : [],
        )
      : undefined;
    // A zero-cache search would otherwise reread the same page for every
    // reference and persisted AST in a formula chain. Keep at most one
    // bounded page for this operation; it never enters the persistent cache.
    const page: StagedReadPage = {};
    const calculator = formulasOnly
      ? undefined
      : this.calculator.cacheBudget
        ? this.calculator
        : new AsyncCalculation(
            (id, row, column) => this.stagedCell(id, row, column, head, metadata, page),
            (name) =>
              metadata.snapshot.sheets.find(
                (item) => item.name.toLowerCase() === name.toLowerCase(),
              )?.id,
            0,
            async (id, row, column) => {
              const sheet = metadata.snapshot.sheets.find((item) => item.id === id)!;
              const rowId = sheet.rowOrder[row],
                columnId = sheet.columnOrder[column];
              return (await this.stagedPage(blockAddress(id, rowId, columnId), head, page))
                .dependencies[key(rowId, columnId)] as AST | null | undefined;
            },
            () => metadata.snapshot.dateSystem,
            () => this.check(),
            undefined,
            nameBinder(metadata),
          );
    const calculate = calculator?.readSession(this.calculator.cacheBudget ? 0 : 16 * 1024);
    let wrap: number | undefined,
      next: number | undefined,
      count = 0;
    const rows = this.axis(sh.rowOrder),
      cols = this.axis(sh.columnOrder);
    const smallScope = range && this.smallRangePages(sh, range, head);
    const direct = smallScope?.addresses;
    const rowScope =
      smallScope?.rows ??
      (range && this.blockAxisScope(sh.rowOrder, range.startRow, range.endRow, BLOCK_ROWS)?.pages);
    const columnScope =
      smallScope?.columns ??
      (range &&
        this.blockAxisScope(sh.columnOrder, range.startColumn, range.endColumn, BLOCK_COLUMNS)
          ?.pages);
    let visited = 0,
      visitedAddresses = 0,
      textUnits = 0;
    for (const a of direct ?? Object.keys(head.blocks)) {
      if (cooperative && !direct && ++visitedAddresses % DIRECTORY_YIELD_ENTRIES === 0) {
        await yieldToTask();
        this.check();
      }
      if (a.startsWith(`${sheetId}/`)) {
        if (!direct && (rowScope || columnScope)) {
          const [, rowPage, columnPage] = a.split('/');
          if (
            (rowScope && !rowScope.has(Number(rowPage))) ||
            (columnScope && !columnScope.has(Number(columnPage)))
          )
            continue;
        }
        for (const cell of (await this.block(a)).records()) {
          if (cooperative && ++visited % 16384 === 0) {
            await new Promise<void>((resolve) => setTimeout(resolve, 0));
            textUnits = 0;
          }
          this.check();
          const row = rows.get(cell.rowId)!,
            column = cols.get(cell.columnId)!;
          if (
            range &&
            (row < range.startRow ||
              row >= range.endRow ||
              column < range.startColumn ||
              column >= range.endColumn)
          )
            continue;
          if (isVisible && !isVisible(row, column)) continue;
          let candidate: string;
          if (!calculate) {
            if (cell.input.type !== 'formula') continue;
            candidate = `=${cell.input.expression}`;
          } else {
            const value =
              cell.input.type === 'formula'
                ? await calculate(sheetId, row, column)
                : scalarValue(cell.input);
            assert(
              !(value && typeof value === 'object' && value.error === '#LIMIT!'),
              'LIMIT_EXCEEDED',
              'Search calculation exceeded its work budget',
            );
            candidate =
              value &&
              typeof value === 'object' &&
              cell.cached &&
              this.head.revision === this.metadata.importRevision
                ? formatValue(
                    scalarValue(cell.cached),
                    cell.numberFormat,
                    this.metadata.snapshot.dateSystem,
                  ) + ' †'
                : formatValue(
                    value,
                    cell.numberFormat ??
                      this.metadata.snapshot.styles[cell.styleId ?? '']?.numberFormat,
                    this.metadata.snapshot.dateSystem,
                  );
          }
          // Long strings can monopolize a Worker even when fewer than 16,384
          // records are scanned. Yield before normalizing the next large batch.
          if (cooperative) {
            textUnits += candidate.length;
            if (textUnits >= SCAN_YIELD_TEXT_UNITS) {
              textUnits = 0;
              await new Promise<void>((resolve) => setTimeout(resolve, 0));
              this.check();
            }
          }
          const text = caseSensitive ? candidate : candidate.toLowerCase();
          if (wholeCell ? text !== q : !text.includes(q)) continue;
          count++;
          const position = row * width + column;
          if (positions) {
            if (positions.length === 16384) positions = undefined;
            else positions.push(position);
          }
          if (wrap === undefined || precedes(position, wrap)) wrap = position;
          if (precedes(after, position) && (next === undefined || precedes(position, next)))
            next = position;
        }
      }
    }
    this.check();
    // Row-major positions fit uint32 under the workbook dimension limits.
    if (positions && this.head === head && !calculate?.usedClock())
      this.searchResults.set(head, {
        sheetId,
        query: q,
        scope,
        caseSensitive,
        wholeCell,
        visibleOnly,
        formulasOnly,
        positions: Uint32Array.from(positions).sort(),
      });
    return toResult(next ?? wrap, count);
  }
  async clear() {
    assert(this.writer, 'READ_ONLY', 'Workbook is open in another tab');
    await this.db.deleteWorkbook(this.id, prefixRange(this.id));
    this.pendingValidationWarning = undefined;
    this.cache.clear();
  }
  close() {
    const released = this.releaseWriter();
    this.db.close();
    this.cache.clear();
    this.seen.clear();
    this.pendingValidationWarning = undefined;
    return released;
  }
}
// Stateless fixed-seed generation allows exact validation without retaining the fixture.
export function fixtureValue(n: number): number | string | boolean {
  let x = (Math.imul(n + 1, 1664525) + 1013904223) >>> 0;
  if (n % 10 < 6) return n === 0 ? 0 : x / 1000;
  if (n % 10 === 9) return ((n / 10) | 0) % 2 === 1;
  let text = '';
  for (let i = 0; i < 32; i++) {
    x = (Math.imul(x, 1664525) + 1013904223) >>> 0;
    text += String.fromCharCode(33 + (x % 94));
  }
  return text;
}
