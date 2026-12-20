import { freeze } from 'immer';
import { validateSearchArguments, validateSearchRange } from './search-validation.js';
import { searchVisibility } from './search-visibility.js';
import { validateScanRange } from './scan-range.js';
import { validateNavigationArguments } from './navigation-validation.js';
import { fillDirection } from './fill-direction.js';
import { formatValue } from './format.js';
import {
  encodeWorkbookFile,
  encodeFileCells,
  decodeFileMetadata,
  workbookFileSchema,
  type WorkbookFile,
} from './file-codec.js';
import { decodeBlock, encodeNativeExportPage, type EncodedBlock } from './block-codec.js';
import { writeBinary } from './binary-file.js';
import { validateCommand } from './commands.js';
import { commandEnvelopeSignature } from './commands/envelope-signature.js';
import { moveSheetInOrder } from './commands/sheets.js';
import { createSheet, createSnapshot, checkBounds } from './model.js';
import { Sheet } from './sheet.js';
import type { ValidationEntry } from './validation-model.js';
import type { ConditionalRule } from './conditional-format.js';
import { withNativeMetadata, type NativeWorkbookFile } from './named-range-file.js';
import type { NamedRange } from './named-range-model.js';
import { MAX_JSON_BLOCK_BYTES, MAX_JSON_METADATA_BYTES } from './json-stream.js';
import {
  BLOCK_ROWS,
  BLOCK_COLUMNS,
  ByteCache,
  Database,
  encodedBytes,
  prefixRange,
  requestWorkbookWriter,
  workbookStorageKey,
} from './storage.js';
import {
  blockAddress,
  type CompactionTiming,
  type EngineView,
  type Progress,
  type ReadTiming,
} from './engine.js';
import {
  assert,
  LIMITS,
  key,
  OpenSheetError,
  scalarValue,
  uid,
  type CellRecord,
  type CellInput,
  type CellStyle,
  type CellValue,
  type Command,
  type CommandEnvelope,
  type Commit,
  type Rect,
  type Selection,
  type SheetSnapshot,
  type WorkbookSnapshot,
} from './types.js';

function notifyObserver<T extends unknown[]>(observer: (...args: T) => unknown, ...args: T) {
  try {
    const result = observer(...args);
    if (result && typeof (result as PromiseLike<unknown>).then === 'function')
      void Promise.resolve(result).catch((error) => console.error(error));
  } catch (error) {
    console.error(error);
  }
}
function requestedCancellation(error: unknown, signal?: AbortSignal) {
  return signal?.aborted === true && error instanceof OpenSheetError && error.code === 'ABORTED';
}
function pendingValidationReview(error: unknown) {
  return error instanceof OpenSheetError && error.code === 'VALIDATION_WARNING';
}
function validateAbortSignal(signal: unknown, message: string) {
  const candidate = signal as AbortSignal | null | undefined;
  assert(
    candidate === undefined ||
      (candidate !== null &&
        typeof candidate === 'object' &&
        typeof candidate.aborted === 'boolean' &&
        typeof candidate.addEventListener === 'function' &&
        typeof candidate.removeEventListener === 'function'),
    'INVALID_ARGUMENT',
    message,
  );
}
export interface OperationTiming {
  method: string;
  queueMs: number;
  executionMs: number;
  roundTripMs: number;
  activeAtArrival: string;
  activeReadAtArrival?: 'range' | 'viewport';
  readKind?: 'range' | 'viewport';
  queuedAhead: number;
  read?: ReadTiming;
}
export interface WorkbookOptions {
  database?: string;
  budgetBytes?: number;
  preserveOrphans?: boolean;
  cacheBytes?: number;
  viewportCacheBytes?: number;
  workerFactory?: () => Worker;
  operationTimeoutMs?: number;
  onProgress?: (progress: Progress) => void;
  onOperationTiming?: (timing: OperationTiming) => void;
  onCompactionTiming?: (timing: CompactionTiming) => void;
}
export type RangeData = {
  sheetId: string;
  range: Rect;
  cells: Record<string, CellRecord>;
  calculated: Record<string, CellValue>;
  display: Record<string, string>;
  revision: number;
};
export type CellField = 'input' | 'value' | 'display' | 'style' | 'numberFormat' | 'note' | 'link';
export type CellData = {
  row: number;
  column: number;
  input?: CellInput;
  value?: CellValue;
  display?: string;
  style?: CellStyle;
  numberFormat?: string;
  note?: string;
  link?: CellRecord['link'];
};
export type CellCursor = {
  revision: number;
  metadataId: string;
  sheetId: string;
  address: string;
  offset: number;
  range?: Rect;
};
type CommandAxisState = { rows: number; columns: number; nextRowId: number; nextColumnId: number };
export type PersistenceState = {
  state: 'saving' | 'saved' | 'failed' | 'read-only';
  pending: number;
  acknowledgeable: boolean;
  error?: { code?: string; message: string };
};
export class Workbook {
  private worker: Worker;
  private initial: Promise<this>;
  private view!: EngineView;
  private pending = new Map<
    number,
    {
      resolve(value: any): void;
      reject(error: unknown): void;
      timer: ReturnType<typeof setTimeout>;
      method: string;
      sentAt?: number;
    }
  >();
  private nextId = 0;
  private disposed = false;
  private cache: ByteCache<RangeData>;
  private loading = new Map<string, Promise<boolean>>();
  private listeners = new Map<(commit: Commit) => void, () => void>();
  private progressListeners = new Set<(progress: Progress) => void>();
  private dataListeners = new Set<() => void>();
  private disposeListeners = new Set<() => void>();
  private persistenceListeners = new Set<(state: PersistenceState) => void>();
  private pendingWrites = 0;
  private writeFailure?: unknown;
  private batch?: Command[];
  private stagedSheets?: Map<string, SheetSnapshot>;
  private stagedAxes?: Map<string, CommandAxisState>;
  private stagedNames?: Map<string, string>;
  private stagedSheetOrder?: string[];
  private transactionRunning = false;
  private importRunning = false;
  private generateRunning = false;
  private poisoned = false;
  private expired = false;
  private transactionCancelled = false;
  private readOnly = false;
  private writer = false;
  private channel?: BroadcastChannel;
  private remoteRefreshTimer?: ReturnType<typeof setTimeout>;
  private remoteRefreshing = false;
  private remoteRefreshAgain = false;
  private deleting = false;
  private readonly refreshOnVisible = () => {
    if (typeof document === 'undefined' || document.visibilityState === 'visible')
      this.refreshRemote();
  };
  private seen: ByteCache<{ signature: string; commit?: Commit }>;
  readonly id: string;
  constructor(
    snapshot?: WorkbookFile,
    private options: WorkbookOptions = {},
    id = snapshot?.workbookId ?? uid('wb'),
  ) {
    assert(
      options.cacheBytes === undefined ||
        (Number.isSafeInteger(options.cacheBytes) && options.cacheBytes >= 0),
      'INVALID_ARGUMENT',
      'Invalid worker cache budget',
    );
    assert(
      options.preserveOrphans === undefined || typeof options.preserveOrphans === 'boolean',
      'INVALID_ARGUMENT',
      'Invalid orphan-preservation option',
    );
    assert(
      options.viewportCacheBytes === undefined ||
        (Number.isSafeInteger(options.viewportCacheBytes) && options.viewportCacheBytes >= 0),
      'INVALID_ARGUMENT',
      'Invalid viewport cache budget',
    );
    let workerAvailable = false;
    if (!options.workerFactory) {
      try {
        workerAvailable = typeof Worker === 'function';
      } catch {
        // Access itself can be denied in restricted browser contexts.
      }
    }
    assert(
      options.workerFactory || workerAvailable,
      'WORKER_UNAVAILABLE',
      'A browser Worker or injected workerFactory is required',
    );
    if (!options.workerFactory && typeof window !== 'undefined') {
      let opaqueOrigin = false;
      try {
        opaqueOrigin = globalThis.origin === 'null';
      } catch {
        // The normal storage and Worker checks still report denied access.
      }
      assert(
        !opaqueOrigin,
        'STORAGE_UNAVAILABLE',
        'This frame has an opaque origin and cannot safely use local workbook storage; open the app directly over HTTPS or localhost, or use a trusted same-origin frame',
      );
    }
    let Channel: typeof BroadcastChannel | undefined;
    try {
      const candidate = globalThis.BroadcastChannel;
      if (typeof candidate === 'function') Channel = candidate;
    } catch {
      // Access itself can be denied in restricted browser contexts.
    }
    assert(
      Channel,
      'BROADCAST_CHANNEL_UNAVAILABLE',
      'BroadcastChannel is required for workbook revision coordination; use a supported browser or inject a compatible runtime',
    );
    if (!options.workerFactory && typeof window !== 'undefined') {
      let storageAvailable = false;
      try {
        storageAvailable = typeof globalThis.indexedDB?.open === 'function';
      } catch {
        // Access itself can be denied in restricted browser contexts.
      }
      assert(
        storageAvailable,
        'STORAGE_UNAVAILABLE',
        'IndexedDB is required for local persistence; enable site storage or use a supported browser',
      );
      let locksAvailable = false;
      try {
        locksAvailable =
          typeof navigator !== 'undefined' && typeof navigator.locks?.request === 'function';
      } catch {
        // A restricted context can deny access to the Web Locks property itself.
      }
      assert(
        locksAvailable,
        'WEB_LOCKS_UNAVAILABLE',
        'Web Locks is required for safe multi-tab editing; open this app over HTTPS or localhost in a supported browser',
      );
    }
    this.id = id;
    const cacheBudget = options.viewportCacheBytes ?? 8 * 1024 * 1024;
    const retryBytes = Math.min(512 * 1024, Math.floor(cacheBudget / 16));
    this.seen = new ByteCache(retryBytes);
    this.cache = new ByteCache(cacheBudget - retryBytes);
    let channel: BroadcastChannel;
    try {
      channel = new Channel(workbookStorageKey(options.database ?? 'opensheet', id));
    } catch (error) {
      if (
        error instanceof Error &&
        (error.name === 'SecurityError' || error.name === 'NotAllowedError')
      )
        throw new OpenSheetError(
          'BROADCAST_CHANNEL_UNAVAILABLE',
          'BroadcastChannel access was denied; enable site storage or use a supported browser and reopen the workbook',
        );
      throw error;
    }
    try {
      const injectedWorker = options.workerFactory?.();
      if (injectedWorker != null) {
        this.worker = injectedWorker;
      } else {
        try {
          this.worker = new Worker(new URL('./engine.worker.js', import.meta.url), {
            type: 'module',
          });
        } catch (error) {
          if (
            error instanceof Error &&
            (error.name === 'SecurityError' || error.name === 'NotAllowedError')
          )
            throw new OpenSheetError(
              'WORKER_UNAVAILABLE',
              'Worker creation was denied; check the site security policy and allow module Workers, then reopen the workbook',
            );
          throw error;
        }
      }
    } catch (error) {
      try {
        channel.close();
      } catch {
        // Preserve the startup error even if the host's channel cleanup fails.
      }
      throw error;
    }
    this.channel = channel;
    this.worker.onmessage = (event) => {
      const message = event.data;
      if (message.storage) {
        if (this.view) {
          this.view.bytes = message.storage.bytes;
          this.view.cacheBytes = message.storage.cacheBytes;
        }
        return;
      }
      if (message.compactionTiming) {
        if (options.onCompactionTiming)
          notifyObserver(options.onCompactionTiming.bind(options), message.compactionTiming);
        return;
      }
      if (message.progress) {
        const task = this.pending.get(message.requestId);
        if (task) {
          clearTimeout(task.timer);
          task.timer = setTimeout(() => {
            this.pending.delete(message.requestId);
            task.reject(
              new OpenSheetError('WORKER_TIMEOUT', 'Worker stopped reporting import progress'),
            );
            this.terminateFailedWorker();
            this.fail(
              new OpenSheetError(
                'WORKER_FAILED',
                'Worker stopped responding; reopen the last committed workbook',
              ),
            );
          }, this.options.operationTimeoutMs ?? 60000);
        }
        if (options.onProgress) notifyObserver(options.onProgress.bind(options), message.progress);
        for (const listener of this.progressListeners) notifyObserver(listener, message.progress);
        return;
      }
      const task = this.pending.get(message.id);
      if (!task) return;
      this.pending.delete(message.id);
      clearTimeout(task.timer);
      if (task.sentAt !== undefined && message.timing && options.onOperationTiming) {
        notifyObserver(options.onOperationTiming.bind(options), {
          method: task.method,
          queueMs: message.timing.queueMs,
          executionMs: message.timing.executionMs,
          roundTripMs: performance.now() - task.sentAt,
          activeAtArrival: message.timing.activeAtArrival,
          ...(message.timing.activeReadAtArrival
            ? { activeReadAtArrival: message.timing.activeReadAtArrival }
            : {}),
          ...(message.timing.readKind ? { readKind: message.timing.readKind } : {}),
          queuedAhead: message.timing.queuedAhead,
          ...(message.timing.read ? { read: message.timing.read } : {}),
        });
      }
      if (message.error) {
        const error = new OpenSheetError(
          message.error.code,
          message.error.message,
          message.error.details,
        );
        task.reject(error);
        if (error.code === 'WORKER_FAILED') {
          this.terminateFailedWorker();
          this.fail(error);
        }
      } else task.resolve(message.result);
    };
    this.worker.onerror = (event) => {
      this.terminateFailedWorker();
      const message = this.view
        ? event.message || 'Storage worker failed'
        : `Storage worker failed to start; check the Worker asset path and site security policy, then reopen the workbook${event.message ? `: ${event.message}` : ''}`;
      this.fail(new OpenSheetError('WORKER_FAILED', message));
    };
    this.worker.onmessageerror = () => {
      this.terminateFailedWorker();
      this.fail(new OpenSheetError('WORKER_FAILED', 'Invalid worker response'));
    };
    this.initial = this.rpc('open', [
      id,
      snapshot,
      {
        database: options.database,
        budgetBytes: options.budgetBytes,
        preserveOrphans: options.preserveOrphans,
        operationTiming: !!options.onOperationTiming,
        compactionTiming: !!options.onCompactionTiming,
        cacheBytes: options.cacheBytes,
      },
    ])
      .then(async ({ view, writer }) => {
        if (this.disposed)
          throw new OpenSheetError('DISPOSED', 'Workbook closed during initialization');
        this.adopt(view);
        this.writer = writer;
        channel.onmessage = (event) => {
          if (event.data?.deleted === true) void this.checkRemoteDeletion();
          else this.refreshRemote();
        };
        if (typeof window !== 'undefined') window.addEventListener('focus', this.refreshOnVisible);
        if (typeof document !== 'undefined')
          document.addEventListener('visibilitychange', this.refreshOnVisible);
        // Subscribe before checking again, so a commit during initial open is not missed.
        if (!writer) {
          const latest = await this.rpc('reloadIfChanged');
          if (latest && latest.revision >= this.revision) this.adopt(latest);
        }
        return this;
      })
      .catch((error) => {
        try {
          this.dispose();
        } catch (cleanupError) {
          try {
            console.error(cleanupError);
          } catch {
            // Preserve the initialization failure.
          }
        }
        throw error;
      });
  }
  private async checkRemoteDeletion() {
    if (this.disposed || this.deleting || this.writer || this.failure) return;
    try {
      const exists = await this.rpc('headExists');
      if (this.disposed || this.writer || this.failure) return;
      if (exists) {
        this.refreshRemote();
        return;
      }
      this.failRemote(
        new OpenSheetError('WORKBOOK_DELETED', 'This workbook was deleted in another tab'),
      );
    } catch (error) {
      if (!this.disposed && !this.writer && !this.failure) this.failRemote(error);
    }
  }
  private failRemote(error: unknown) {
    this.cache.clear();
    this.fail(error);
    for (const listener of this.dataListeners) notifyObserver(listener);
  }
  private adoptRemote(view: EngineView | undefined) {
    if (this.disposed || this.writer || this.failure || !view) return;
    const previousRevision = this.revision;
    if (view.revision <= previousRevision) return;
    this.adopt(view);
    this.emit({
      commandId: uid('remote'),
      previousRevision,
      revision: this.revision,
      source: 'remote',
      commands: [],
      changedRanges: [],
    });
  }
  private refreshRemote() {
    if (this.disposed || this.deleting || this.writer || this.failure) return;
    if (this.remoteRefreshing || this.remoteRefreshTimer) {
      this.remoteRefreshAgain = true;
      return;
    }
    this.remoteRefreshing = true;
    void this.rpc('reloadIfChanged')
      .then((view) => this.adoptRemote(view))
      .catch((error) => {
        if (this.disposed || this.writer || this.failure) return;
        if (error?.code === 'REVISION_CONFLICT') {
          if (!this.remoteRefreshTimer)
            this.remoteRefreshTimer = setTimeout(() => {
              this.remoteRefreshTimer = undefined;
              this.remoteRefreshAgain = false;
              this.refreshRemote();
            }, 100);
        } else {
          this.remoteRefreshAgain = false;
          this.failRemote(error);
        }
      })
      .finally(() => {
        this.remoteRefreshing = false;
        if (this.remoteRefreshAgain && !this.remoteRefreshTimer) {
          this.remoteRefreshAgain = false;
          this.refreshRemote();
        }
      });
  }
  private terminateFailedWorker() {
    try {
      this.worker.terminate();
    } catch (error) {
      try {
        console.error(error);
      } catch {
        // Termination and logging must not mask the worker failure or a committed result.
      }
    }
  }
  private failure?: unknown;
  private fail(error: unknown) {
    this.failure = error;
    for (const p of this.pending.values()) {
      clearTimeout(p.timer);
      p.reject(error);
    }
    this.pending.clear();
    this.emitPersistence();
  }
  private rpc(
    method: string,
    args: unknown[] = [],
    transfer: Transferable[] = [],
    signal?: AbortSignal,
  ): Promise<any> {
    assert(!this.disposed, 'DISPOSED', 'Workbook is disposed');
    assert(!this.deleting || method === 'clear', 'BUSY', 'Workbook deletion is in progress');
    if (this.failure) return Promise.reject(this.failure);
    if (signal?.aborted)
      return Promise.reject(new OpenSheetError('ABORTED', 'Operation cancelled'));
    const id = ++this.nextId;
    // Bind metadata elision to what this caller actually held when it sent the request.
    const knownView = this.view;
    const cancel = () => this.worker.postMessage({ id: 0, method: 'cancelRequest', args: [id] });
    const write = [
      'execute',
      'confirmValidationWarning',
      'history',
      'generate',
      'importJSON',
      'importBinary',
      'importMigrationBackup',
    ].includes(method);
    if (write) {
      this.pendingWrites++;
    }
    const request = new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(
          new OpenSheetError('WORKER_TIMEOUT', `Worker request ${method} exceeded its time budget`),
        );
        this.terminateFailedWorker();
        this.fail(
          new OpenSheetError(
            'WORKER_FAILED',
            'Storage worker stopped responding; reopen the last committed workbook',
          ),
        );
      }, this.options.operationTimeoutMs ?? 60000);
      this.pending.set(id, {
        resolve,
        reject,
        timer,
        method,
        sentAt: this.options.onOperationTiming ? performance.now() : undefined,
      });
      try {
        this.worker.postMessage({ id, method, args, metadataId: knownView?.metadataId }, transfer);
        signal?.addEventListener('abort', cancel, { once: true });
        if (signal?.aborted) cancel();
      } catch (error) {
        this.pending.delete(id);
        clearTimeout(timer);
        reject(error);
      }
    });
    // Submit before notifying synchronous observers, which may issue another write.
    if (write) this.emitPersistence();
    const result = (
      signal
        ? request.then(
            (value) => {
              signal.removeEventListener('abort', cancel);
              return value;
            },
            (error) => {
              signal.removeEventListener('abort', cancel);
              throw error;
            },
          )
        : request
    ).then((value) => {
      if (knownView && value && typeof value === 'object') {
        const container = value as any;
        const view = 'view' in container ? container.view : container;
        if (view && view.metadataId === knownView.metadataId && !view.file && !view.snapshot)
          view.snapshot = knownView.snapshot;
      }
      return value;
    });
    if (!write) return result;
    return result.then(
      (result) => {
        // The caller adopts the acknowledged view before clearing the pending write.
        return result;
      },
      (error) => {
        this.pendingWrites--;
        if (!requestedCancellation(error, signal) && !pendingValidationReview(error))
          this.writeFailure = error;
        this.emitPersistence();
        throw error;
      },
    );
  }
  ready() {
    return this.initial;
  }
  get revision() {
    return this.view.snapshot.revision;
  }
  get hasValidationRules(): boolean {
    return this.view.hasValidationRules === true;
  }
  get metadata() {
    assert(
      !this.disposed && !this.expired,
      'DISPOSED',
      'Workbook or transaction scope is disposed',
    );
    return this.view.snapshot;
  }
  get isReadOnly() {
    return this.readOnly || !this.writer || this.metadata.extensions['opensheet.readOnly'] === true;
  }
  get canRequestWriteLock() {
    return (
      !this.failure &&
      !this.writer &&
      !this.readOnly &&
      this.metadata.extensions['opensheet.readOnly'] !== true
    );
  }
  async tryAcquireWriteLock(): Promise<boolean> {
    assert(!this.disposed, 'DISPOSED', 'Workbook is disposed');
    if (this.failure) throw this.failure;
    assert(
      !this.readOnly && this.metadata.extensions['opensheet.readOnly'] !== true,
      'READ_ONLY',
      'Workbook is explicitly read only',
    );
    if (this.writer) return true;
    const result = await this.rpc('tryAcquireWriteLock').catch(async (error) => {
      try {
        // Recovery can fail after the Worker has loaded a newer committed head.
        this.adoptRemote(await this.rpc('reloadIfChanged'));
      } catch {
        // Preserve the original takeover error if the saved head cannot be read.
      }
      throw error;
    });
    if (!result.writer) return false;
    const previousRevision = this.revision;
    try {
      this.adopt(result.view);
    } catch (error) {
      this.terminateFailedWorker();
      this.fail(
        new OpenSheetError('WORKER_FAILED', 'Could not adopt the recovered workbook; reopen it'),
      );
      throw error;
    }
    this.writer = true;
    if (previousRevision !== this.revision) {
      this.emit({
        commandId: uid('remote'),
        previousRevision,
        revision: this.revision,
        source: 'remote',
        commands: [],
        changedRanges: [],
      });
    }
    this.emitPersistence();
    return true;
  }
  get canUndo() {
    return this.view.canUndo;
  }
  get canRedo() {
    return this.view.canRedo;
  }
  async storageStats(): Promise<{
    bytes: number;
    cacheBytes: number;
    viewportCacheBytes: number;
    budgetBytes: number;
  }> {
    return { ...(await this.rpc('stats')), viewportCacheBytes: this.cache.bytes + this.seen.bytes };
  }
  verifyHistory(options: { signal?: AbortSignal } = {}) {
    return this.verifySavedWorkbook(options);
  }
  verifyMigrationBackup(backup: Blob, options: { signal?: AbortSignal } = {}) {
    assert(
      backup instanceof Blob,
      'INVALID_ARGUMENT',
      'Migration verification requires a native backup Blob',
    );
    return this.verifySavedWorkbook(options, backup);
  }
  private async verifySavedWorkbook(
    options: { signal?: AbortSignal },
    backup?: Blob,
  ): Promise<{
    revision: number;
    undoEntries: number;
    redoEntries: number;
    pageChecks: number;
  }> {
    assert(
      options && typeof options === 'object' && !Array.isArray(options),
      'INVALID_ARGUMENT',
      'Invalid history verification options',
    );
    validateAbortSignal(options.signal, 'Invalid history verification abort signal');
    assert(
      !this.batch && !this.transactionRunning,
      'BUSY',
      'Cannot verify history during a transaction',
    );
    await this.ready();
    const revision = this.revision;
    const result = await this.rpc('verifyHistory', [revision, backup], [], options.signal);
    assert(
      revision === this.revision,
      'REVISION_CONFLICT',
      'Workbook changed during history verification',
    );
    return result;
  }
  get stats() {
    return {
      bytes: this.view.bytes,
      cacheBytes: this.view.cacheBytes,
      viewportCacheBytes: this.cache.bytes + this.seen.bytes,
      budgetBytes: this.view.budget,
    };
  }
  setReadOnly(value: boolean) {
    if (this.readOnly === value) return;
    this.readOnly = value;
    this.emitPersistence();
  }
  get persistenceState(): PersistenceState {
    const failure = this.failure ?? this.writeFailure;
    const error =
      failure === undefined
        ? undefined
        : {
            ...((failure as { code?: unknown })?.code &&
            typeof (failure as { code?: unknown }).code === 'string'
              ? { code: (failure as { code: string }).code }
              : {}),
            message: failure instanceof Error ? failure.message : String(failure),
          };
    return {
      state: error
        ? 'failed'
        : this.pendingWrites
          ? 'saving'
          : this.isReadOnly
            ? 'read-only'
            : 'saved',
      pending: this.pendingWrites,
      acknowledgeable: !this.failure && this.writeFailure !== undefined,
      ...(error ? { error } : {}),
    };
  }
  onPersistence(fn: (state: PersistenceState) => void) {
    this.persistenceListeners.add(fn);
    return () => {
      this.persistenceListeners.delete(fn);
    };
  }
  acknowledgePersistenceFailure() {
    assert(!this.disposed, 'DISPOSED', 'Workbook is disposed');
    this.writeFailure = undefined;
    this.emitPersistence();
  }
  private emitPersistence() {
    if (this.disposed || !this.view || !this.persistenceListeners.size) return;
    for (const listener of this.persistenceListeners) {
      try {
        notifyObserver(listener, this.persistenceState);
      } catch (error) {
        console.error(error);
      }
    }
  }
  getSheets() {
    return (this.stagedSheetOrder ?? this.metadata.sheetOrder).map((id) => new Sheet(this, id));
  }
  getSheetById(id: string) {
    return (this.stagedSheetOrder ?? this.metadata.sheetOrder).includes(id)
      ? new Sheet(this, id)
      : undefined;
  }
  getSheetByName(name: string) {
    return this.getSheets().find((s) => s.name.toLowerCase() === name.toLowerCase());
  }
  sheetData(id: string) {
    const sh = this.metadata.sheets.find((s) => s.id === id) ?? this.stagedSheets?.get(id);
    assert(sh, 'INVALID_ARGUMENT', 'Unknown sheet');
    return sh;
  }
  /** @internal Names used for commands and lookups inside a transaction. */
  sheetCommandName(id: string): string {
    const sheet = this.sheetData(id);
    return this.stagedNames?.get(id) ?? sheet.name;
  }
  /** @internal Dimensions and ID counters for commands; reads use committed sheetData. */
  sheetCommandState(id: string): CommandAxisState {
    const committed = this.sheetData(id);
    const source = this.stagedSheets?.get(id) ?? committed;
    return (
      this.stagedAxes?.get(id) ?? {
        rows: source.rowOrder.length,
        columns: source.columnOrder.length,
        nextRowId: source.nextRowId,
        nextColumnId: source.nextColumnId,
      }
    );
  }
  /** @internal Whether commands are being collected by a transaction scope. */
  get isTransactionScope() {
    return !!this.batch;
  }
  getStyle(id?: string) {
    return id ? { ...this.metadata.styles[id] } : {};
  }
  usedRange(id: string) {
    return Object.hasOwn(this.view.used, id) ? this.view.used[id] : undefined;
  }
  filteredRows(id: string) {
    return Object.hasOwn(this.view.filtered, id) ? this.view.filtered[id] : [];
  }
  /** @internal Cell visibility for the adopted view of a worksheet. */
  cellVisibility(id: string) {
    return searchVisibility(this.sheetData(id), this.filteredRows(id));
  }
  /** @internal Identifies the committed rule collection for list-backed grid controls. */
  validationListMetadataId(sheetId: string): string | undefined {
    return this.view.validationListSheets?.includes(sheetId) ? this.view.metadataId : undefined;
  }
  /** @internal Read rules from the committed revision. */
  async validationRules(sheetId: string): Promise<ValidationEntry[]> {
    await this.ready();
    const revision = this.revision;
    const rules: ValidationEntry[] = await this.rpc('validationRules', [sheetId, revision]);
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return rules;
  }
  async getNamedRanges(): Promise<NamedRange[]> {
    await this.ready();
    const revision = this.revision;
    const names: NamedRange[] = await this.rpc('namedRanges', [revision]);
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return names;
  }
  /** Resolve a name in a worksheet context at the committed revision. */
  async resolveNamedRange(
    name: string,
    sheetId: string,
    { localOnly = false }: { localOnly?: boolean } = {},
  ): Promise<NamedRange | undefined> {
    await this.ready();
    const revision = this.revision;
    const result: NamedRange | undefined = await this.rpc('resolveNamedRange', [
      name,
      sheetId,
      localOnly,
      revision,
    ]);
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return result;
  }
  /** @internal Named formulas require the Worker copy path for the current revision. */
  usesNamedFormulas() {
    return this.view.usesNamedFormulas === true;
  }
  setNamedRanges(names: readonly NamedRange[], options?: { signal?: AbortSignal }) {
    return this.execute({ type: 'core.workbook.namedRanges', payload: { names } }, options);
  }
  renameNamedRange(id: string, name: string, options?: { signal?: AbortSignal }) {
    return this.execute({ type: 'core.workbook.renameNamedRange', payload: { id, name } }, options);
  }
  removeNamedRange(id: string, options?: { signal?: AbortSignal }) {
    return this.execute({ type: 'core.workbook.removeNamedRange', payload: { id } }, options);
  }
  async conditionalFormatRules(sheetId: string): Promise<ConditionalRule[]> {
    await this.ready();
    const revision = this.revision;
    const rules: ConditionalRule[] = await this.rpc('conditionalFormatRules', [sheetId, revision]);
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return rules;
  }
  /** @internal Skip viewport work on sheets without conditional formatting. */
  hasConditionalFormats(sheetId: string): boolean {
    return this.view.conditionalFormatSheets?.includes(sheetId) ?? false;
  }
  /** @internal Read paint positions against the exact viewport revision. */
  async readViewportConditionalStyles(
    sheetId: string,
    positions: { row: number; column: number }[],
    revision: number,
    signal: AbortSignal,
  ): Promise<Array<{ row: number; column: number; style: CellStyle }>> {
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    const styles = await this.rpc(
      'readViewportConditionalStyles',
      [sheetId, positions, revision],
      [],
      signal,
    );
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return styles;
  }
  async readConditionalStyles(
    sheetId: string,
    range: Rect,
    options: { signal?: AbortSignal } = {},
  ): Promise<CellStyle[]> {
    await this.ready();
    const revision = this.revision;
    const styles: CellStyle[] = await this.rpc(
      'readConditionalStyles',
      [sheetId, range, revision],
      [],
      options.signal,
    );
    assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return styles;
  }
  isLoaded(sheet: string, row: number, column: number) {
    return !!this.cache.get(blockAddress(sheet, row, column));
  }
  peekCell(sheet: string, row: number, column: number) {
    const sh = this.sheetData(sheet);
    return this.cache.get(blockAddress(sheet, row, column))?.cells[
      key(sh.rowOrder[row], sh.columnOrder[column])
    ];
  }
  peekValue(sheet: string, row: number, column: number): CellValue {
    const sh = this.sheetData(sheet);
    const data = this.cache.get(blockAddress(sheet, row, column));
    if (!data) return { error: '#LOADING' };
    const address = key(sh.rowOrder[row], sh.columnOrder[column]);
    return data.calculated[address] ?? this.plainViewportValue(data.cells[address]);
  }
  peekDisplay(sheet: string, row: number, column: number) {
    const sh = this.sheetData(sheet);
    const data = this.cache.get(blockAddress(sheet, row, column));
    if (!data) return '…';
    const address = key(sh.rowOrder[row], sh.columnOrder[column]);
    return data.display[address] ?? formatValue(this.plainViewportValue(data.cells[address]));
  }
  private plainViewportValue(cell?: CellRecord): CellValue {
    const input = cell?.input;
    return input && input.type !== 'formula' && input.type !== 'error' ? scalarValue(input) : null;
  }
  private async readCellData(sheet: string, row: number, column: number, values: boolean) {
    const revision = this.revision;
    const sh = this.sheetData(sheet);
    const address = key(sh.rowOrder[row], sh.columnOrder[column]);
    const data = await this.readRange(
      sheet,
      {
        startRow: row,
        endRow: row + 1,
        startColumn: column,
        endColumn: column + 1,
      },
      values,
    );
    assert(data.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return { data, address };
  }
  async getCell(sheet: string, row: number, column: number) {
    const { data, address } = await this.readCellData(sheet, row, column, false);
    return data.cells[address];
  }
  async value(sheet: string, row: number, column: number) {
    const { data, address } = await this.readCellData(sheet, row, column, true);
    return data.calculated[address] ?? null;
  }
  async display(sheet: string, row: number, column: number) {
    const { data, address } = await this.readCellData(sheet, row, column, true);
    return data.display[address] ?? '';
  }
  async prefetch(sheet: string, range: Rect) {
    const sh = this.sheetData(sheet);
    const bounds = { ...range };
    checkBounds(sh, bounds);
    const revision = this.revision;
    const tasks: Promise<boolean>[] = [];
    for (
      let row = Math.floor(bounds.startRow / BLOCK_ROWS) * BLOCK_ROWS;
      row < bounds.endRow;
      row += BLOCK_ROWS
    )
      for (
        let col = Math.floor(bounds.startColumn / BLOCK_COLUMNS) * BLOCK_COLUMNS;
        col < bounds.endColumn;
        col += BLOCK_COLUMNS
      ) {
        const a = blockAddress(sheet, row, col);
        if (this.cache.get(a)) continue;
        let task = this.loading.get(a);
        if (!task) {
          task = this.rpc('read', [
            sheet,
            {
              startRow: row,
              endRow: Math.min(row + BLOCK_ROWS, sh.rowOrder.length),
              startColumn: col,
              endColumn: Math.min(col + BLOCK_COLUMNS, sh.columnOrder.length),
            },
            true,
            'viewport',
            revision,
          ])
            .then((data: RangeData) => {
              if (
                !this.disposed &&
                !this.failure &&
                revision === this.revision &&
                data.revision === revision
              ) {
                // Renderer-facing peeks share these objects; freeze once at the
                // cache boundary so callers cannot mutate cached workbook state.
                this.cache.set(a, freeze(data, true));
                for (const fn of this.dataListeners) notifyObserver(fn);
                return true;
              }
              return false;
            })
            .catch((error: unknown) => {
              if (error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT')
                return false;
              throw error;
            })
            .finally(() => {
              if (this.loading.get(a) === task) this.loading.delete(a);
            });
          this.loading.set(a, task);
        }
        tasks.push(task);
        if (tasks.length === 8) {
          // Keep a large prefetch from filling the shared Worker queue with reads.
          const loaded = await Promise.all(tasks);
          if (loaded.includes(false) || this.disposed || revision !== this.revision) return;
          tasks.length = 0;
        }
      }
    await Promise.all(tasks);
  }
  async readRange(
    sheet: string,
    range: Rect,
    values = true,
    { signal }: { signal?: AbortSignal } = {},
  ): Promise<RangeData> {
    validateAbortSignal(signal, 'Invalid range read abort signal');
    checkBounds(this.sheetData(sheet), range);
    signal?.throwIfAborted();
    try {
      const data: RangeData = await this.rpc('read', [sheet, range, values], [], signal);
      signal?.throwIfAborted();
      assert(data.revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
      return data;
    } catch (error) {
      if (requestedCancellation(error, signal)) signal?.throwIfAborted();
      throw error;
    }
  }
  async readCells(
    sheetId: string,
    range: Rect,
    options: { fields?: CellField[]; signal?: AbortSignal } = {},
  ) {
    checkBounds(this.sheetData(sheetId), range);
    const fields = options.fields ?? ['input', 'value'];
    assert(
      fields.every((field) =>
        ['input', 'value', 'display', 'style', 'numberFormat', 'note', 'link'].includes(field),
      ),
      'INVALID_ARGUMENT',
      'Unknown cell field',
    );
    const data: { revision: number; sheetId: string; range: Rect; cells: CellData[] } =
      await this.rpc('readCells', [sheetId, range, fields], [], options.signal);
    assert(data.revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return data;
  }
  async scanCells(
    sheetId: string,
    options: {
      cursor?: CellCursor;
      limit?: number;
      fields?: CellField[];
      signal?: AbortSignal;
      range?: Rect;
    } = {},
  ) {
    const { signal, cursor, limit, fields = ['input'] } = options;
    validateAbortSignal(signal, 'Invalid cell scan abort signal');
    const range = validateScanRange(options.range);
    assert(
      fields.every((field) =>
        ['input', 'value', 'display', 'style', 'numberFormat', 'note', 'link'].includes(field),
      ),
      'INVALID_ARGUMENT',
      'Unknown cell field',
    );
    const result: { revision: number; cells: CellData[]; cursor?: CellCursor } = await this.rpc(
      'scanCells',
      [sheetId, { cursor, limit, fields, range }],
      [],
      signal,
    );
    assert(result.revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during read');
    return result;
  }
  async *streamRange(
    sheet: string,
    range: Rect,
    options: { signal?: AbortSignal; values?: boolean } = {},
  ) {
    const bounds = { ...range };
    const signal = options.signal;
    const values = options.values ?? true;
    validateAbortSignal(signal, 'Invalid range read abort signal');
    checkBounds(this.sheetData(sheet), bounds);
    const revision = this.revision;
    const width = bounds.endColumn - bounds.startColumn,
      rows = Math.max(1, Math.floor(16384 / width));
    for (let row = bounds.startRow; row < bounds.endRow; row += rows) {
      signal?.throwIfAborted();
      assert(
        revision === this.revision,
        'REVISION_CONFLICT',
        'Workbook changed during streaming read',
      );
      const data = await this.readRange(
        sheet,
        { ...bounds, startRow: row, endRow: Math.min(row + rows, bounds.endRow) },
        values,
        { signal },
      );
      signal?.throwIfAborted();
      assert(
        data.revision === revision && this.revision === revision,
        'REVISION_CONFLICT',
        'Workbook changed during streaming read',
      );
      yield data;
    }
  }
  private adopt(view: EngineView) {
    const wire = view as EngineView & { file?: WorkbookFile; styleIds?: string[] };
    assert(
      wire.file || wire.snapshot || this.view?.metadataId === view.metadataId,
      'CORRUPT_STORAGE',
      'Worker response omitted required workbook metadata',
    );
    const snapshot = wire.file
      ? decodeFileMetadata(wire.file)
      : (wire.snapshot ?? this.view?.snapshot);
    assert(snapshot, 'CORRUPT_STORAGE', 'Missing workbook metadata');
    if (wire.file && wire.styleIds)
      snapshot.styles = Object.fromEntries(
        wire.styleIds.map((id, i) => [id, wire.file!.styles[i]]),
      );
    // These objects are returned directly by synchronous metadata accessors.
    // Protect them once per adopted view rather than copying large row lists on
    // every renderer layout.
    for (const bounds of Object.values(view.used)) Object.freeze(bounds);
    for (const rows of Object.values(view.filtered)) Object.freeze(rows);
    this.view = { ...view, snapshot: freeze({ ...snapshot, revision: view.revision }, true) };
    this.cache.clear();
    this.loading.clear();
  }
  onProgress(fn: (progress: Progress) => void) {
    this.progressListeners.add(fn);
    return () => {
      this.progressListeners.delete(fn);
    };
  }
  onCommit(fn: (commit: Commit) => void) {
    const existing = this.listeners.get(fn);
    if (existing) return existing;
    const remove = () => {
      if (this.listeners.get(fn) === remove) this.listeners.delete(fn);
    };
    this.listeners.set(fn, remove);
    return remove;
  }
  onData(fn: () => void) {
    this.dataListeners.add(fn);
    return () => {
      this.dataListeners.delete(fn);
    };
  }
  onDispose(fn: () => void) {
    assert(
      !this.disposed && !this.expired,
      'DISPOSED',
      'Workbook or transaction scope is disposed',
    );
    this.disposeListeners.add(fn);
    return () => {
      this.disposeListeners.delete(fn);
    };
  }
  private emit(commit: Commit) {
    // A listener added during notification starts with the next commit.
    for (const [fn, remove] of [...this.listeners]) {
      if (this.listeners.get(fn) !== remove) continue;
      try {
        notifyObserver(fn, structuredClone(commit));
      } catch (error) {
        console.error(error);
      }
    }
  }
  private notifyRevision() {
    try {
      this.channel?.postMessage({ revision: this.revision });
    } catch {
      // The head has already committed. Preserve its acknowledgement, but stop
      // further work because other tabs may not learn about this revision.
      this.terminateFailedWorker();
      this.fail(
        new OpenSheetError(
          'SYNC_UNAVAILABLE',
          'Tab synchronization failed. Reopen the workbook and check pending changes.',
        ),
      );
    }
  }
  private accept(result: { view: EngineView; commit?: Commit; duplicate?: boolean }) {
    if (result.duplicate) return result.commit;
    // A delayed no-op response cannot replace a newer revision already adopted.
    if (!result.commit && result.view.revision < this.revision) return;
    if (
      !result.commit &&
      result.view.revision === this.revision &&
      result.view.metadataId === this.view.metadataId
    ) {
      // A no-op at the already adopted revision cannot change workbook data.
      // Refresh accounting without discarding loaded or in-flight viewport pages.
      this.view = {
        ...result.view,
        snapshot: this.view.snapshot,
        used: this.view.used,
        filtered: this.view.filtered,
      };
      return;
    }
    // A successful acknowledgement may also arrive after a newer response.
    // Deliver its commit to observers, but never regress the adopted view.
    if (result.view.revision >= this.revision) this.adopt(result.view);
    if (result.commit) {
      this.emit(result.commit);
      this.notifyRevision();
    }
    return result.commit;
  }
  private rememberCommand(commandId: string, signature: string, commit?: Commit) {
    const bytes = encodedBytes({ signature, commit }) * 4;
    if (bytes <= this.seen.budget)
      this.seen.set(
        commandId,
        { signature, commit: commit ? structuredClone(commit) : undefined },
        bytes,
      );
  }
  async execute(
    input: Command | CommandEnvelope,
    options: { signal?: AbortSignal } = {},
  ): Promise<Commit | undefined> {
    assert(!this.importRunning && !this.generateRunning, 'BUSY', 'Workbook replacement is running');
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    if (this.batch) {
      try {
        assert(
          options.signal === undefined,
          'INVALID_ARGUMENT',
          'Cannot signal an individual transaction command',
        );
        assert(!('protocolVersion' in input), 'INVALID_ARGUMENT', 'Envelopes cannot be batched');
        const command = validateCommand(input);
        this.batch.push(command);
        if (command.type === 'core.sheet.add') {
          const { sheet } = command.payload as { sheet: SheetSnapshot };
          this.stagedSheets?.set(sheet.id, freeze(sheet, true));
          this.stagedNames?.set(sheet.id, sheet.name);
          if (!this.stagedSheetOrder!.includes(sheet.id)) this.stagedSheetOrder!.push(sheet.id);
        } else if (command.type === 'core.sheet.remove') {
          const { sheetId } = command.payload as { sheetId: string };
          this.stagedSheets?.delete(sheetId);
          this.stagedAxes?.delete(sheetId);
          this.stagedNames?.delete(sheetId);
          this.stagedSheetOrder = this.stagedSheetOrder!.filter((id) => id !== sheetId);
        } else if (command.type === 'core.sheet.move') {
          const { sheetId, index } = command.payload as { sheetId: string; index: number };
          moveSheetInOrder(this.stagedSheetOrder!, sheetId, index);
        } else if (command.type === 'core.sheet.rename') {
          const { sheetId, name } = command.payload as { sheetId: string; name: string };
          this.stagedNames?.set(sheetId, name);
          const sheet = this.stagedSheets?.get(sheetId);
          if (sheet) {
            this.stagedSheets?.set(sheetId, freeze({ ...sheet, name }, true));
          }
        } else if (command.type === 'core.axis.insert' || command.type === 'core.axis.delete') {
          const p = command.payload as {
            sheetId: string;
            axis: 'row' | 'column';
            index: number;
            ids?: number[];
            count?: number;
          };
          const sheet = this.sheetCommandState(p.sheetId);
          const row = p.axis === 'row';
          const length = row ? sheet.rows : sheet.columns;
          const insert = command.type === 'core.axis.insert';
          const count = insert ? p.ids!.length : p.count!;
          assert(
            p.index <= (insert ? length : length - count) && count > 0,
            'INVALID_RANGE',
            'Invalid structural range',
          );
          assert(
            insert ? length + count <= (row ? LIMITS.rows : LIMITS.columns) : length - count >= 1,
            'LIMIT_EXCEEDED',
            'Invalid sheet size',
          );
          const next = row ? sheet.nextRowId : sheet.nextColumnId;
          if (insert)
            assert(
              p.ids!.every((id, i) => id === next + i) && next + count <= 0x100000000,
              'INVALID_ARGUMENT',
              'Axis IDs must be allocated monotonically',
            );
          const staged = {
            ...sheet,
            [row ? 'rows' : 'columns']: length + (insert ? count : -count),
            ...(insert ? { [row ? 'nextRowId' : 'nextColumnId']: next + count } : {}),
          };
          Object.freeze(staged);
          this.stagedAxes?.set(p.sheetId, staged);
        }
        return;
      } catch (error) {
        this.poisoned = true;
        throw error;
      }
    }
    assert(!this.transactionRunning, 'BUSY', 'Use the scoped workbook inside a transaction');
    const { signal } = options;
    validateAbortSignal(signal, 'Invalid command abort signal');
    assert(!signal?.aborted, 'ABORTED', 'Operation cancelled');
    if (input.type === 'core.cells.copy' || fillDirection(input.type))
      assert(this.pendingWrites === 0, 'BUSY', 'Wait for pending writes before copying or filling');
    let signature = '';
    const commandId = 'protocolVersion' in input ? input.commandId : undefined;
    if ('protocolVersion' in input) {
      assert(
        input.protocolVersion === 1 &&
          input.workbookId === this.id &&
          input.commandId.length > 0 &&
          input.commandId.length <= 100,
        'INVALID_ARGUMENT',
        'Invalid command envelope',
      );
      signature = commandEnvelopeSignature(input);
      const seen = this.seen.get(input.commandId);
      if (seen) {
        assert(seen.signature === signature, 'INVALID_ARGUMENT', 'Command id reused');
        return seen.commit ? structuredClone(seen.commit) : undefined;
      }
      assert(input.baseRevision === this.revision, 'REVISION_CONFLICT', 'Workbook changed');
    }
    const result = await this.rpc('execute', [[input], 'edit'], [], signal);
    try {
      const commit = this.accept(result);
      if (commandId !== undefined) this.rememberCommand(commandId, signature, commit);
      return commit;
    } catch (error) {
      this.writeFailure = error;
      throw error;
    } finally {
      this.pendingWrites--;
      this.emitPersistence();
    }
  }
  async confirmValidationWarning(
    approval: string,
    options: { signal?: AbortSignal } = {},
  ): Promise<Commit | undefined> {
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    assert(
      !this.batch && !this.transactionRunning && !this.importRunning && !this.generateRunning,
      'BUSY',
      'Another write operation is running',
    );
    assert(
      typeof approval === 'string' && approval.length > 0 && approval.length <= 100,
      'INVALID_ARGUMENT',
      'Invalid validation approval',
    );
    const { signal } = options;
    validateAbortSignal(signal, 'Invalid command abort signal');
    const result = await this.rpc('confirmValidationWarning', [approval], [], signal);
    try {
      const commit = this.accept(result);
      if (result.envelope)
        this.rememberCommand(result.envelope.commandId, result.envelope.signature, commit);
      return commit;
    } catch (error) {
      this.writeFailure = error;
      throw error;
    } finally {
      this.pendingWrites--;
      this.emitPersistence();
    }
  }
  async transaction<T>(
    options: { label?: string; signal?: AbortSignal },
    fn: (workbook: Workbook) => T | Promise<T>,
  ): Promise<T> {
    assert(
      !this.batch && !this.transactionRunning && !this.isReadOnly,
      'INVALID_ARGUMENT',
      'Transactions cannot nest and require write access',
    );
    assert(
      !this.importRunning && !this.generateRunning && this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    const { signal } = options;
    validateAbortSignal(signal, 'Invalid transaction abort signal');
    assert(!signal?.aborted, 'ABORTED', 'Transaction cancelled');
    this.transactionRunning = true;
    this.transactionCancelled = false;
    this.pendingWrites++;
    this.emitPersistence();
    const scoped = Object.create(this) as Workbook;
    scoped.batch = [];
    scoped.stagedSheets = new Map();
    scoped.stagedAxes = new Map();
    scoped.stagedNames = new Map();
    scoped.stagedSheetOrder = [...this.metadata.sheetOrder];
    scoped.poisoned = false;
    scoped.transactionRunning = false;
    const scopeStops = new Set<() => void>();
    const subscribe = <T extends unknown[]>(
      add: (listener: (...args: T) => void) => () => void,
      listener: (...args: T) => void,
    ) => {
      assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
      const remove = add((...args) => {
        if (!scoped.expired) listener(...args);
      });
      let active = true;
      const stop = () => {
        if (!active) return;
        active = false;
        scopeStops.delete(stop);
        remove();
      };
      scopeStops.add(stop);
      return stop;
    };
    scoped.onCommit = (listener) => subscribe((fn) => this.onCommit(fn), listener);
    scoped.onData = (listener) => subscribe((fn) => this.onData(fn), listener);
    scoped.onDispose = (listener) => subscribe((fn) => this.onDispose(fn), listener);
    scoped.onProgress = (listener) => subscribe((fn) => this.onProgress(fn), listener);
    scoped.onPersistence = (listener) => subscribe((fn) => this.onPersistence(fn), listener);
    scoped.rpc = async (...args) => {
      assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
      const result = await this.rpc(...args);
      assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
      return result;
    };
    scoped.ready = async () => {
      assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
      await this.ready();
      assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
      return scoped;
    };
    scoped.calculation = {
      calculate: async () => {
        // Calculation reads the committed revision; newly staged sheets do not
        // exist in that revision and must not be included in this scan.
        for (const sh of this.getSheets()) {
          const used = scoped.usedRange(sh.id);
          assert(used, 'CORRUPT_STORAGE', 'Missing committed used range');
          for await (const _data of scoped.streamRange(sh.id, used)) {
          }
        }
        assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
        return { revision: scoped.revision };
      },
      getState: () => {
        assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
        return { revision: scoped.revision, state: 'ready' as const };
      },
    };
    scoped.cancel = () => {
      assert(!scoped.expired, 'DISPOSED', 'Transaction scope is disposed');
      this.cancel();
    };
    scoped.dispose = () => {
      throw new OpenSheetError('INVALID_ARGUMENT', 'Cannot dispose a transaction scope');
    };
    try {
      assert(!signal?.aborted, 'ABORTED', 'Transaction cancelled');
      const value = await fn(scoped);
      assert(!scoped.poisoned, 'INVALID_ARGUMENT', 'Transaction contains a failed command');
      assert(!this.transactionCancelled && !signal?.aborted, 'ABORTED', 'Transaction cancelled');
      if (scoped.batch.length) {
        const result = await this.rpc(
          'execute',
          [scoped.batch, options.label ?? 'transaction'],
          [],
          signal,
        );
        try {
          this.accept(result);
        } finally {
          this.pendingWrites--;
        }
      }
      return value;
    } catch (error) {
      if (!requestedCancellation(error, signal) && !pendingValidationReview(error)) {
        this.writeFailure = error;
        this.emitPersistence();
      }
      throw error;
    } finally {
      scoped.batch = undefined;
      scoped.stagedSheets?.clear();
      scoped.stagedAxes?.clear();
      scoped.stagedNames?.clear();
      scoped.stagedSheets = undefined;
      scoped.stagedAxes = undefined;
      scoped.stagedNames = undefined;
      scoped.stagedSheetOrder = undefined;
      scoped.expired = true;
      for (const stop of scopeStops) stop();
      this.transactionRunning = false;
      this.pendingWrites--;
      this.emitPersistence();
    }
  }
  async undo() {
    assert(!this.batch && !this.transactionRunning, 'BUSY', 'Cannot undo during a transaction');
    assert(
      !this.importRunning && !this.generateRunning && this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    const result = await this.rpc('history', [false]);
    try {
      return !!this.accept(result);
    } catch (error) {
      this.writeFailure = error;
      throw error;
    } finally {
      this.pendingWrites--;
      this.emitPersistence();
    }
  }
  async redo() {
    assert(!this.batch && !this.transactionRunning, 'BUSY', 'Cannot redo during a transaction');
    assert(
      !this.importRunning && !this.generateRunning && this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    const result = await this.rpc('history', [true]);
    try {
      return !!this.accept(result);
    } catch (error) {
      this.writeFailure = error;
      throw error;
    } finally {
      this.pendingWrites--;
      this.emitPersistence();
    }
  }
  async addSheet(name: string, options: { rows?: number; columns?: number } = {}) {
    const sh = createSheet(name, options.rows, options.columns);
    await this.execute({ type: 'core.sheet.add', payload: { sheet: sh } });
    return this.getSheetById(sh.id)!;
  }
  removeSheet(id: string) {
    return this.execute({ type: 'core.sheet.remove', payload: { sheetId: id } });
  }
  moveSheet(id: string, index: number) {
    return this.execute({ type: 'core.sheet.move', payload: { sheetId: id, index } });
  }
  renameSheet(id: string, name: string) {
    return this.execute({ type: 'core.sheet.rename', payload: { sheetId: id, name } });
  }
  replaceText(
    sheetId: string,
    query: string,
    replacement: string,
    range?: Rect,
    options: {
      scope?: 'visibleWorksheets';
      wholeCell?: boolean;
      caseSensitive?: boolean;
      visibleOnly?: boolean;
    } = {},
  ) {
    assert(
      options && typeof options === 'object' && !Array.isArray(options),
      'INVALID_ARGUMENT',
      'Invalid replacement options',
    );
    const { scope, wholeCell, caseSensitive, visibleOnly } = options;
    return this.execute({
      type: 'core.cells.replace',
      payload: {
        sheetId,
        query,
        replacement,
        ...(range === undefined ? {} : { range }),
        ...(scope === undefined ? {} : { scope }),
        ...(wholeCell === undefined ? {} : { wholeCell }),
        ...(caseSensitive === undefined ? {} : { caseSensitive }),
        ...(visibleOnly === undefined ? {} : { visibleOnly }),
      },
    });
  }
  async previewReplaceText(
    sheetId: string,
    query: string,
    replacement: string,
    options: {
      range?: Rect;
      scope?: 'visibleWorksheets';
      signal?: AbortSignal;
      wholeCell?: boolean;
      caseSensitive?: boolean;
      visibleOnly?: boolean;
    } = {},
  ): Promise<{ revision: number; cells: number }> {
    assert(
      options && typeof options === 'object' && !Array.isArray(options),
      'INVALID_ARGUMENT',
      'Invalid replacement preview options',
    );
    const { range, scope, signal, wholeCell, caseSensitive, visibleOnly } = options;
    validateAbortSignal(signal, 'Invalid replacement preview abort signal');
    const { payload } = validateCommand({
      type: 'core.cells.replace',
      payload: { sheetId, query, replacement, range, scope, wholeCell, caseSensitive, visibleOnly },
    });
    const revision = this.revision;
    const result = await this.rpc('previewReplaceText', [payload, revision], [], signal);
    assert(
      result.revision === revision && this.revision === revision,
      'REVISION_CONFLICT',
      'Workbook changed during replacement preview',
    );
    return result;
  }
  /** Find a visible data-region boundary at the current revision. */
  async navigateData(
    sheet: string,
    row: number,
    column: number,
    axis: 'row' | 'column',
    direction: -1 | 1,
    options: { signal?: AbortSignal } = {},
  ) {
    assert(
      options && typeof options === 'object' && !Array.isArray(options),
      'INVALID_ARGUMENT',
      'Invalid navigation options',
    );
    const signal = options.signal;
    assert(
      signal === undefined ||
        (signal !== null &&
          typeof signal === 'object' &&
          typeof signal.aborted === 'boolean' &&
          typeof signal.addEventListener === 'function' &&
          typeof signal.removeEventListener === 'function'),
      'INVALID_ARGUMENT',
      'Invalid navigation abort signal',
    );
    validateNavigationArguments(sheet, row, column, axis, direction);
    const revision = this.revision;
    const result = (await this.rpc(
      'navigateData',
      [sheet, row, column, axis, direction],
      [],
      signal,
    )) as { revision: number; row: number; column: number };
    assert(
      result.revision === revision && this.revision === revision,
      'REVISION_CONFLICT',
      'Workbook changed during navigation',
    );
    return result;
  }
  async search(
    sheet: string,
    query: string,
    after = -1,
    options: {
      signal?: AbortSignal;
      direction?: 'next' | 'previous';
      range?: Rect;
      caseSensitive?: boolean;
      wholeCell?: boolean;
      visibleOnly?: boolean;
      formulasOnly?: boolean;
    } = {},
  ) {
    assert(
      options && typeof options === 'object' && !Array.isArray(options),
      'INVALID_ARGUMENT',
      'Invalid search options',
    );
    const signal = options.signal;
    validateAbortSignal(signal, 'Invalid search abort signal');
    const { direction, caseSensitive, wholeCell, visibleOnly, formulasOnly } = options;
    validateSearchArguments(
      sheet,
      query,
      after,
      direction,
      caseSensitive,
      wholeCell,
      visibleOnly,
      formulasOnly,
    );
    const range = validateSearchRange(options.range);
    if (range) {
      const target = this.getSheetById(sheet);
      assert(target, 'INVALID_ARGUMENT', 'Unknown search sheet');
      target.range(range);
    }
    return this.rpc(
      'search',
      [
        sheet,
        query,
        after,
        !!signal,
        direction,
        range,
        caseSensitive,
        wholeCell,
        visibleOnly,
        formulasOnly,
      ],
      [],
      signal,
    ) as Promise<{ match?: { row: number; column: number }; count: number }>;
  }
  async generate(count: number, budget = this.view.budget, options?: { sheetName?: string }) {
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    assert(
      !this.batch &&
        !this.transactionRunning &&
        !this.importRunning &&
        !this.generateRunning &&
        this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    this.generateRunning = true;
    let acknowledged = false;
    try {
      const view = await this.rpc('generate', [count, budget, options?.sheetName]);
      acknowledged = true;
      this.adopt(view);
      this.notifyRevision();
    } catch (error) {
      this.writeFailure = error;
      throw error;
    } finally {
      this.generateRunning = false;
      if (acknowledged) this.pendingWrites--;
      this.emitPersistence();
    }
  }
  getMetadata() {
    return {
      workbookId: this.id,
      revision: this.revision,
      dateSystem: this.metadata.dateSystem,
      sheets: this.getSheets().map((sh) => ({
        id: sh.id,
        name: sh.name,
        rows: sh.rowCount,
        columns: sh.columnCount,
        usedRange: this.usedRange(sh.id),
      })),
    };
  }
  getAxes(sheetId: string, axis: 'row' | 'column', start: number, count: number) {
    const sh = this.sheetData(sheetId),
      ids = axis === 'row' ? sh.rowOrder : sh.columnOrder;
    assert(
      Number.isInteger(start) &&
        Number.isInteger(count) &&
        start >= 0 &&
        count >= 0 &&
        count <= 16384 &&
        start + count <= ids.length,
      'INVALID_RANGE',
      'Invalid axis window',
    );
    return { revision: this.revision, start, ids: ids.slice(start, start + count) };
  }
  async importJSON(
    input: NativeWorkbookFile | string | Blob | ReadableStream<Uint8Array>,
    options: { signal?: AbortSignal } = {},
  ) {
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    assert(
      !this.importRunning && !this.transactionRunning && this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    options.signal?.throwIfAborted();
    this.importRunning = true;
    let acknowledged = false;
    try {
      const view = await this.rpc(
        'importJSON',
        [input],
        input instanceof ReadableStream ? [input] : [],
        options.signal,
      );
      acknowledged = true;
      this.adopt(view);
      this.notifyRevision();
    } catch (error) {
      if (!requestedCancellation(error, options.signal)) this.writeFailure = error;
      throw error;
    } finally {
      this.importRunning = false;
      if (acknowledged) this.pendingWrites--;
      this.emitPersistence();
    }
  }
  private async *filePages(revision: number, signal?: AbortSignal) {
    let after: string | undefined;
    while (true) {
      assert(!signal?.aborted, 'ABORTED', 'Export aborted');
      assert(this.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during export');
      const addresses: string[] = await this.rpc('exportIndex', [revision, after, 32]);
      if (!addresses.length) break;
      for (const address of addresses) {
        assert(!signal?.aborted, 'ABORTED', 'Export aborted');
        const encoded: EncodedBlock = await this.rpc('exportBlock', [address, revision]);
        const block = decodeBlock(encoded);
        yield { address, block, encoded };
      }
      after = addresses.at(-1);
    }
    assert(this.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during export');
  }
  private async exportMetadata(revision: number) {
    const ids: string[] = await this.rpc('exportStyles', [revision]);
    assert(this.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    const file = encodeWorkbookFile(this.metadata);
    file.styles = ids.map((id) => this.metadata.styles[id]);
    return { file, ids };
  }
  private async exportNativeMetadata(revision: number, signal?: AbortSignal) {
    const {
      ids,
      validation,
      conditionalFormats,
      namedRanges,
      pages,
    }: {
      ids: string[];
      validation?: Record<string, ValidationEntry[]>;
      conditionalFormats?: Record<string, ConditionalRule[]>;
      namedRanges?: NamedRange[];
      pages: number;
    } = await this.rpc('exportNativeMetadata', [revision], [], signal);
    assert(!signal?.aborted, 'ABORTED', 'Export aborted');
    assert(this.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    const file = encodeWorkbookFile(this.metadata);
    file.styles = ids.map((id) => this.metadata.styles[id]);
    return {
      file: withNativeMetadata(file, validation, conditionalFormats, namedRanges),
      ids,
      pages,
    };
  }
  async toJSON(options: { signal?: AbortSignal } = {}): Promise<WorkbookFile> {
    const revision = this.revision;
    return this.materializeJSON(revision, await this.exportMetadata(revision), options.signal);
  }
  /** Materialize the native JSON snapshot with its worksheet rules. */
  async toNativeJSON(options: { signal?: AbortSignal } = {}): Promise<NativeWorkbookFile> {
    const revision = this.revision;
    return this.materializeJSON(
      revision,
      await this.exportNativeMetadata(revision, options.signal),
      options.signal,
    );
  }
  private async materializeJSON<T extends NativeWorkbookFile>(
    revision: number,
    { file: metadata, ids }: { file: T; ids: string[] },
    signal?: AbortSignal,
  ): Promise<T> {
    const file = structuredClone(metadata);
    const styles = new Map(ids.map((id, i) => [id, i]));
    const sheets = new Map(file.sheets.map((sh) => [sh.id, sh]));
    for await (const { address, block } of this.filePages(revision, signal)) {
      const [id, row, column] = address.split('/');
      sheets.get(id)!.blocks.push({
        row: +row,
        column: +column,
        data: encodeFileCells(
          Object.values(block.cells),
          styles,
          this.view.importRevision === revision,
        ),
      });
    }
    for (const sheet of file.sheets)
      sheet.blocks.sort((a, b) => a.row - b.row || a.column - b.column);
    return file;
  }
  async *streamJSON(options: { signal?: AbortSignal } = {}): AsyncGenerator<string> {
    const revision = this.revision,
      { file, ids, pages } = await this.exportNativeMetadata(revision, options.signal);
    const check = () => {
      assert(!options.signal?.aborted, 'ABORTED', 'Export aborted');
      assert(revision === this.revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    };
    check();
    const ruleSnapshot = file.schemaVersion !== 3;
    const styles = new Map(ids.map((id, i) => [id, i]));
    const { sheets, ...header } = file;
    const headerText = JSON.stringify(header);
    const sheetHeader = ({ blocks: _blocks, ...meta }: (typeof sheets)[number]) =>
      JSON.stringify(meta);
    if (ruleSnapshot) {
      // The streaming reader charges each opening block delimiter and separator to metadata.
      const metadataUnits = sheets.reduce(
        (total, sheet) => total + sheetHeader(sheet).length + 16,
        headerText.length + 16 + pages * 2,
      );
      assert(
        metadataUnits * 2 <= MAX_JSON_METADATA_BYTES,
        'LIMIT_EXCEEDED',
        'JSON metadata exceeds 32 MiB',
      );
    }
    yield headerText.slice(0, -1) + ',"sheets":[';
    for (let i = 0; i < sheets.length; i++) {
      check();
      const sheet = sheets[i];
      yield (i ? ',' : '') + sheetHeader(sheet).slice(0, -1) + ',"blocks":[';
      let first = true,
        after: string | undefined;
      while (true) {
        check();
        const addresses: string[] = await this.rpc('exportIndex', [revision, after, 32, sheet.id]);
        if (!addresses.length) break;
        for (const address of addresses) {
          check();
          const block = decodeBlock(await this.rpc('exportBlock', [address, revision]));
          check();
          const [, row, column] = address.split('/');
          const json = JSON.stringify({
            row: +row,
            column: +column,
            data: encodeFileCells(
              Object.values(block.cells),
              styles,
              this.view.importRevision === revision,
            ),
          });
          if (ruleSnapshot)
            assert(
              json.length * 2 <= MAX_JSON_BLOCK_BYTES,
              'LIMIT_EXCEEDED',
              'JSON block exceeds 32 MiB working budget',
            );
          yield (first ? '' : ',') + json;
          first = false;
        }
        after = addresses.at(-1);
      }
      yield ']}';
    }
    check();
    yield ']}';
  }
  async *streamBinary(options: { signal?: AbortSignal } = {}) {
    const revision = this.revision,
      { file: metadata, ids } = await this.exportNativeMetadata(revision, options.signal),
      book = this;
    const styles = new Map(ids.map((id, i) => [id, `s${i}`]));
    async function* pages() {
      for (let sheet = 0; sheet < metadata.sheets.length; sheet++) {
        const id = metadata.sheets[sheet].id;
        let after: string | undefined;
        while (true) {
          assert(!options.signal?.aborted, 'ABORTED', 'Export aborted');
          const addresses: string[] = await book.rpc('exportIndex', [revision, after, 32, id]);
          if (!addresses.length) break;
          for (const address of addresses) {
            const page = decodeBlock(await book.rpc('exportBlock', [address, revision]));
            yield {
              sheet,
              row: page.row,
              column: page.column,
              bytes: encodeNativeExportPage(page, styles, book.view.importRevision === revision),
            };
          }
          after = addresses.at(-1);
        }
      }
      assert(book.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during export');
    }
    yield* writeBinary(metadata, pages(), options.signal);
    assert(this.revision === revision, 'REVISION_CONFLICT', 'Workbook changed during export');
  }
  async importBinary(
    input: Blob | Uint8Array | ReadableStream<Uint8Array>,
    options: { signal?: AbortSignal } = {},
  ) {
    return this.importNative(
      'importBinary',
      [input],
      input instanceof ReadableStream ? [input] : [],
      options.signal,
    );
  }
  async importMigrationBackup(
    source: Workbook,
    backup: Blob,
    options: { signal?: AbortSignal; upgradeToNamedRanges?: boolean } = {},
  ) {
    assert(
      source instanceof Workbook && source.id !== this.id && backup instanceof Blob,
      'INVALID_ARGUMENT',
      'Migration requires a separate source workbook and a native backup',
    );
    assert(
      (source.options.database ?? 'opensheet') === (this.options.database ?? 'opensheet'),
      'INVALID_ARGUMENT',
      'Migration requires both workbooks in the same database',
    );
    assert(
      options && typeof options === 'object' && !Array.isArray(options),
      'INVALID_ARGUMENT',
      'Invalid migration options',
    );
    validateAbortSignal(options.signal, 'Invalid migration abort signal');
    const { upgradeToNamedRanges, signal } = options;
    assert(
      upgradeToNamedRanges === undefined || typeof upgradeToNamedRanges === 'boolean',
      'INVALID_ARGUMENT',
      'Invalid named-range upgrade option',
    );
    await Promise.all([source.ready(), this.ready()]);
    return this.importNative(
      'importMigrationBackup',
      [source.id, source.revision, backup, upgradeToNamedRanges],
      [],
      signal,
    );
  }
  private async importNative(
    method: 'importBinary' | 'importMigrationBackup',
    args: unknown[],
    transfer: Transferable[],
    signal?: AbortSignal,
  ) {
    assert(!this.isReadOnly, 'READ_ONLY', 'Workbook is read only');
    assert(
      !this.importRunning && !this.transactionRunning && this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    signal?.throwIfAborted();
    this.importRunning = true;
    let acknowledged = false;
    try {
      const view = await this.rpc(method, args, transfer, signal);
      acknowledged = true;
      this.adopt(view);
      this.notifyRevision();
    } catch (error) {
      if (!requestedCancellation(error, signal)) this.writeFailure = error;
      throw error;
    } finally {
      this.importRunning = false;
      if (acknowledged) this.pendingWrites--;
      this.emitPersistence();
    }
  }
  cancel() {
    this.transactionCancelled = true;
    this.worker.postMessage({ id: 0, method: 'cancel', args: [] });
  }
  static async deleteStorage(
    id: string,
    { database = 'opensheet' }: Pick<WorkbookOptions, 'database'> = {},
  ) {
    assert(
      workbookFileSchema.shape.workbookId.safeParse(id).success,
      'INVALID_ARGUMENT',
      'Invalid workbook ID',
    );
    await requestWorkbookWriter(database, id, async (writer) => {
      assert(writer, 'READ_ONLY', 'Workbook is open in another tab');
      const db = await Database.open(database);
      try {
        await db.deleteWorkbook(id, prefixRange(id));
      } finally {
        db.db.close();
      }
      try {
        const channel = new BroadcastChannel(workbookStorageKey(database, id));
        try {
          channel.postMessage({ deleted: true });
        } finally {
          channel.close();
        }
      } catch {
        // Deletion has committed even if the notification cannot be delivered.
      }
    });
  }
  async deleteStorage() {
    assert(!this.disposed, 'DISPOSED', 'Workbook is disposed');
    assert(!this.expired, 'DISPOSED', 'Transaction scope is disposed');
    assert(!this.batch && !this.transactionRunning, 'BUSY', 'Cannot delete during a transaction');
    assert(
      !this.importRunning && !this.generateRunning && this.pendingWrites === 0,
      'BUSY',
      'Another write operation is running',
    );
    assert(!this.deleting, 'BUSY', 'Workbook deletion is in progress');
    this.deleting = true;
    try {
      await this.rpc('clear');
      try {
        this.channel?.postMessage({ deleted: true });
      } catch {
        // Deletion is already committed even if this notification cannot be delivered.
      }
      try {
        this.dispose();
      } catch (error) {
        // Deletion has committed; a local cleanup failure cannot undo it.
        try {
          console.error(error);
        } catch {
          /* Keep the committed result. */
        }
      }
    } finally {
      this.deleting = false;
    }
  }
  calculation = {
    calculate: async () => {
      for (const sh of this.getSheets()) {
        const used = this.usedRange(sh.id);
        assert(used, 'CORRUPT_STORAGE', 'Missing committed used range');
        for await (const _data of this.streamRange(sh.id, used)) {
        }
      }
      return { revision: this.revision };
    },
    getState: () => ({ revision: this.revision, state: 'ready' as const }),
  };
  async close() {
    assert(!this.expired, 'DISPOSED', 'Transaction scope is disposed');
    assert(!this.batch && !this.transactionRunning, 'BUSY', 'Cannot close during a transaction');
    if (!this.disposed) {
      let failure: unknown;
      let failed = false;
      try {
        if (!this.failure) await this.rpc('close');
      } catch (error) {
        failure = error;
        failed = true;
      }
      try {
        this.dispose();
      } catch (error) {
        if (!failed) throw error;
        try {
          console.error(error);
        } catch {
          /* Preserve the close failure. */
        }
      }
      if (failed) throw failure;
    }
  }
  dispose() {
    if (this.disposed) return;
    this.disposed = true;
    let failure: unknown;
    let failed = false;
    const cleanup = (action: () => void) => {
      try {
        action();
      } catch (error) {
        if (!failed) failure = error;
        else {
          try {
            console.error(error);
          } catch {
            /* Preserve the first failure. */
          }
        }
        failed = true;
      }
    };
    for (const fn of this.disposeListeners) cleanup(() => notifyObserver(fn));
    this.disposeListeners.clear();
    if (typeof window !== 'undefined')
      cleanup(() => window.removeEventListener('focus', this.refreshOnVisible));
    if (typeof document !== 'undefined')
      cleanup(() => document.removeEventListener('visibilitychange', this.refreshOnVisible));
    if (this.remoteRefreshTimer) cleanup(() => clearTimeout(this.remoteRefreshTimer));
    cleanup(() => this.channel?.close());
    cleanup(() => this.worker.terminate());
    cleanup(() => this.fail(new OpenSheetError('DISPOSED', 'Workbook closed')));
    cleanup(() => this.cache.clear());
    cleanup(() => this.seen.clear());
    cleanup(() => this.listeners.clear());
    cleanup(() => this.progressListeners.clear());
    cleanup(() => this.dataListeners.clear());
    cleanup(() => this.persistenceListeners.clear());
    if (failed) throw failure;
  }
}
export async function createWorkbook(
  options: Parameters<typeof createSnapshot>[0] = {},
  storage: WorkbookOptions = {},
) {
  return new Workbook(encodeWorkbookFile(createSnapshot(options)), storage).ready();
}
export async function openWorkbook(id: string, options: WorkbookOptions = {}) {
  return new Workbook(undefined, options, id).ready();
}
