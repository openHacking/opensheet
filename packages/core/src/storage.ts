import { assert, OpenSheetError } from './types.js';
export { BLOCK_ROWS, BLOCK_COLUMNS } from './block-layout.js';
export const workbookStorageKey = (database: string, id: string) => `opensheet:${database}:${id}`;
export const prefixRange = (id: string) => IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);

export async function requestWorkbookWriter(
  database: string,
  id: string,
  run: (writer: boolean) => Promise<void>,
) {
  let started = false;
  const use = (writer: boolean) => {
    started = true;
    return run(writer);
  };
  try {
    const locks = globalThis.navigator?.locks;
    const request = locks?.request;
    if (typeof request === 'function') {
      await request.call(locks, workbookStorageKey(database, id), { ifAvailable: true }, (lock) =>
        use(!!lock),
      );
      return;
    }
    if (typeof window === 'undefined' && typeof self === 'undefined') return await use(true);
    throw new OpenSheetError(
      'WEB_LOCKS_UNAVAILABLE',
      'Web Locks is required for safe multi-tab editing; open this app over HTTPS or localhost in a supported browser',
    );
  } catch (error) {
    const name = (error as { name?: unknown })?.name;
    if (!started && (name === 'SecurityError' || name === 'NotAllowedError'))
      throw new OpenSheetError(
        'WEB_LOCKS_UNAVAILABLE',
        'Web Locks access was denied; open this app over HTTPS or localhost in a supported browser',
      );
    throw error;
  }
}

export const encodedBytes = (value: unknown) =>
  value instanceof Uint8Array
    ? value.byteLength + 1
    : new TextEncoder().encode(JSON.stringify(value)).byteLength;
export const recordBytes = (id: IDBValidKey, value: unknown) =>
  value instanceof Uint8Array ? value.byteLength + 1 : encodedBytes([id, value]) + 1;
export class ByteCache<T> {
  private entries = new Map<string, { value: T; bytes: number }>();
  bytes = 0;
  constructor(
    readonly budget: number,
    private onDelete?: (id: string) => void,
  ) {}
  get(id: string): T | undefined {
    const entry = this.entries.get(id);
    if (!entry) return;
    this.entries.delete(id);
    this.entries.set(id, entry);
    return entry.value;
  }
  set(id: string, value: T, bytes = encodedBytes(value) * 4) {
    this.delete(id);
    if (bytes > this.budget) return;
    this.entries.set(id, { value, bytes });
    this.bytes += bytes;
    while (this.bytes > this.budget) this.delete(this.entries.keys().next().value!);
  }
  delete(id: string) {
    const entry = this.entries.get(id);
    if (entry) this.bytes -= entry.bytes;
    this.entries.delete(id);
    if (entry) this.onDelete?.(id);
  }
  clear() {
    for (const id of this.entries.keys()) this.onDelete?.(id);
    this.entries.clear();
    this.bytes = 0;
  }
}
export const request = <T>(req: IDBRequest<T>) =>
  new Promise<T>((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
export function completed(tx: IDBTransaction) {
  return new Promise<void>((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onabort = () =>
      reject(tx.error ?? new OpenSheetError('ABORTED', 'Storage transaction aborted'));
    tx.onerror = () => {}; // onabort carries the final result
  });
}
const encode = (id: IDBValidKey, value: unknown) => {
  const data =
    value instanceof Uint8Array ? value : new TextEncoder().encode(JSON.stringify([id, value]));
  const result = new Uint8Array(data.length + 1);
  result[0] = value instanceof Uint8Array ? 1 : 0;
  result.set(data, 1);
  return result;
};
const decode = <T>(value: unknown, id: IDBValidKey): T | undefined => {
  if (value === undefined) return undefined;
  assert(value instanceof Uint8Array, 'CORRUPT_STORAGE', 'Invalid encoded storage record');
  assert(value[0] === 0 || value[0] === 1, 'CORRUPT_STORAGE', 'Unsupported storage format');
  if (value[0] === 1) return value.subarray(1) as T;
  let tuple: unknown;
  try {
    tuple = JSON.parse(
      new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(value.subarray(1)),
    );
  } catch {
    throw new OpenSheetError(
      'CORRUPT_STORAGE',
      'Invalid storage record encoding; restore a backup',
    );
  }
  assert(
    Array.isArray(tuple) &&
      tuple.length === 2 &&
      (typeof id === 'string' ? tuple[0] === id : JSON.stringify(tuple[0]) === JSON.stringify(id)),
    'CORRUPT_STORAGE',
    'Invalid storage record envelope; restore a backup',
  );
  return tuple[1] as T;
};

function accountedRecordLength(id: string, record: unknown, ledger: unknown): number {
  const size = decode<number>(ledger, id);
  assert(
    Number.isSafeInteger(size) && size! > 0,
    'CORRUPT_STORAGE',
    'Missing or invalid storage ledger; restore a backup',
  );
  assert(
    record instanceof Uint8Array && record.byteLength === size,
    'CORRUPT_STORAGE',
    'Record length differs from storage ledger; restore a backup',
  );
  return size!;
}

export type SavedHeadCheck = { id: string; signature: string };

export class Database {
  private constructor(readonly db: IDBDatabase) {}
  static async open(name = 'opensheet') {
    try {
      const factory = globalThis.indexedDB;
      assert(
        factory && typeof factory.open === 'function',
        'STORAGE_UNAVAILABLE',
        'IndexedDB is required for local persistence; enable site storage or use a supported browser',
      );
      const req = factory.open(name, 1);
      req.onupgradeneeded = () => {
        req.result.createObjectStore('sizes');
        req.result.createObjectStore('heads');
        req.result.createObjectStore('records');
        req.result.createObjectStore('scratch');
      };
      const db = await request(req);
      db.onversionchange = () => db.close();
      return new Database(db);
    } catch (error) {
      if ((error as { name?: unknown })?.name === 'SecurityError')
        throw new OpenSheetError(
          'STORAGE_UNAVAILABLE',
          'IndexedDB access was denied; enable site storage or use a supported browser context',
        );
      throw error;
    }
  }
  get<T>(store: string, id: IDBValidKey) {
    return request<unknown>(this.db.transaction(store).objectStore(store).get(id)).then((value) =>
      decode<T>(value, id),
    );
  }
  /** Read contiguous, size-accounted JSON scratch records in one IndexedDB request. */
  async readScratchBatch<T>(ids: readonly string[], maxBytes: number): Promise<T[]> {
    const range = IDBKeyRange.bound(ids[0], ids[ids.length - 1]);
    const records = await request<unknown[]>(
      this.db.transaction('scratch').objectStore('scratch').getAll(range, ids.length),
    );
    assert(records.length === ids.length, 'CORRUPT_STORAGE', 'Missing sort scratch rows');
    let bytes = 0;
    for (const record of records) {
      assert(
        record instanceof Uint8Array && record[0] === 0,
        'CORRUPT_STORAGE',
        'Invalid sort scratch record',
      );
      bytes += record.byteLength;
    }
    assert(bytes <= maxBytes, 'CORRUPT_STORAGE', 'Sort scratch batch exceeds its recorded size');
    return records.map((record, index) => decode<T>(record, ids[index])!);
  }
  async hasAny(store: string, range: IDBKeyRange) {
    return (
      (await request(this.db.transaction(store).objectStore(store).getKey(range))) !== undefined
    );
  }
  /** Use one read transaction so page compression cannot race its ledger lookup. */
  async readAccountedPage(id: string): Promise<Uint8Array> {
    const tx = this.db.transaction(['records', 'sizes']);
    const [record, ledger] = await Promise.all([
      request<unknown>(tx.objectStore('records').get(id)),
      request<unknown>(tx.objectStore('sizes').get(id)),
    ]);
    assert(
      record instanceof Uint8Array && record[0] === 1,
      'CORRUPT_STORAGE',
      'Invalid stored page record',
    );
    accountedRecordLength(id, record, ledger);
    return record.subarray(1);
  }
  /** Compare raw record lengths with their ledger entries in bounded read transactions. */
  async recordSizes(ids: readonly string[]): Promise<number[]> {
    const result: number[] = [];
    for (let start = 0; start < ids.length; start += 128) {
      const batch = ids.slice(start, start + 128);
      const tx = this.db.transaction(['records', 'sizes']);
      const records = tx.objectStore('records'),
        sizes = tx.objectStore('sizes');
      await new Promise<void>((resolve, reject) => {
        let index = 0;
        const next = () => {
          if (index === batch.length) return resolve();
          const id = batch[index];
          const ledger = sizes.get(id);
          const record = records.get(id);
          let pending = 2;
          const check = () => {
            if (--pending !== 0) return;
            try {
              result.push(accountedRecordLength(id, record.result, ledger.result));
              index++;
              next();
            } catch (error) {
              reject(error);
            }
          };
          ledger.onerror = () => reject(ledger.error);
          record.onerror = () => reject(record.error);
          ledger.onsuccess = record.onsuccess = check;
        };
        next();
      });
    }
    return result;
  }
  async write(
    store: string,
    puts: Array<[IDBValidKey, unknown]>,
    deletes: Array<IDBValidKey | IDBKeyRange> = [],
    signal?: AbortSignal,
    removeScratchKey?: string,
    sourceHead?: SavedHeadCheck,
  ) {
    signal?.throwIfAborted();
    assert(
      !sourceHead || store === 'heads',
      'INVALID_ARGUMENT',
      'Source checks require a head transaction',
    );
    const stores = store === 'records' ? [store, 'sizes'] : [store];
    if (removeScratchKey !== undefined) stores.push('scratch');
    const tx = this.db.transaction(stores, 'readwrite');
    const done = completed(tx);
    const target = tx.objectStore(store);
    const ledger = store === 'records' ? tx.objectStore('sizes') : undefined;
    let abortedBySignal = false;
    const abort = () => {
      try {
        tx.abort();
        abortedBySignal = true;
      } catch {
        // A completed or already-aborted transaction cannot be cancelled here.
      }
    };
    signal?.addEventListener('abort', abort, { once: true });
    if (signal?.aborted) abort();
    try {
      const queueWrites = () => {
        for (const id of deletes) {
          target.delete(id);
          ledger?.delete(id);
        }
        for (const [id, value] of puts) {
          target.put(encode(id, value), id);
          ledger?.put(encode(id, recordBytes(id, value)), id);
        }
        if (removeScratchKey !== undefined) tx.objectStore('scratch').delete(removeScratchKey);
      };
      if (sourceHead) {
        const checked = new Promise<void>((resolve, reject) => {
          const prior = target.get(sourceHead.id);
          prior.onerror = () => reject(prior.error);
          prior.onsuccess = () => {
            try {
              assert(
                JSON.stringify(decode(prior.result, sourceHead.id)) === sourceHead.signature,
                'REVISION_CONFLICT',
                'Source workbook changed before migration publication',
              );
              // Enqueue the destination write while this readwrite transaction is active.
              queueWrites();
              resolve();
            } catch (error) {
              reject(error);
              try {
                tx.abort();
              } catch {
                /* The write may already have aborted the transaction. */
              }
            }
          };
        });
        await Promise.all([checked, done]);
      } else {
        queueWrites();
        await done;
      }
    } catch (error) {
      // Synchronous put/delete exceptions must not auto-commit earlier queued writes.
      try {
        tx.abort();
      } catch {
        /* Transaction may already be aborted. */
      }
      await done.catch(() => {});
      if (abortedBySignal) throw signal!.reason;
      throw error;
    } finally {
      signal?.removeEventListener('abort', abort);
    }
  }
  /** Remove one workbook atomically, including its size ledger and staging records. */
  async deleteWorkbook(id: string, range: IDBKeyRange) {
    const tx = this.db.transaction(['heads', 'records', 'sizes', 'scratch'], 'readwrite');
    const done = completed(tx);
    try {
      tx.objectStore('heads').delete(id);
      tx.objectStore('records').delete(range);
      tx.objectStore('sizes').delete(range);
      tx.objectStore('scratch').delete(range);
      await done;
    } catch (error) {
      try {
        tx.abort();
      } catch {
        /* Transaction may already be aborted. */
      }
      await done.catch(() => {});
      throw error;
    }
  }
  /** Read bounded key batches without decoding values. The consumer may delete yielded keys. */
  async *scanKeys(store: string, range: IDBKeyRange, batch = 256) {
    assert(Number.isSafeInteger(batch) && batch > 0, 'INVALID_ARGUMENT', 'Invalid scan batch');
    let remaining = range;
    while (true) {
      const target = this.db.transaction(store).objectStore(store);
      const keys = await request(target.getAllKeys(remaining, batch));
      if (!keys.length) return;
      const last = keys.at(-1)!;
      const finished =
        keys.length < batch ||
        (range.upper !== undefined && indexedDB.cmp(last, range.upper) === 0);
      yield keys;
      if (finished) return;
      remaining =
        range.upper === undefined
          ? IDBKeyRange.lowerBound(last, true)
          : IDBKeyRange.bound(last, range.upper, true, range.upperOpen);
    }
  }
  async *scan<T>(
    store: string,
    range: IDBKeyRange,
    batch = 32,
    maxBytes = Infinity,
  ): AsyncGenerator<Array<[IDBValidKey, T]>> {
    assert(
      Number.isSafeInteger(batch) && batch > 0 && maxBytes > 0,
      'INVALID_ARGUMENT',
      'Invalid scan batch',
    );
    let after: IDBValidKey | undefined;
    while (true) {
      const tx = this.db.transaction(store);
      const target = tx.objectStore(store);
      const rows: Array<[IDBValidKey, T]> = [];
      let bytes = 0;
      await new Promise<void>((resolve, reject) => {
        const req = target.openCursor(
          after === undefined
            ? range
            : range.upper === undefined
              ? IDBKeyRange.lowerBound(after, true)
              : IDBKeyRange.bound(after, range.upper, true, range.upperOpen),
        );
        req.onerror = () => reject(req.error);
        req.onsuccess = () => {
          try {
            const cursor = req.result;
            if (!cursor || rows.length === batch) {
              resolve();
              return;
            }
            const encoded = cursor.value;
            assert(
              encoded instanceof Uint8Array,
              'CORRUPT_STORAGE',
              'Invalid encoded storage record',
            );
            // Always allow one record so a large page cannot prevent cursor progress.
            if (rows.length && bytes + encoded.byteLength > maxBytes) {
              resolve();
              return;
            }
            rows.push([cursor.key, decode<T>(encoded, cursor.key)!]);
            bytes += encoded.byteLength;
            cursor.continue();
          } catch (error) {
            reject(error);
          }
        };
      });
      if (!rows.length) return;
      after = rows.at(-1)![0];
      yield rows;
      if (range.upper !== undefined && indexedDB.cmp(after, range.upper) === 0) return;
    }
  }
  close() {
    this.db.close();
  }
}
