/** A saved playground scene reference and its publication revision. */
export interface SceneReference {
  value: string | null;
  revision: number;
}

const databaseName = 'opensheet-playground-references';
const storeName = 'references';

function validValue(value: unknown): value is string | null {
  return (
    value === null ||
    (typeof value === 'string' &&
      value.length > 0 &&
      value.length <= 100 &&
      /^[\w-]+$/.test(value) &&
      !['__proto__', 'constructor', 'prototype'].includes(value))
  );
}

function checkKey(key: string) {
  if (!/^[a-z][a-z0-9-]{0,63}$/.test(key)) throw new Error('Invalid scene reference key');
}

function checkedReference(value: unknown): SceneReference {
  if (!value || typeof value !== 'object' || Array.isArray(value))
    throw new Error('Corrupt scene reference');
  const record = value as Record<string, unknown>;
  if (
    Object.keys(record).sort().join(',') !== 'revision,value' ||
    !validValue(record.value) ||
    !Number.isSafeInteger(record.revision) ||
    (record.revision as number) < 0
  )
    throw new Error('Corrupt scene reference');
  return { value: record.value, revision: record.revision as number };
}

async function openReferences(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(databaseName, 1);
    let blocked = false;
    request.onupgradeneeded = () => request.result.createObjectStore(storeName);
    request.onblocked = () => {
      blocked = true;
      reject(new Error('Scene reference database is blocked'));
    };
    request.onerror = () => reject(request.error ?? new Error('Cannot open scene references'));
    request.onsuccess = () => {
      const db = request.result;
      if (blocked) {
        db.close();
        return;
      }
      db.onversionchange = () => db.close();
      resolve(db);
    };
  });
}

/** Reads an existing record without initializing or consulting legacy storage. */
export async function readSceneReference(key: string): Promise<SceneReference | null> {
  checkKey(key);
  const db = await openReferences();
  return new Promise((resolve, reject) => {
    let result: SceneReference | null = null;
    let failure: unknown;
    try {
      const tx = db.transaction(storeName, 'readonly');
      const request = tx.objectStore(storeName).get(key);
      request.onsuccess = () => {
        try {
          result = request.result === undefined ? null : checkedReference(request.result);
        } catch (error) {
          failure = error;
          tx.abort();
        }
      };
      tx.oncomplete = () => {
        db.close();
        resolve(result);
      };
      tx.onabort = () => {
        db.close();
        reject(failure ?? tx.error ?? new Error('Scene reference transaction aborted'));
      };
      tx.onerror = () => {
        /* onabort reports the failure */
      };
    } catch (error) {
      db.close();
      reject(error);
    }
  });
}

/** Initializes a missing record. A legacy reader runs only after the transaction finds no record. */
export async function initializeSceneReference(
  key: string,
  legacy: string | null | (() => string | null),
  options: { signal?: AbortSignal } = {},
): Promise<SceneReference> {
  checkKey(key);
  if (typeof legacy !== 'function' && !validValue(legacy))
    throw new Error('Invalid legacy scene reference');
  const result = await update(
    key,
    (current) => {
      if (current) return current;
      const value = typeof legacy === 'function' ? legacy() : legacy;
      if (!validValue(value)) throw new Error('Invalid legacy scene reference');
      return { value, revision: 0 };
    },
    options.signal,
  );
  if (!result) throw new Error('Scene reference initialization failed');
  return result;
}

/** Compares a versioned or absent record before running the synchronous write guard. */
export async function compareSceneReference(
  key: string,
  expected: SceneReference | null,
  next: string | null,
  options: { signal?: AbortSignal; beforeWrite?: () => undefined } = {},
): Promise<{ updated: boolean; current: SceneReference | null }> {
  checkKey(key);
  const snapshot = expected === null ? null : checkedReference(expected);
  if (!validValue(next)) throw new Error('Invalid scene reference value');
  let updated = false;
  const current = await update(
    key,
    (existing) => {
      if (existing?.revision !== snapshot?.revision || existing?.value !== snapshot?.value)
        return existing;
      const revision = existing?.revision ?? -1;
      if (revision === Number.MAX_SAFE_INTEGER)
        throw new Error('Scene reference revision exhausted');
      options.beforeWrite?.();
      updated = true;
      return { value: next, revision: revision + 1 };
    },
    options.signal,
  );
  return { updated, current };
}

async function update(
  key: string,
  transform: (current: SceneReference | null) => SceneReference | null,
  signal?: AbortSignal,
): Promise<SceneReference | null> {
  signal?.throwIfAborted();
  const db = await openReferences();
  if (signal?.aborted) {
    db.close();
    signal.throwIfAborted();
  }
  return new Promise((resolve, reject) => {
    let result: SceneReference | null = null;
    let failure: unknown;
    let tx: IDBTransaction;
    let cancelled = false;
    let cancellationReason: unknown;
    const abort = () => {
      try {
        tx.abort();
        cancelled = true;
        cancellationReason = signal?.reason;
      } catch {
        // A transaction that has already committed cannot be cancelled.
      }
    };
    const cleanup = () => {
      signal?.removeEventListener('abort', abort);
      db.close();
    };
    try {
      tx = db.transaction(storeName, 'readwrite');
      signal?.addEventListener('abort', abort, { once: true });
      const store = tx.objectStore(storeName);
      const request = store.get(key);
      request.onsuccess = () => {
        try {
          const current = request.result === undefined ? null : checkedReference(request.result);
          result = transform(current);
          if (
            !cancelled &&
            result &&
            (!current || result.value !== current.value || result.revision !== current.revision)
          )
            store.put(result, key);
        } catch (error) {
          failure = error;
          if (!cancelled) tx.abort();
        }
      };
      tx.oncomplete = () => {
        cleanup();
        resolve(result);
      };
      tx.onabort = () => {
        cleanup();
        reject(
          cancelled
            ? cancellationReason
            : (failure ?? tx.error ?? new Error('Scene reference transaction aborted')),
        );
      };
      tx.onerror = () => {
        /* onabort reports the failure */
      };
      if (signal?.aborted) abort();
    } catch (error) {
      cleanup();
      reject(error);
    }
  });
}
