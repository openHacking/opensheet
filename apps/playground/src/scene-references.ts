/** A saved playground scene reference and its publication revision. */
export interface SceneReference {
  value: string | null;
  revision: number;
  generation?: string;
}

export class CorruptSceneReferenceError extends Error {
  constructor() {
    super('Corrupt scene reference');
  }
}

export const corruptSceneReference = Symbol('corrupt scene reference');

const databaseName = 'opensheet-playground-references';
const storeName = 'references';
const backupCandidatePrefix = 'backup-candidate:';
const backupCandidateIdPattern = /^wb_restore_[0-9a-f]{32}$/;

function backupCandidateKey(id: string) {
  if (!backupCandidateIdPattern.test(id)) throw new Error('Invalid backup candidate ID');
  return `${backupCandidatePrefix}${id}`;
}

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
    throw new CorruptSceneReferenceError();
  const record = value as Record<string, unknown>;
  const keys = Object.keys(record).sort().join(',');
  if (
    (keys !== 'revision,value' &&
      (keys !== 'generation,revision,value' ||
        typeof record.generation !== 'string' ||
        !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(record.generation))) ||
    !validValue(record.value) ||
    !Number.isSafeInteger(record.revision) ||
    (record.revision as number) < 0
  )
    throw new CorruptSceneReferenceError();
  const reference: SceneReference = { value: record.value, revision: record.revision as number };
  if (typeof record.generation === 'string') reference.generation = record.generation;
  return reference;
}

export function sameSceneReference(left: SceneReference | null, right: SceneReference | null) {
  return (
    left?.revision === right?.revision &&
    left?.value === right?.value &&
    left?.generation === right?.generation
  );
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

async function accessBackupCandidates<T>(
  mode: IDBTransactionMode,
  request: (store: IDBObjectStore) => IDBRequest<T>,
): Promise<T> {
  const db = await openReferences();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(storeName, mode);
      const result = request(tx.objectStore(storeName));
      tx.oncomplete = () => resolve(result.result);
      tx.onabort = () => reject(tx.error ?? new Error('Backup candidate transaction aborted'));
    });
  } finally {
    db.close();
  }
}

export async function recordBackupCandidate(id: string) {
  await accessBackupCandidates('readwrite', (store) => store.add(true, backupCandidateKey(id)));
}

export async function listBackupCandidates() {
  const keys = await accessBackupCandidates('readonly', (store) =>
    store.getAllKeys(IDBKeyRange.bound(backupCandidatePrefix, `${backupCandidatePrefix}\uffff`)),
  );
  return keys
    .filter((key): key is string => typeof key === 'string')
    .map((key) => key.slice(backupCandidatePrefix.length))
    .filter((id) => backupCandidateIdPattern.test(id));
}

export function isPendingBackupCandidate(id: string) {
  return accessBackupCandidates('readonly', (store) => store.get(backupCandidateKey(id))).then(
    (value) => value === true,
  );
}

export async function forgetBackupCandidate(id: string) {
  await accessBackupCandidates('readwrite', (store) => store.delete(backupCandidateKey(id)));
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
    { signal: options.signal },
  );
  if (!result) throw new Error('Scene reference initialization failed');
  return result;
}

/** Compares a versioned, absent, or explicitly corrupt record before the write guard. */
export async function compareSceneReference(
  key: string,
  expected: SceneReference | null | typeof corruptSceneReference,
  next: string | null,
  options: {
    signal?: AbortSignal;
    beforeWrite?: () => undefined;
    publishBackupCandidate?: boolean;
  } = {},
): Promise<{ updated: boolean; current: SceneReference | null }> {
  checkKey(key);
  const snapshot =
    expected === null || expected === corruptSceneReference ? expected : checkedReference(expected);
  if (!validValue(next)) throw new Error('Invalid scene reference value');
  const candidateKey = options.publishBackupCandidate ? backupCandidateKey(next ?? '') : undefined;
  let updated = false;
  const current = await update(
    key,
    (existing, corrupt) => {
      if (snapshot === corruptSceneReference ? !corrupt : !sameSceneReference(existing, snapshot))
        return existing;
      const revision = existing?.revision ?? -1;
      if (revision === Number.MAX_SAFE_INTEGER)
        throw new Error('Scene reference revision exhausted');
      options.beforeWrite?.();
      updated = true;
      // A repaired counter must never match a token captured before corruption.
      if (corrupt) return { value: next, revision: 0, generation: crypto.randomUUID() };
      return { ...existing, value: next, revision: revision + 1 };
    },
    { signal: options.signal, allowRepair: snapshot === corruptSceneReference, candidateKey },
  );
  return { updated, current };
}

async function update(
  key: string,
  transform: (current: SceneReference | null, corrupt: boolean) => SceneReference | null,
  {
    signal,
    allowRepair,
    candidateKey,
  }: { signal?: AbortSignal; allowRepair?: boolean; candidateKey?: string },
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
          let current: SceneReference | null = null;
          let corrupt = false;
          if (request.result !== undefined) {
            try {
              current = checkedReference(request.result);
            } catch (error) {
              if (!allowRepair || !(error instanceof CorruptSceneReferenceError)) throw error;
              corrupt = true;
            }
          }
          result = transform(current, corrupt);
          if (!cancelled && result && !sameSceneReference(result, current)) {
            store.put(result, key);
            if (candidateKey) store.delete(candidateKey);
          }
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
