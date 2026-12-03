import { expect, test } from '@playwright/test';
import type { CompactionTiming } from '@opensheetjs/core';

type Boundary = { phase: 'before-commit' | 'after-commit'; key: string };
type CompactionEvent = { timing: CompactionTiming } | { boundary: Boundary };

for (const phase of ['abort', 'before-commit', 'after-commit'] as const) {
  test(`background compaction recovers data and history after ${phase}`, async ({ page }) => {
    const core = `/@fs${process.cwd()}/packages/core/src`;
    await page.route('**/compaction-test.worker.js*', (route) =>
      route.fulfill({
        contentType: 'text/javascript',
        body: `
import { serveWorker } from ${JSON.stringify(`${core}/worker-runtime.ts`)};
const originalTimeout = self.setTimeout.bind(self);
const originalClearTimeout = self.clearTimeout.bind(self);
let scheduled = 0, token = 0;
const heldTimers = new Map();
self.setTimeout = (callback, delay, ...args) => {
  if (delay !== 100 && delay !== 1000) return originalTimeout(callback, delay, ...args);
  scheduled++;
  const id = --token;
  heldTimers.set(id, () => callback(...args));
  return id;
};
self.clearTimeout = (id) => {
  if (typeof id === 'number' && id < 0) heldTimers.delete(id);
  else originalClearTimeout(id);
};
let fault = new URL(self.location.href).searchParams.get('fault');
const originalPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (value, key) {
  const request = originalPut.call(this, value, key);
  if (fault && this.name === 'records' && value instanceof Uint8Array &&
      value[0] === 1 && value[1] === 79 && value[2] === 83 && value[3] === 71) {
    const transaction = this.transaction;
    const phase = fault;
    fault = null;
    const reached = () => postMessage({ compactionBoundary: { phase, key } });
    if (phase === 'abort')
      request.addEventListener('success', () => transaction.abort(), { once: true });
    else if (phase === 'before-commit')
      request.addEventListener('success', () => {
        const ledger = transaction.objectStore('sizes');
        const keepAlive = () => { ledger.get(key).onsuccess = keepAlive; };
        const fence = ledger.get(key);
        fence.onsuccess = () => { keepAlive(); reached(); };
      }, { once: true });
    else transaction.oncomplete = reached;
  }
  return request;
};
serveWorker(self);
const handle = self.onmessage;
self.onmessage = (event) => {
  if (event.data.compactionTest === 'inspect') {
    postMessage({ compactionTest: 'inspect', scheduled, pending: heldTimers.size });
  } else if (event.data.compactionTest === 'release') {
    const next = heldTimers.entries().next().value;
    if (next) {
      heldTimers.delete(next[0]);
      next[1]();
    }
    postMessage({ compactionTest: 'release', released: !!next });
  } else handle.call(self, event);
};`,
      }),
    );
    await page.goto('/');
    const result = await page.evaluate(
      async ({ core, phase }) => {
        const { Workbook, createWorkbookFile, openWorkbook } = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const database = 'compaction-test-' + crypto.randomUUID();
        const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 64, columns: 2 }] });
        const connect = (fault?: typeof phase) => {
          const worker = new Worker(`/compaction-test.worker.js${fault ? `?fault=${fault}` : ''}`, {
            type: 'module',
          });
          const command = (kind: 'inspect' | 'release') =>
            new Promise<any>((resolve) => {
              const listener = ({ data }: MessageEvent) => {
                if (data.compactionTest !== kind) return;
                worker.removeEventListener('message', listener);
                resolve(data);
              };
              worker.addEventListener('message', listener);
              worker.postMessage({ compactionTest: kind });
            });
          let report: (result: CompactionEvent) => void;
          let rewrites = 0;
          worker.addEventListener('message', ({ data }) => {
            if (data.compactionBoundary) report({ boundary: data.compactionBoundary });
          });
          return {
            options: {
              database,
              workerFactory: () => worker,
              onCompactionTiming: (timing: CompactionTiming) => {
                rewrites += timing.recordsRewritten;
                report({ timing });
              },
            },
            command,
            get rewrites() {
              return rewrites;
            },
            async compactUntil(done: (sample: CompactionEvent) => boolean) {
              for (let attempt = 0; attempt < 16; attempt++) {
                const timing = new Promise<CompactionEvent>((resolve) => {
                  report = resolve;
                });
                if (!(await command('release')).released)
                  throw new Error('No compaction scheduled');
                const sample = await timing;
                if (done(sample)) return sample;
              }
              throw new Error('No matching compaction sample');
            },
          };
        };
        const readRequest = <T>(request: IDBRequest<T>) =>
          new Promise<T>((resolve, reject) => {
            request.onsuccess = () => resolve(request.result);
            request.onerror = () => reject(request.error);
          });
        const raw = async (id: string) => {
          const db = await readRequest(indexedDB.open(database));
          try {
            const tx = db.transaction(['heads', 'records', 'sizes', 'scratch']);
            const range = IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);
            const entries = async (name: string) => {
              const store = tx.objectStore(name);
              const [keys, values] = await Promise.all([
                readRequest(store.getAllKeys(range)),
                readRequest<Uint8Array[]>(store.getAll(range)),
              ]);
              return keys.map((key, i) => [String(key), [...values[i]]] as const);
            };
            const [head, records, sizes, scratch] = await Promise.all([
              readRequest<Uint8Array>(tx.objectStore('heads').get(id)),
              entries('records'),
              entries('sizes'),
              entries('scratch'),
            ]);
            const ledger = new Map(sizes);
            for (const [key, bytes] of records) {
              const stored = ledger.get(key);
              if (!stored) throw new Error('Missing ledger entry');
              const [name, size] = JSON.parse(
                new TextDecoder().decode(new Uint8Array(stored.slice(1))),
              );
              if (name !== key || size !== bytes.length) throw new Error('Ledger mismatch');
            }
            if (records.length !== sizes.length) throw new Error('Extra ledger entry');
            const charged =
              head.length + [...records, ...sizes].reduce((n, [, bytes]) => n + bytes.length, 0);
            return { head: [...head], records, sizes, scratch, charged };
          } finally {
            db.close();
          }
        };
        const first = connect(phase);
        const book = await new Workbook(file, first.options).ready();
        const empty = await first.command('inspect');
        const sheet = book.getSheets()[0];
        const values = Array.from({ length: 64 }, (_, i) => [`row-${i}-${'x'.repeat(1024)}`]);
        await sheet.range('A1:A64').setValues(values);
        await sheet.range('B1').setValues([[9]]);
        await book.undo();
        const revision = book.revision;
        const id = book.id;
        const saved = await raw(id);

        const follower = connect();
        const reader = await openWorkbook(id, follower.options);
        const readerIsReadOnly = reader.isReadOnly;
        await reader.getSheets()[0].range('A1').getValues();
        const followerTimers = await follower.command('inspect');
        await reader.close();

        const outcome = await first.compactUntil(
          (event) => 'boundary' in event || event.timing.failed,
        );
        const abortHistory = { revision: book.revision, undo: book.canUndo, redo: book.canRedo };
        let abortedBytes: number | undefined;
        if ('boundary' in outcome) {
          book.dispose();
        } else {
          abortedBytes = (await book.storageStats()).bytes;
          await book.close();
        }
        const afterFault = await raw(id);
        const second = connect();
        const reopened = await openWorkbook(id, second.options);
        const afterReopen = await raw(id);
        const result =
          phase === 'after-commit'
            ? undefined
            : await second.compactUntil(
                (event) => 'timing' in event && event.timing.recordsRewritten > 0,
              );
        const afterRetry = await raw(id);
        const restored = reopened.getSheets()[0];
        const validValues =
          JSON.stringify(await restored.range('A1:A64').getValues()) === JSON.stringify(values);
        const retryBytes = (await reopened.storageStats()).bytes;
        const retryRevision = reopened.revision;
        const redo = await reopened.redo();
        const afterRedo = (await restored.range('B1').getValues())[0][0];
        const undo = await reopened.undo();
        const afterUndo = (await restored.range('B1').getValues())[0][0];
        await reopened.deleteStorage();
        reopened.dispose();

        const changedPages = (storage: typeof saved) =>
          storage.records.filter(
            ([key, value], i) =>
              key !== saved.records[i][0] ||
              JSON.stringify(value) !== JSON.stringify(saved.records[i][1]),
          );
        return {
          empty,
          followerTimers,
          readerIsReadOnly,
          outcome,
          acknowledgements: first.rewrites,
          retry: result,
          unchanged: JSON.stringify(afterFault) === JSON.stringify(saved),
          reopenMatches: JSON.stringify(afterReopen) === JSON.stringify(afterFault),
          changedAtFault: changedPages(afterFault).map(([key, value]) => [key, value.slice(0, 4)]),
          abortHistory,
          revision,
          retryRevision,
          abortedBytes,
          savedBytes: saved.charged,
          retryBytes,
          encodedBytes: afterRetry.charged,
          changedPages: changedPages(afterRetry).map(([, value]) => value.slice(0, 4)),
          sameHead: JSON.stringify(afterRetry.head) === JSON.stringify(saved.head),
          scratch: afterRetry.scratch,
          validValues,
          redo,
          undo,
          afterRedo,
          afterUndo,
        };
      },
      { core, phase },
    );

    expect(result.empty).toMatchObject({ scheduled: 0, pending: 0 });
    expect(result.readerIsReadOnly).toBe(true);
    expect(result.followerTimers).toMatchObject({ scheduled: 0, pending: 0 });
    expect(result.acknowledgements).toBe(0);
    expect(result.reopenMatches).toBe(true);
    if (phase === 'abort') {
      expect(result.outcome).toMatchObject({
        timing: { failed: true, recordsRead: 1, recordsRewritten: 0 },
      });
      expect(result.abortedBytes).toBe(result.savedBytes);
    } else {
      expect(result.outcome).toMatchObject({ boundary: { phase } });
    }
    if (phase === 'after-commit') {
      if (!('boundary' in result.outcome)) throw new Error('Missing commit boundary');
      expect(result.changedAtFault).toEqual([[result.outcome.boundary.key, [1, 79, 83, 71]]]);
      expect(result.retry).toBeUndefined();
    } else {
      expect(result.unchanged).toBe(true);
      expect(result.retry).toMatchObject({
        timing: { failed: false, recordsRead: 1, recordsRewritten: 1 },
      });
    }
    expect(result.abortHistory).toEqual({ revision: result.revision, undo: true, redo: true });
    expect(result.retryRevision).toBe(result.revision);
    expect(result.retryBytes).toBe(result.encodedBytes);
    expect(result.retryBytes).toBeLessThan(result.savedBytes);
    expect(result.changedPages).toEqual([[1, 79, 83, 71]]);
    expect(result.sameHead).toBe(true);
    expect(result.scratch).toEqual([]);
    expect(result.validValues).toBe(true);
    expect(result).toMatchObject({ redo: true, undo: true, afterRedo: 9, afterUndo: null });
  });
}
