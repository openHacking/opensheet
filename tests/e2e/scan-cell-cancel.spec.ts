import { expect, test } from '@playwright/test';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

for (const [operation, phase] of [
  ['scan', 'active'],
  ['scan', 'queued'],
  ['stream read', 'active'],
  ['stream read', 'queued'],
] as const) {
  test(`cancels the ${phase} ${operation} without affecting a later durable edit`, async ({
    page,
  }) => {
    await page.route('**/engine.worker.js*', async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        body:
          (await response.text()) +
          `
let holdRecord = false, releaseRecord;
addEventListener('message', ({data}) => {
  if (data.armScanRead) { holdRecord = true; postMessage({ scanReadArmed: true }); }
  if (data.method === 'cancelRequest' && data.args[0] > 0)
    postMessage({ scanCancelObserved: true });
  if (data.releaseScanRead && releaseRecord) {
    const release = releaseRecord; releaseRecord = undefined; release();
  }
});
const originalGet = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function(...args) {
  const req = originalGet.apply(this, args);
  if (!holdRecord || this.name !== 'records') return req;
  holdRecord = false;
  return {
    get result() { return req.result; }, get error() { return req.error; },
    set onsuccess(fn) {
      req.onsuccess = (event) => {
        releaseRecord = () => fn(event);
        postMessage({ scanReadStalled: true });
      };
    },
    set onerror(fn) { req.onerror = fn; }
  };
};`,
      });
    });
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ coreUrl, operation, phase }) => {
        const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ coreUrl);
        const storage = { cacheBytes: 0 };
        let book = await createWorkbook(
          { sheets: [{ name: 'Data', rows: 2, columns: 2 }] },
          storage,
        );
        try {
          let [sheet] = book.getSheets();
          await sheet.range('A1:B1').setValues([[7, false]]);
          const revision = book.revision;
          const worker = book.worker as Worker;
          const observe = (matches: (data: MessageEvent['data']) => boolean) =>
            new Promise<boolean>((resolve) => {
              function receive({ data }: MessageEvent) {
                if (matches(data)) finish(true);
              }
              const timer = setTimeout(() => finish(false), 10_000);
              function finish(observed: boolean) {
                clearTimeout(timer);
                worker.removeEventListener('message', receive);
                resolve(observed);
              }
              worker.addEventListener('message', receive);
            });
          const read = async (signal?: AbortSignal) => {
            try {
              if (operation === 'scan') {
                const result = await book.scanCells(sheet.id, {
                  fields: ['value'],
                  limit: 1,
                  signal,
                });
                return result.cells[0].value;
              }
              for await (const batch of sheet.range('A1:B1').stream({ signal }))
                return batch.calculated['0:0'];
            } catch (error) {
              if (error instanceof DOMException && error.name === 'AbortError') return error.name;
              return (error as { code?: string }).code;
            }
          };
          const armed = observe((data) => data.scanReadArmed);
          worker.postMessage({ method: 'cancelRequest', args: [-1], armScanRead: true });
          if (!(await armed)) throw new Error('Record read was not armed');
          const stalled = observe((data) => data.scanReadStalled);
          const active = new AbortController();
          const first = read(active.signal);
          if (!(await stalled)) throw new Error('First request did not read the stored page');
          const cancelObserved = observe((data) => data.scanCancelObserved);
          const workerRejected = observe((data) => data.error?.code === 'ABORTED');
          let second;
          if (phase === 'active') active.abort();
          else {
            const queued = new AbortController();
            second = read(queued.signal);
            queued.abort();
          }
          const sawCancel = await cancelObserved;
          worker.postMessage({ method: 'cancelRequest', args: [-1], releaseScanRead: true });
          const firstResult = await first;
          const secondResult = second ? await second : null;
          const afterReadRevision = book.revision;
          await sheet.range('A1').setValues([[9]]);
          const id = book.id;
          await book.close();
          book = await openWorkbook(id, storage);
          [sheet] = book.getSheets();
          return {
            sawCancel,
            workerRejected: await workerRejected,
            firstResult,
            secondResult,
            unchanged: afterReadRevision === revision,
            revisionAdvance: book.revision - revision,
            reopened: await sheet.range('A1:B1').getValues(),
            readAfterReopen: await read(),
          };
        } finally {
          await book.deleteStorage();
        }
      },
      { coreUrl, operation, phase },
    );
    expect(result).toEqual({
      sawCancel: true,
      workerRejected: true,
      firstResult: phase === 'active' ? (operation === 'scan' ? 'ABORTED' : 'AbortError') : 7,
      secondResult: phase === 'queued' ? (operation === 'scan' ? 'ABORTED' : 'AbortError') : null,
      unchanged: true,
      revisionAdvance: 1,
      reopened: [[9, false]],
      readAfterReopen: 9,
    });
  });
}

test('an already aborted or invalid scan signal never posts a request', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const worker = (book as unknown as { worker: Worker }).worker;
    const postMessage = worker.postMessage.bind(worker);
    let requests = 0;
    worker.postMessage = (message: { method: string }, ...args: any[]) => {
      if (message.method === 'scanCells') requests++;
      Reflect.apply(postMessage, worker, [message, ...args]);
    };
    try {
      const controller = new AbortController();
      controller.abort();
      const code = await book.scanCells(sheet.id, { signal: controller.signal }).then(
        () => 'completed',
        (error: { code: string }) => error.code,
      );
      const invalid = await book.scanCells(sheet.id, { signal: {} as AbortSignal }).then(
        () => 'completed',
        (error: { code: string }) => error.code,
      );
      return { code, invalid, requests };
    } finally {
      worker.postMessage = postMessage;
    }
  });
  expect(result).toEqual({ code: 'ABORTED', invalid: 'INVALID_ARGUMENT', requests: 0 });
});

for (const fixture of ['cell count', 'text size'] as const) {
  test(`a cached scan can be cancelled at its ${fixture} checkpoint`, async ({ page }) => {
    await page.route('**/engine.worker.js*', async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        body:
          (await response.text()) +
          `
let armCheckpoint = false, releaseCheckpoint;
let recordReads = 0;
const originalGet = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function(...args) {
  if (armCheckpoint && this.name === 'records') recordReads++;
  return originalGet.apply(this, args);
};
const NativeMessageChannel = MessageChannel;
self.MessageChannel = class extends NativeMessageChannel {
  constructor() {
    super();
    if (!armCheckpoint) return;
    armCheckpoint = false;
    const send = this.port2.postMessage.bind(this.port2);
    this.port2.postMessage = (...args) => {
      releaseCheckpoint = () => send(...args);
      postMessage({ scanCheckpointHeld: recordReads });
    };
  }
};
addEventListener('message', ({data}) => {
  if (data.armCheckpoint) {
    armCheckpoint = true;
    recordReads = 0;
    postMessage({ scanCheckpointArmed: true });
  }
  if (data.method === 'cancelRequest' && data.args[0] > 0 && releaseCheckpoint) {
    releaseCheckpoint();
    releaseCheckpoint = undefined;
  }
});`,
      });
    });
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ coreUrl, fixture }) => {
        const { createWorkbook } = await import(/* @vite-ignore */ coreUrl);
        const book = await createWorkbook({ sheets: [{ name: 'Data', rows: 34, columns: 32 }] });
        try {
          const [sheet] = book.getSheets();
          const text = '🦊'.repeat(16384);
          if (fixture === 'text size')
            await sheet.range('A1:A34').setValues(Array.from({ length: 34 }, () => [text]));
          else
            await sheet
              .range('A1:AF32')
              .setValues(
                Array.from({ length: 32 }, (_, row) =>
                  Array.from({ length: 32 }, (_, column) => row * 32 + column),
                ),
              );
          const cursor =
            fixture === 'text size'
              ? (await book.scanCells(sheet.id, { limit: 1 })).cursor
              : undefined;
          if (fixture === 'text size' && !cursor) throw new Error('Missing starting cursor');
          const first = await book.scanCells(sheet.id, { cursor });
          const worker = book.worker as Worker;
          const observe = (field: string) =>
            new Promise<unknown>((resolve, reject) => {
              const timer = setTimeout(() => {
                worker.removeEventListener('message', receive);
                reject(new Error(`Worker did not report ${field}`));
              }, 10_000);
              function receive({ data }: MessageEvent) {
                if (!Object.hasOwn(data, field)) return;
                clearTimeout(timer);
                worker.removeEventListener('message', receive);
                resolve(data[field]);
              }
              worker.addEventListener('message', receive);
            });
          const armed = observe('scanCheckpointArmed');
          worker.postMessage({ method: 'cancelRequest', args: [-1], armCheckpoint: true });
          await armed;
          const held = observe('scanCheckpointHeld');
          const controller = new AbortController();
          const scanning = book.scanCells(sheet.id, { cursor, signal: controller.signal }).then(
            () => 'completed',
            (error: { code: string }) => error.code,
          );
          const readsAtYield = await held;
          controller.abort();
          const cancelled = await scanning;
          const retry = await book.scanCells(sheet.id, { cursor });
          return {
            readsAtYield,
            cancelled,
            length: retry.cells.length,
            sameBatch: JSON.stringify(retry) === JSON.stringify(first),
            sameRevision: retry.revision === first.revision,
          };
        } finally {
          await book.deleteStorage();
        }
      },
      { coreUrl, fixture },
    );
    expect(result).toEqual({
      readsAtYield: 0,
      cancelled: 'ABORTED',
      length: fixture === 'text size' ? 32 : 1024,
      sameBatch: true,
      sameRevision: true,
    });
  });
}
