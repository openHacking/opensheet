import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

for (const phase of ['before-commit', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash ${phase} of a multi-page edit recovers values and history`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await page.route('**/edit-crash.worker.js', (route) =>
      route.fulfill({
        contentType: 'text/javascript',
        body: `
import { serveWorker } from ${JSON.stringify(`${core}/worker-runtime.ts`)};
let phase, editRequest;
const scope = {
  onmessage: null,
  postMessage(message) {
    if (phase !== 'before-ack' || message.id !== editRequest || message.error)
      self.postMessage(message);
  },
};
serveWorker(scope);
self.onmessage = (event) => {
  if (event.data.editCrashPhase) phase = event.data.editCrashPhase;
  else {
    if (phase && event.data.method === 'execute' && editRequest === undefined)
      editRequest = event.data.id;
    scope.onmessage(event);
  }
};
const put = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (value, key) {
  const request = put.call(this, value, key);
  if (editRequest === undefined || this.name !== 'heads') return request;
  if (phase === 'before-commit') {
    const tx = this.transaction;
    request.addEventListener('success', () => {
      const keepAlive = () => { tx.objectStore('heads').get(key).onsuccess = keepAlive; };
      keepAlive();
      self.postMessage({ editCrashBoundary: phase });
    }, { once: true });
  } else if (phase === 'before-ack') {
    this.transaction.addEventListener('complete', () => {
      self.postMessage({ editCrashBoundary: phase });
    }, { once: true });
  }
  return request;
};
`,
      }),
    );
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, phase }) => {
        const { BLOCK_ROWS, Workbook, createWorkbookFile }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${core}/index.ts`);
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = 'edit-browser-crash-' + crypto.randomUUID();
        const worker = new Worker('/edit-crash.worker.js', { type: 'module' });
        const last = 2 * BLOCK_ROWS + 1;
        const file = createWorkbookFile({
          sheets: [
            { name: 'Data', rows: last, columns: 1 },
            { name: 'Totals', rows: 1, columns: 1 },
          ],
        });
        const book = await new Workbook(file, { database, workerFactory: () => worker }).ready();
        const [data, totals] = book.getSheets();
        const target = data.range(`A1:A${last}`);
        const total = totals.range('A1');
        const matrix = (values: number[]) =>
          Array.from({ length: last }, (_, row) => [
            row % BLOCK_ROWS === 0 ? values[row / BLOCK_ROWS] : null,
          ]);
        await target.setValues(matrix([11, 22, 33]));
        await total.setFormulas([[`SUM(Data!A1:A${last})`]]);
        await data.range(`A${last}`).setValues([[99]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const priorRevision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await target.setValues(matrix([44, 55, 66]));
          if ((await total.getValues())[0][0] !== 165)
            throw new Error('Acknowledged formula total is stale');
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.editCrashBoundary) resolve(data.editCrashBoundary);
            });
          });
          worker.postMessage({ editCrashPhase: phase });
          const early = target.setValues(matrix([44, 55, 66])).then(() => 'acknowledged');
          if ((await Promise.race([early, boundary])) !== phase)
            throw new Error('Edit acknowledged before the designated crash boundary');
        }
        return {
          database,
          id: book.id,
          last,
          blockRows: BLOCK_ROWS,
          priorRevision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, phase },
    );
    expect(checkpoint.observed).toBe(checkpoint.priorRevision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, last }) => {
        const { openWorkbook, BLOCK_ROWS }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const book = await openWorkbook(id, { database });
        try {
          const [data, totals] = book.getSheets();
          const values = () => data.range(`A1:A${last}`).getValues();
          const total = () => totals.range('A1').getValues();
          const initial = { values: await values(), total: await total() };
          const readOnly = book.isReadOnly;
          const audit = await book.verifyHistory();
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const undone = await book.undo();
          const afterUndo = { values: await values(), total: await total() };
          const redone = await book.redo();
          const afterRedo = { values: await values(), total: await total() };
          const replayedBranch = await book.redo();
          return {
            initial,
            readOnly,
            audit,
            raw,
            bytes,
            undone,
            afterUndo,
            redone,
            afterRedo,
            replayedBranch,
            branchValue: (await values())[2 * BLOCK_ROWS][0],
            branchTotal: await total(),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        database: checkpoint.database,
        id: checkpoint.id,
        last: checkpoint.last,
      },
    );
    const committed = phase !== 'before-commit';
    const matrix = (values: number[]) =>
      Array.from({ length: checkpoint.last }, (_, row) => [
        row % checkpoint.blockRows === 0 ? values[row / checkpoint.blockRows] : null,
      ]);
    expect(recovered.initial).toEqual({
      values: matrix(committed ? [44, 55, 66] : [11, 22, 33]),
      total: [[committed ? 165 : 66]],
    });
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.priorRevision + Number(committed),
      undoEntries: committed ? 3 : 2,
      redoEntries: committed ? 0 : 1,
    });
    expect(recovered.readOnly).toBe(false);
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.undone).toBe(true);
    expect(recovered.afterUndo).toEqual({
      values: matrix([11, 22, 33]),
      total: [[committed ? 66 : null]],
    });
    expect(recovered.redone).toBe(true);
    expect(recovered.afterRedo).toEqual(recovered.initial);
    expect(recovered.replayedBranch).toBe(!committed);
    expect(recovered.branchValue).toBe(committed ? 66 : 99);
    expect(recovered.branchTotal).toEqual([[committed ? 165 : 132]]);
    if (committed) expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
    else expect(recovered.raw).toEqual(checkpoint.prior);
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
