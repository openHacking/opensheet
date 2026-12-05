import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const limit = 100;
const recoveryWorker = '/history-recovery-abort.worker.js';

function history(head: number[]) {
  const [, { past, future }]: [string, { past: string[]; future: string[] }] = JSON.parse(
    new TextDecoder().decode(Uint8Array.from(head.slice(1))),
  );
  return { past, future };
}

for (const phase of ['before-commit', 'head-committed', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash ${phase} of history pruning recovers the retained suffix`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(90_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, storageModule, workerPath, phase, limit }) => {
        const { Workbook, createWorkbookFile }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `history-retention-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const file = createWorkbookFile({ sheets: [{ name: 'History', rows: 1, columns: 1 }] });
        file.sheets[0].blocks.push({
          row: 0,
          column: 0,
          data: { numbers: { positions: [0], values: [0] } },
        });
        const book = await new Workbook(file, { database, workerFactory: () => worker }).ready();
        const cell = book.getSheets()[0].range('A1');
        for (let n = 1; n <= limit; n++) await cell.setValues([[n]]);
        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await cell.setValues([[limit + 1]]);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const edit = cell.setValues([[limit + 1]]).then(() => 'acknowledged');
          if ((await Promise.race([edit, boundary])) !== phase)
            throw new Error('Edit acknowledged before the crash boundary');
        }
        return { database, id: book.id, revision, prior, acknowledged, observed: book.revision };
      },
      { core, storageModule, workerPath: headCrashWorker, phase, limit },
    );
    expect(saved.observed).toBe(saved.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    if (phase === 'head-committed') {
      await reopened.route(`**${recoveryWorker}`, (route) =>
        route.fulfill({
          contentType: 'text/javascript',
          body: `
import { serveWorker } from ${JSON.stringify(`${core}/worker-runtime.ts`)};
const remove = IDBObjectStore.prototype.delete;
let armed = true;
IDBObjectStore.prototype.delete = function (key) {
  const request = remove.call(this, key);
  if (armed && this.name === 'sizes') {
    armed = false;
    const transaction = this.transaction;
    request.addEventListener('success', () => {
      transaction.abort();
      self.postMessage({ abortedRecoveryKey: key });
    }, { once: true });
  }
  return request;
};
serveWorker(self);`,
        }),
      );
    }
    await reopened.goto('/');
    const { database, id } = saved;
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, limit, recoveryWorker }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        let recoveryFault;
        if (recoveryWorker) {
          const worker = new Worker(recoveryWorker, { type: 'module' });
          let abortedKey: string | undefined;
          worker.addEventListener('message', ({ data }) => {
            if (data.abortedRecoveryKey) abortedKey = data.abortedRecoveryKey;
          });
          const error = await openWorkbook(id, { database, workerFactory: () => worker }).then(
            async (unexpected) => {
              await unexpected.close();
              return 'accepted';
            },
            (failure: { code?: string }) => failure.code,
          );
          const afterAbort = await readCompactionStorage(database, id);
          recoveryFault = {
            error,
            abortedKey,
            preserved: JSON.stringify(afterAbort) === JSON.stringify(staged),
          };
        }
        const book = await openWorkbook(id, { database });
        try {
          const raw = await readCompactionStorage(database, id);
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          const cell = book.getSheets()[0].range('A1');
          const read = async () => (await cell.getValues())[0][0];
          const initial = await read();
          const undone = [];
          for (let i = 0; i < limit; i++) {
            if (!(await book.undo())) throw new Error(`Missing undo step ${i + 1}`);
            undone.push(await read());
          }
          const extraUndo = await book.undo();
          const oldest = await book.verifyHistory();
          const redone = [];
          for (let i = 0; i < limit; i++) {
            if (!(await book.redo())) throw new Error(`Missing redo step ${i + 1}`);
            redone.push(await read());
          }
          return {
            staged,
            recoveryFault,
            raw,
            audit,
            bytes,
            initial,
            undone,
            extraUndo,
            oldest,
            redone,
            extraRedo: await book.redo(),
            readOnly: book.isReadOnly,
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        database,
        id,
        limit,
        recoveryWorker: phase === 'head-committed' ? recoveryWorker : undefined,
      },
    );

    const committed = phase !== 'before-commit';
    const originalHistory = history(saved.prior.head);
    const retained = history(recovered.raw.head);
    expect(originalHistory.past).toHaveLength(limit);
    expect(originalHistory.future).toEqual([]);
    expect(recovered.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      undoEntries: limit,
      redoEntries: 0,
    });
    expect(recovered.oldest).toMatchObject({ undoEntries: 0, redoEntries: limit });
    expect(recovered.initial).toBe(limit + Number(committed));
    expect(recovered.undone).toEqual(
      Array.from({ length: limit }, (_, i) => limit - i - 1 + Number(committed)),
    );
    expect(recovered.redone).toEqual(
      Array.from({ length: limit }, (_, i) => i + 1 + Number(committed)),
    );
    expect(recovered).toMatchObject({ extraRedo: false, extraUndo: false, readOnly: false });
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.raw.scratch).toEqual([]);

    const priorPages = saved.prior.records.filter(([, bytes]) => bytes[0] === 1);
    const initialPage = priorPages.filter(([, bytes]) => {
      const value = decodeBlock(Uint8Array.from(bytes.slice(1))).cell(0)?.input;
      return value?.type === 'number' && value.value === 0;
    });
    expect(initialPage).toHaveLength(1);
    const expired = [originalHistory.past[0], initialPage[0][0]];
    const presence = (raw: typeof recovered.raw) => {
      const records = new Set(raw.records.map(([key]) => key));
      const ledger = new Set(raw.sizes.map(([key]) => key));
      return expired.map((key) => [records.has(key), ledger.has(key)]);
    };
    if (committed) {
      expect(retained.past.slice(0, -1)).toEqual(originalHistory.past.slice(1));
      expect(originalHistory.past).not.toContain(retained.past.at(-1));
      expect(presence(recovered.raw)).toEqual([
        [false, false],
        [false, false],
      ]);
      expect(recovered.raw.head).toEqual(recovered.staged.head);
      if (phase === 'head-committed') {
        expect(presence(recovered.staged)).toEqual([
          [true, true],
          [true, true],
        ]);
        const recoveredKeys = new Set(recovered.raw.records.map(([key]) => key));
        const reclaimed = recovered.staged.records
          .map(([key]) => key)
          .filter((key) => !recoveredKeys.has(key));
        expect(recovered.recoveryFault).toMatchObject({ error: 'ABORTED', preserved: true });
        expect(reclaimed).toContain(recovered.recoveryFault?.abortedKey);
      }
      if (phase === 'after-ack') expect(recovered.raw).toEqual(saved.acknowledged);
    } else {
      expect(retained).toEqual(originalHistory);
      expect(recovered.staged.head).toEqual(saved.prior.head);
      const priorKeys = new Set(saved.prior.records.map(([key]) => key));
      const unpublished = recovered.staged.records.filter(([key]) => !priorKeys.has(key));
      expect(unpublished).toHaveLength(3);
      const unpublishedPages = unpublished.filter(([, bytes]) => bytes[0] === 1);
      expect(unpublishedPages).toHaveLength(1);
      expect(decodeBlock(Uint8Array.from(unpublishedPages[0][1].slice(1))).cell(0)?.input).toEqual({
        type: 'number',
        value: limit + 1,
      });
      expect(recovered.raw).toEqual(saved.prior);
    }
  });
}
