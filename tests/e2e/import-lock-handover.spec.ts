import type { Workbook } from '@opensheetjs/core';
import { expect, test, type Page } from '@playwright/test';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

declare global {
  interface Window {
    importHandoverBook: Workbook;
    importRecoveryKey?: string;
  }
}

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const recoveryWorker = '/import-handover-recovery.worker.js';

function state(page: Page) {
  return page.evaluate(async () => {
    const book = window.importHandoverBook;
    const [data, summary] = book.getSheets();
    return {
      revision: book.revision,
      readOnly: book.isReadOnly,
      sheets: book.getSheets().map(({ name }) => name),
      values: (
        await Promise.all(['A1', 'A65', 'A129'].map((address) => data.range(address).getValues()))
      ).flat(2),
      note: (await data.range('A129').getNotes())[0][0],
      total: summary ? (await summary.range('A1').getValues())[0][0] : null,
      undo: book.canUndo,
      redo: book.canRedo,
    };
  });
}

function stores(page: Page, { database, id }: { database: string; id: string }) {
  return page.evaluate(
    async ({ storageModule, database, id }) => {
      const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
        /* @vite-ignore */ storageModule
      );
      return readCompactionStorage(database, id);
    },
    { storageModule, database, id },
  );
}

async function follow(
  page: Page,
  { database, id }: { database: string; id: string },
  abortRecovery = false,
) {
  if (abortRecovery) {
    await page.route(`**${recoveryWorker}`, (route) =>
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
      postMessage({ importRecoveryKey: key });
    }, { once: true });
  }
  return request;
};
serveWorker(self);`,
      }),
    );
  }
  await page.goto('/');
  await page.evaluate(
    async ({ core, database, id, workerPath }) => {
      const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
        /* @vite-ignore */ `${core}/index.ts`
      );
      if (workerPath) {
        // Keep this reader on its original revision until it requests the lock.
        window.addEventListener('focus', (event) => event.stopImmediatePropagation(), true);
        document.addEventListener(
          'visibilitychange',
          (event) => event.stopImmediatePropagation(),
          true,
        );
        const worker = new Worker(workerPath, { type: 'module' });
        worker.addEventListener('message', ({ data }) => {
          if (data.importRecoveryKey) window.importRecoveryKey = data.importRecoveryKey;
        });
        window.importHandoverBook = await openWorkbook(id, {
          database,
          workerFactory: () => worker,
        });
      } else window.importHandoverBook = await openWorkbook(id, { database });
    },
    { core, database, id, workerPath: abortRecovery ? recoveryWorker : undefined },
  );
}

const formats = ['importJSON', 'importBinary'] as const;
const cases = [
  { phase: 'scratch-committed', abortRecovery: false },
  { phase: 'head-committed', abortRecovery: false },
  { phase: 'head-committed', abortRecovery: true },
] as const;
for (const format of formats) {
  for (const { phase, abortRecovery } of cases) {
    const recovery = abortRecovery ? ' with an aborted first takeover' : '';
    test(`readers hand off a ${format} writer closed at ${phase}${recovery}`, async ({
      page,
      context,
    }) => {
      test.setTimeout(60_000);
      await holdHeadPublication(page, core, format);
      await page.goto('/');
      const prior = await page.evaluate(
        async ({ core, workerPath }) => {
          const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
            /* @vite-ignore */ `${core}/index.ts`
          );
          const database = `import-lock-handover-${crypto.randomUUID()}`;
          const book = await createWorkbook(
            { sheets: [{ name: 'Original', rows: 129, columns: 2 }] },
            { database, workerFactory: () => new Worker(workerPath, { type: 'module' }) },
          );
          const [sheet] = book.getSheets();
          await sheet.range('A1').setValues([[23]]);
          await sheet.range('A129').setValues([[41]]);
          await sheet.range('A2').setValues([[99]]);
          if (!(await book.undo())) throw new Error('Missing original redo branch');
          window.importHandoverBook = book;
          return { database, id: book.id, revision: book.revision };
        },
        { core, workerPath: headCrashWorker },
      );
      const originalRaw = await stores(page, prior);
      const early = await context.newPage();
      await follow(early, prior, abortRecovery);
      const original = {
        revision: prior.revision,
        readOnly: true,
        sheets: ['Original'],
        values: [23, null, 41],
        note: null,
        total: null,
        undo: true,
        redo: true,
      };
      expect(await state(early)).toEqual(original);

      await page.evaluate(
        async ({ core, database, format, phase }) => {
          const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
            /* @vite-ignore */ `${core}/index.ts`
          );
          const book = window.importHandoverBook;
          const source = await createWorkbook(
            {
              sheets: [
                { name: 'Imported', rows: 129, columns: 2 },
                { name: 'Summary', rows: 1, columns: 1 },
              ],
            },
            { database },
          );
          try {
            const [data, summary] = source.getSheets();
            await data.range('A1').setValues([[7]]);
            await data.range('A65').setValues([[11]]);
            await data.range('A129').setValues([[13]]);
            await data.range('A129').setNote('Imported note');
            await summary.range('A1').setFormulas([['SUM(Imported!A1:A129)']]);
            const parts: BlobPart[] = [];
            const stream = format === 'importJSON' ? source.streamJSON() : source.streamBinary();
            for await (const chunk of stream) parts.push(chunk as BlobPart);
            const worker = (book as unknown as { worker: Worker }).worker;
            const boundary = new Promise<string>((resolve) => {
              worker.addEventListener('message', ({ data }) => {
                if (data.headCrashBoundary) resolve(data.headCrashBoundary);
              });
            });
            worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
            const imported = book[format](new Blob(parts)).then(() => 'acknowledged');
            if ((await Promise.race([imported, boundary])) !== phase)
              throw new Error('Import acknowledged before the selected boundary');
          } finally {
            await source.close();
          }
        },
        { core, database: prior.database, format, phase },
      );
      const pendingRaw = await stores(page, prior);
      const committed = phase === 'head-committed';
      const imported = {
        revision: prior.revision + 1,
        readOnly: true,
        sheets: ['Imported', 'Summary'],
        values: [7, 11, 13],
        note: 'Imported note',
        total: 31,
        undo: false,
        redo: false,
      };
      if (committed) {
        expect(pendingRaw.head).not.toEqual(originalRaw.head);
        const pendingKeys = new Set(pendingRaw.records.map(([key]) => key));
        expect(originalRaw.records.every(([key]) => pendingKeys.has(key))).toBe(true);
      } else {
        expect(pendingRaw.head).toEqual(originalRaw.head);
        expect(pendingRaw.scratch).toHaveLength(1);
      }
      expect(await state(early)).toEqual(original);
      const late = await context.newPage();
      await follow(late, prior);
      const expected = committed ? imported : original;
      expect(await state(late)).toEqual(expected);
      const acquire = (reader: Page) =>
        reader.evaluate(() => window.importHandoverBook.tryAcquireWriteLock());
      expect(await Promise.all([acquire(early), acquire(late)])).toEqual([false, false]);
      expect(await stores(late, prior)).toEqual(pendingRaw);

      await page.close({ runBeforeUnload: false });
      let attempts: boolean[];
      if (abortRecovery) {
        expect(await state(early)).toEqual(original);
        let fault: { error?: string; key?: string; revisions: number[] } | undefined;
        await expect
          .poll(async () => {
            fault = await early.evaluate(async () => {
              const book = window.importHandoverBook;
              const revisions: number[] = [];
              const off = book.onCommit(({ revision, source }) => {
                if (source === 'remote') revisions.push(revision);
              });
              try {
                const error = await book.tryAcquireWriteLock().then(
                  (writer) => (writer ? 'acquired' : 'unavailable'),
                  (failure: { code?: string }) => failure.code,
                );
                return { error, key: window.importRecoveryKey, revisions };
              } finally {
                off();
              }
            });
            return fault.error === 'unavailable';
          })
          .toBe(false);
        expect(fault?.error).toBe('ABORTED');
        expect(originalRaw.records.map(([key]) => key)).toContain(fault?.key);
        expect(fault?.revisions).toEqual([expected.revision]);
        expect(await stores(early, prior)).toEqual(pendingRaw);
        expect(await state(early)).toEqual(expected);
        await expect.poll(() => acquire(late)).toBe(true);
        attempts = [false, true];
      } else {
        attempts = [];
        await expect
          .poll(async () => {
            attempts = await Promise.all([acquire(early), acquire(late)]);
            return attempts.filter(Boolean).length;
          })
          .toBe(1);
      }
      const [winner, loser] = attempts[0] ? [early, late] : [late, early];
      expect(await state(winner)).toEqual({ ...expected, readOnly: false });
      const raw = await stores(winner, prior);
      const stats = await winner.evaluate(async () => ({
        bytes: (await window.importHandoverBook.storageStats()).bytes,
        audit: await window.importHandoverBook.verifyHistory(),
      }));
      expect(stats.bytes).toBe(raw.charged);
      expect(stats.audit).toMatchObject({
        revision: expected.revision,
        undoEntries: Number(!committed) * 2,
        redoEntries: Number(!committed),
      });
      expect(raw.scratch).toEqual([]);
      if (committed) {
        const originalKeys = new Set(originalRaw.records.map(([key]) => key));
        expect(raw.records.some(([key]) => originalKeys.has(key))).toBe(false);
      } else {
        expect(raw).toEqual(originalRaw);
        const replay = await winner.evaluate(async () => {
          const book = window.importHandoverBook;
          const redo = await book.redo();
          const marker = await book.getSheets()[0].range('A2').getValues();
          return { redo, marker, undo: await book.undo() };
        });
        expect(replay).toEqual({ redo: true, marker: [[99]], undo: true });
      }
      expect(
        await loser.evaluate(() =>
          window.importHandoverBook
            .getSheets()[0]
            .range('A1')
            .setValues([[-1]])
            .then(
              () => 'accepted',
              (error: { code?: string }) => error.code,
            ),
        ),
      ).toBe('READ_ONLY');
      await winner.evaluate(() =>
        window.importHandoverBook
          .getSheets()[0]
          .range('A1')
          .setValues([[100]]),
      );
      const latest = await state(winner);
      expect(latest.values).toEqual([100, ...expected.values.slice(1)]);
      expect(latest.total).toBe(committed ? 124 : null);
      await expect
        .poll(() => loser.evaluate(() => window.importHandoverBook.revision))
        .toBe(latest.revision);
      expect(await state(loser)).toEqual({ ...latest, readOnly: true });
      await winner.close();
      await expect.poll(() => acquire(loser)).toBe(true);
      expect(await state(loser)).toEqual(latest);
    });
  }
}
