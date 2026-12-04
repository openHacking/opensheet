import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const absent = { head: null, records: [], sizes: [], scratch: [], charged: 0 };

for (const phase of ['before-commit', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash ${phase} of workbook deletion isolates the other workbook`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'clear');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, phase, workerPath }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { Database }: typeof import('../../packages/core/src/storage.js') = await import(
          /* @vite-ignore */ `${core}/storage.ts`
        );
        const { readWorkbookStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = 'delete-browser-crash-' + crypto.randomUUID();
        const worker = new Worker(workerPath, { type: 'module' });
        const last = BLOCK_ROWS + 1;
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows: last, columns: 1 },
              { name: 'Totals', rows: 1, columns: 1 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const sibling = await createWorkbook(
          { sheets: [{ name: 'Retained', rows: 1, columns: 1 }] },
          { database },
        );
        const [data, totals] = book.getSheets();
        await book.transaction({}, async (scope) => {
          const first = scope.getSheetById(data.id)!;
          await first.range('A1').setValues([[7]]);
          await scope
            .getSheetById(totals.id)!
            .range('A1')
            .setFormulas([[`SUM(Data!A1:A${last})`]]);
        });
        await data.range(`A${last}`).setValues([[35]]);
        await data.range('A1').setValues([[19]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing seeded redo entry');
        await sibling
          .getSheets()[0]
          .range('A1')
          .setValues([[123]]);
        const db = await Database.open(database);
        try {
          await db.write('scratch', [
            [`${book.id}/deletion-crash-test`, new Uint8Array([1, 2, 3])],
            [`${sibling.id}/deletion-crash-test`, new Uint8Array([4, 5, 6])],
          ]);
        } finally {
          db.db.close();
        }
        const target = await readWorkbookStorage(database, book.id);
        const other = await readWorkbookStorage(database, sibling.id);
        let disposal = 0;
        book.onDispose(() => disposal++);
        let acknowledged;
        if (phase === 'after-ack') {
          await book.deleteStorage();
          acknowledged = await readWorkbookStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const early = book.deleteStorage().then(() => 'acknowledged');
          if ((await Promise.race([early, boundary])) !== phase)
            throw new Error('Deletion acknowledged before the designated crash boundary');
        }
        return {
          database,
          id: book.id,
          revision: book.revision,
          last,
          siblingId: sibling.id,
          target,
          other,
          disposal,
          acknowledged,
        };
      },
      { core, storageModule, phase, workerPath: headCrashWorker },
    );
    expect(checkpoint.target.records.length).toBeGreaterThan(2);
    expect(checkpoint.target.scratch).toHaveLength(1);
    expect(checkpoint.other.scratch).toHaveLength(1);
    expect(checkpoint.disposal).toBe(Number(phase === 'after-ack'));
    if (phase === 'after-ack') expect(checkpoint.acknowledged).toEqual(absent);
    await crashableBrowser.crash();
    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, siblingId, last, phase }) => {
        const { OpenSheetError, openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readWorkbookStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const raw = await readWorkbookStorage(database, id);
        let history, rejected;
        if (phase === 'before-commit') {
          const book = await openWorkbook(id, { database });
          try {
            const [data, totals] = book.getSheets();
            const values = async () => [
              (await data.range('A1').getValues())[0][0],
              (await data.range(`A${last}`).getValues())[0][0],
              (await totals.range('A1').getValues())[0][0],
            ];
            const writable = !book.isReadOnly;
            const audit = await book.verifyHistory();
            const afterOpen = await readWorkbookStorage(database, id);
            const bytes = (await book.storageStats()).bytes;
            const initial = await values();
            const undo = await book.undo();
            const undone = await values();
            const redo = await book.redo();
            const redone = await values();
            const branch = await book.redo();
            const replayed = await values();
            history = {
              writable,
              audit,
              afterOpen,
              bytes,
              initial,
              undo,
              undone,
              redo,
              redone,
              branch,
              replayed,
            };
            await book.deleteStorage();
          } finally {
            await book.close();
          }
        } else {
          let unexpected;
          try {
            unexpected = await openWorkbook(id, { database });
          } catch (error) {
            if (!(error instanceof OpenSheetError)) throw error;
            rejected = error.code;
          } finally {
            await unexpected?.close();
          }
        }
        const targetAfter = await readWorkbookStorage(database, id);
        const other = await readWorkbookStorage(database, siblingId);
        const sibling = await openWorkbook(siblingId, { database });
        try {
          const row = sibling.getSheets()[0].range('A1');
          const initial = await row.getValues();
          await row.setValues([[124]]);
          return {
            raw,
            history,
            rejected,
            targetAfter,
            other,
            sibling: { initial, value: await row.getValues(), readOnly: sibling.isReadOnly },
          };
        } finally {
          await sibling.close();
        }
      },
      {
        core,
        storageModule,
        database: checkpoint.database,
        id: checkpoint.id,
        siblingId: checkpoint.siblingId,
        last: checkpoint.last,
        phase,
      },
    );
    expect(recovered.other).toEqual(checkpoint.other);
    expect(recovered.sibling).toEqual({ initial: [[123]], value: [[124]], readOnly: false });
    expect(recovered.targetAfter).toEqual(absent);
    if (phase === 'before-commit') {
      expect(recovered.raw).toEqual(checkpoint.target);
      expect(recovered.history).toEqual({
        writable: true,
        audit: expect.objectContaining({
          revision: checkpoint.revision,
          undoEntries: 2,
          redoEntries: 1,
        }),
        afterOpen: { ...checkpoint.target, scratch: [] },
        bytes: checkpoint.target.charged,
        initial: [7, 35, 42],
        undo: true,
        undone: [7, null, 7],
        redo: true,
        redone: [7, 35, 42],
        branch: true,
        replayed: [19, 35, 54],
      });
    } else {
      expect(recovered.raw).toEqual(absent);
      expect(recovered.rejected).toBe('INVALID_ARGUMENT');
    }
  });
}
