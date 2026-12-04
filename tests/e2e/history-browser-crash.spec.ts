import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

function decodeHead(bytes: number[]) {
  const [, head] = JSON.parse(Buffer.from(bytes.slice(1)).toString('utf8'));
  return head as {
    revision: number;
    meta: string;
    directory: Record<string, string>;
    past: string[];
    future: string[];
  };
}

for (const direction of ['undo', 'redo'] as const) {
  for (const phase of ['before-commit', 'before-ack', 'after-ack', 'head-quota'] as const) {
    const title =
      phase === 'head-quota'
        ? `${direction} reclaims staged records on quota failure and retries in the same session`
        : `browser crash ${phase} of ${direction} restores the durable history branch`;
    test(title, async ({ crashableBrowser }) => {
      test.setTimeout(45_000);
      const page = (await crashableBrowser.launch()).pages()[0];
      await holdHeadPublication(page, core, 'history');
      await page.goto('/');
      const checkpoint = await page.evaluate(
        async ({ core, storageModule, workerPath, direction, phase }) => {
          const { BLOCK_ROWS, Workbook, createWorkbookFile }: typeof import('@opensheetjs/core') =
            await import(/* @vite-ignore */ `${core}/index.ts`);
          const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
            /* @vite-ignore */ storageModule
          );
          const database = 'history-browser-crash-' + crypto.randomUUID();
          const worker = new Worker(workerPath, { type: 'module' });
          const last = 2 * BLOCK_ROWS + 1;
          const file = createWorkbookFile({
            sheets: [
              { name: 'Data', rows: last, columns: 2 },
              { name: 'Totals', rows: 1, columns: 2 },
            ],
          });
          const book = await new Workbook(file, { database, workerFactory: () => worker }).ready();
          const [data, totals] = book.getSheets();
          const range = (column: string) => `${column}1:${column}${last}`;
          const matrix = (values: number[]) =>
            Array.from({ length: last }, (_, row) => [
              row % BLOCK_ROWS === 0 ? values[row / BLOCK_ROWS] : null,
            ]);
          await book.transaction({ label: 'Seed totals' }, async (tx) => {
            await tx
              .getSheetById(data.id)!
              .range(range('A'))
              .setValues(matrix([11, 22, 33]));
            await tx
              .getSheetById(data.id)!
              .range(`B${BLOCK_ROWS + 1}`)
              .setValues([[700]]);
            await tx
              .getSheetById(totals.id)!
              .range('A1')
              .setFormulas([[`SUM('Data'!${range('A')})`]]);
          });
          await book.transaction({ label: 'Insert column and update values' }, async (tx) => {
            const sheet = tx.getSheetById(data.id)!;
            await sheet.insertColumns(0);
            await sheet.range(range('B')).setValues(matrix([44, 55, 66]));
          });
          await totals.range('B1').setValues([[77]]);
          if (!(await book.undo())) throw new Error('Missing later redo entry');
          if (direction === 'redo' && !(await book.undo()))
            throw new Error('Missing structural edit');
          const revision = book.revision;
          const prior = await readCompactionStorage(database, book.id);
          let failure:
            | {
                code: string;
                revision: number;
                pending: number;
                bytes: number;
                storage: typeof prior;
              }
            | undefined;
          let acknowledged: typeof prior | undefined;
          if (phase === 'head-quota') {
            worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
            const code = await book[direction]().then(
              () => 'success',
              (error: { code: string }) => error.code,
            );
            failure = {
              code,
              revision: book.revision,
              pending: book.persistenceState.pending,
              bytes: (await book.storageStats()).bytes,
              storage: await readCompactionStorage(database, book.id),
            };
          }
          if (phase === 'after-ack' || phase === 'head-quota') {
            if (!(await book[direction]())) throw new Error('Missing history acknowledgement');
            acknowledged = await readCompactionStorage(database, book.id);
          } else {
            const boundary = new Promise<string>((resolve) => {
              worker.addEventListener('message', ({ data }) => {
                if (data.headCrashBoundary) resolve(data.headCrashBoundary);
              });
            });
            worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
            const early = book[direction]().then(() => 'acknowledged');
            if ((await Promise.race([early, boundary])) !== phase)
              throw new Error('History operation acknowledged before the crash boundary');
          }
          const observed = book.revision;
          if (phase === 'head-quota') await book.close();
          return {
            database,
            id: book.id,
            last,
            blockRows: BLOCK_ROWS,
            revision,
            prior,
            failure,
            acknowledged,
            observed,
          };
        },
        { core, storageModule, workerPath: headCrashWorker, direction, phase },
      );
      const acknowledged = phase === 'after-ack' || phase === 'head-quota';
      expect(checkpoint.observed).toBe(checkpoint.revision + Number(acknowledged));
      let reopened = page;
      if (phase === 'head-quota') {
        expect(checkpoint.failure).toMatchObject({
          code: 'QuotaExceededError',
          revision: checkpoint.revision,
          pending: 0,
        });
        expect(checkpoint.failure?.bytes).toBe(checkpoint.prior.charged);
        expect(checkpoint.failure?.storage).toEqual(checkpoint.prior);
      } else {
        await crashableBrowser.crash();
        reopened = (await crashableBrowser.launch()).pages()[0];
      }
      await reopened.goto('/');
      const { database, id, last } = checkpoint;
      const recovered = await reopened.evaluate(
        async ({ core, storageModule, database, id, last }) => {
          const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
            /* @vite-ignore */ `${core}/index.ts`
          );
          const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
            /* @vite-ignore */ storageModule
          );
          const beforeOpen = await readCompactionStorage(database, id);
          const book = await openWorkbook(id, { database });
          try {
            const snapshot = async () => {
              const [data, totals] = book.getSheets();
              const columnIds = [...book.sheetData(data.id).columnOrder];
              const cells = await data
                .range(`A1:${columnIds.length === 2 ? 'B' : 'C'}${last}`)
                .getValues();
              const values = await totals.range('A1:B1').getValues();
              return { columnIds, cells, values, formula: await totals.range('A1').getFormulas() };
            };
            const raw = await readCompactionStorage(database, id);
            const initial = await snapshot();
            const audit = await book.verifyHistory();
            const { bytes } = await book.storageStats();
            const readOnly = book.isReadOnly;
            const forward = [];
            while (book.canRedo && forward.length < 2) {
              if (!(await book.redo())) throw new Error('Lost redo entry');
              forward.push(await snapshot());
            }
            const redoExhausted = !(await book.redo());
            if (!(await book.undo())) throw new Error('Lost later edit');
            const afterFirstUndo = await snapshot();
            if (!(await book.undo())) throw new Error('Lost structural edit');
            const afterSecondUndo = await snapshot();
            return {
              beforeOpen,
              raw,
              initial,
              audit,
              bytes,
              readOnly,
              forward,
              redoExhausted,
              afterFirstUndo,
              afterSecondUndo,
            };
          } finally {
            await book.close();
          }
        },
        { core, storageModule, database, id, last },
      );

      const committed = phase !== 'before-commit';
      const edited = committed ? direction === 'redo' : direction === 'undo';
      const expected = (edited: boolean, later = false) => ({
        columnIds: edited ? [2, 0, 1] : [0, 1],
        cells: Array.from({ length: last }, (_, row) => {
          const page = row / checkpoint.blockRows;
          const value = (edited ? [44, 55, 66] : [11, 22, 33])[page] ?? null;
          const marker = page === 1 ? 700 : null;
          return edited ? [null, value, marker] : [value, marker];
        }),
        values: [[edited ? 165 : 66, later ? 77 : null]],
        formula: [[`SUM('Data'!${edited ? `B1:B${last}` : `A1:A${last}`})`]],
      });
      expect(recovered.initial).toEqual(expected(edited));
      const revision = checkpoint.revision + Number(committed);
      expect(recovered.audit).toMatchObject({
        revision,
        undoEntries: edited ? 2 : 1,
        redoEntries: edited ? 1 : 2,
      });
      expect(recovered.audit.pageChecks).toBeGreaterThanOrEqual(3);
      expect(recovered.readOnly).toBe(false);
      expect(recovered.forward).toEqual(
        edited ? [expected(true, true)] : [expected(true), expected(true, true)],
      );
      expect(recovered.redoExhausted).toBe(true);
      expect(recovered.afterFirstUndo).toEqual(expected(true));
      expect(recovered.afterSecondUndo).toEqual(expected(false));
      expect(recovered.raw.scratch).toEqual([]);
      expect(recovered.bytes).toBe(recovered.raw.charged);
      expect(recovered.raw.head).toEqual(recovered.beforeOpen.head);

      const prior = decodeHead(checkpoint.prior.head);
      const head = decodeHead(recovered.raw.head);
      const pageAndHistoryRecords = (raw: typeof recovered.raw) => {
        const directoryIds = new Set(Object.values(decodeHead(raw.head).directory));
        return raw.records.filter(([id]) => !directoryIds.has(id));
      };
      if (committed) {
        const from = direction === 'redo' ? 'future' : 'past';
        const to = direction === 'redo' ? 'past' : 'future';
        expect(head[from]).toEqual(prior[from].slice(0, -1));
        expect(head[to]).toEqual([...prior[to], prior[from].at(-1)]);
        expect(head.meta).not.toBe(prior.meta);
        expect(head.directory).not.toEqual(prior.directory);
        expect(pageAndHistoryRecords(recovered.raw)).toEqual(
          pageAndHistoryRecords(checkpoint.prior),
        );
      } else {
        expect(recovered.beforeOpen.records.length).toBeGreaterThan(
          checkpoint.prior.records.length,
        );
        expect(recovered.raw).toEqual(checkpoint.prior);
      }
      if (acknowledged) expect(recovered.raw).toEqual(checkpoint.acknowledged);
    });
  }
}
