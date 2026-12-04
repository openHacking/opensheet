import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

for (const phase of ['before-commit', 'before-ack', 'after-ack'] as const) {
  test(`column deletion survives a browser crash ${phase}`, async ({ crashableBrowser }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, workerPath, phase }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `column-delete-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const last = BLOCK_ROWS + 1;
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows: last, columns: 7 },
              { name: 'Summary', rows: 2, columns: 4 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, summary] = book.getSheets();
        await data.range('A1:E1').setValues([[1, 1, 3, 8, 5]]);
        await data.range(`A${last}:E${last}`).setValues([[2, 0, 9, 10, 6]]);
        await data.setFilter({
          mode: 'all',
          headerRows: 0,
          criteria: [
            { column: 1, operator: 'eq', value: 0 },
            { column: 3, operator: 'gt', value: 5 },
          ],
        });
        await data.range('F2:G2').merge();
        await summary
          .range('A1:D1')
          .setFormulas([
            ['Data!A1', 'Data!D1', `SUM(Data!C${last}:D${last})`, `SUM(Data!A${last}:D${last})`],
          ]);
        await summary.range('A2').setValues([[17]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await data.deleteColumns(0, 2);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const early = data.deleteColumns(0, 2).then(() => 'acknowledged');
          if ((await Promise.race([early, boundary])) !== phase)
            throw new Error('Column deletion acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          last,
          revision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, phase, workerPath: headCrashWorker },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const pageAfter = (await crashableBrowser.launch()).pages()[0];
    await pageAfter.goto('/');
    const committed = phase !== 'before-commit';
    const recovered = await pageAfter.evaluate(
      async ({ core, storageModule, database, id, last, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const rawBeforeOpen = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [data, summary] = book.getSheets();
          const state = async () => {
            const { columnOrder, nextColumnId, filter, merges } = book.sheetData(data.id);
            const column = columnOrder.length === 7 ? 'G' : 'E';
            return {
              columnOrder,
              nextColumnId,
              filter,
              merges,
              hidden: book.filteredRows(data.id),
              firstRow: await data.range(`A1:${column}1`).getValues(),
              lastRow: await data.range(`A${last}:${column}${last}`).getValues(),
              formulas: (await summary.range('A1:D1').getFormulas())[0],
              values: (await summary.range('A1:D1').getValues())[0],
            };
          };
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const initial = await state();
          let branch;
          if (!committed) {
            const redo = await book.redo();
            const value = await summary.range('A2').getValues();
            const undo = await book.undo();
            branch = { redo, value, undo };
            await data.deleteColumns(0, 2);
          }
          const deleted = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          return {
            rawBeforeOpen,
            raw,
            bytes,
            audit,
            initial,
            branch,
            deleted,
            undo,
            undone,
            redo,
            redone: await state(),
            extraRedo: await book.redo(),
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
        committed,
      },
    );
    const { last } = checkpoint;
    const hidden = Array.from({ length: last - 2 }, (_, row) => row + 1);
    const before = {
      columnOrder: [0, 1, 2, 3, 4, 5, 6],
      nextColumnId: 7,
      filter: {
        mode: 'all',
        headerRows: 0,
        criteria: [
          { column: 1, operator: 'eq', value: 0 },
          { column: 3, operator: 'gt', value: 5 },
        ],
      },
      merges: [{ startRow: 1, endRow: 2, startColumn: 5, endColumn: 7 }],
      hidden: [0, ...hidden],
      firstRow: [[1, 1, 3, 8, 5, null, null]],
      lastRow: [[2, 0, 9, 10, 6, null, null]],
      formulas: [
        'Data!A1',
        'Data!D1',
        `SUM(Data!C${last}:D${last})`,
        `SUM(Data!A${last}:D${last})`,
      ],
      values: [1, 8, 19, 21],
    };
    const after = {
      columnOrder: [2, 3, 4, 5, 6],
      nextColumnId: 7,
      filter: { mode: 'all', headerRows: 0, criteria: [{ column: 1, operator: 'gt', value: 5 }] },
      merges: [{ startRow: 1, endRow: 2, startColumn: 3, endColumn: 5 }],
      hidden,
      firstRow: [[3, 8, 5, null, null]],
      lastRow: [[9, 10, 6, null, null]],
      formulas: [
        expect.stringContaining('#REF!'),
        "'Data'!B1",
        `SUM('Data'!A${last}:B${last})`,
        `SUM('Data'!A${last}:B${last})`,
      ],
      values: [{ error: '#REF!' }, 8, 19, 19],
    };
    expect(recovered.initial).toEqual(committed ? after : before);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.deleted).toEqual(after);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(before);
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(after);
    expect(recovered.extraRedo).toBe(false);
    if (committed) {
      expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
      expect(recovered.raw).toEqual(recovered.rawBeforeOpen);
    } else {
      expect(recovered.rawBeforeOpen.head).toEqual(checkpoint.prior.head);
      const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
      expect(
        recovered.rawBeforeOpen.records.filter(([key]) => !priorKeys.has(key)).length,
      ).toBeGreaterThanOrEqual(3);
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.branch).toEqual({ redo: true, value: [[17]], undo: true });
    }
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
