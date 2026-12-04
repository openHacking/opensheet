import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

for (const phase of ['scratch-committed', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash at sort ${phase} recovers a complete revision`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, phase, workerPath }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = 'sort-browser-crash-' + crypto.randomUUID();
        const worker = new Worker(workerPath, { type: 'module' });
        const rows = 4 * BLOCK_ROWS + 13;
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows, columns: 3 },
              { name: 'Summary', rows: 1, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, summary] = book.getSheets();
        await book.transaction({ label: 'Seed sort fixture' }, async (scope) => {
          const sheet = scope.getSheetById(data.id)!;
          await sheet
            .range(`A1:B${rows}`)
            .setValues(
              Array.from({ length: rows }, (_, index) => [
                5 - Math.floor((index + 8) / BLOCK_ROWS),
                index,
              ]),
            );
          await sheet
            .range(`C1:C${rows}`)
            .setFormulas(
              Array.from({ length: rows }, (_, index) => [`((A${index + 1}*10)+${index})`]),
            );
          await sheet.range('A1').setStyle({ bold: true });
          await scope
            .getSheetById(summary.id)!
            .range('A1')
            .setFormulas([['Data!C1']]);
        });
        await summary.range('B1').setValues([[19]]);
        await summary.range('B1').setValues([[23]]);
        if (!(await book.undo())) throw new Error('Could not seed the sort redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        const range = `A1:C${rows}`;
        let acknowledged;
        if (phase === 'after-ack') {
          await data.sort(range, 0);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const early = data.sort(range, 0).then(() => 'acknowledged');
          if ((await Promise.race([early, boundary])) !== phase)
            throw new Error('Sort acknowledged before the designated crash boundary');
        }
        return {
          database,
          id: book.id,
          rows,
          blockRows: BLOCK_ROWS,
          revision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, phase, workerPath: headCrashWorker },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    if (phase === 'after-ack')
      expect(checkpoint.acknowledged?.scratch.map(([key]) => key)).toEqual([]);
    await crashableBrowser.crash();
    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, rows, committed }) => {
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
          const row = data.range(`A1:C${rows}`);
          const calculated = data.range(`C1:C${rows}`);
          const states = async () => {
            const boldRows = [];
            const values = await row.getValues();
            const inputs = await book.readCells(data.id, row.bounds, { fields: ['style'] });
            for (const cell of inputs.cells)
              if (cell.column === 0 && cell.style?.bold) boldRows.push(cell.row);
            return {
              values,
              formulas: await calculated.getFormulas(),
              summary: await summary.range('A1:B1').getValues(),
              boldRows,
            };
          };
          const raw = await readCompactionStorage(database, id);
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          const initial = await states();
          let recoveredBranch;
          if (!committed) {
            const redo = await book.redo();
            const marker = await summary.range('B1').getValues();
            const undo = await book.undo();
            recoveredBranch = { redo, marker, undo };
            await data.sort(row.address, 0);
          }
          const sorted = await states();
          const undo = await book.undo();
          const undone = await states();
          const redo = await book.redo();
          return {
            rawBeforeOpen,
            raw,
            audit,
            bytes,
            writable: !book.isReadOnly,
            initial,
            recoveredBranch,
            sorted,
            undo,
            undone,
            redo,
            redone: await states(),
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
        rows: checkpoint.rows,
        committed: phase === 'before-ack' || phase === 'after-ack',
      },
    );
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const rows = Array.from({ length: checkpoint.rows }, (_, index) => ({
      group: 5 - Math.floor((index + 8) / checkpoint.blockRows),
      index,
    }));
    const state = (order: typeof rows) => ({
      values: order.map(({ group, index }) => [group, index, group * 10 + index]),
      formulas: order.map(({ index }, row) => [`((A${row + 1}*10)+${index})`]),
      summary: [[order[0].group * 10 + order[0].index, 19]],
      boldRows: [order.findIndex(({ index }) => index === 0)],
    });
    const original = state(rows);
    const sorted = state([...rows].sort((a, b) => a.group - b.group || a.index - b.index));
    expect(recovered.writable).toBe(true);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: committed ? 3 : 2,
      redoEntries: committed ? 0 : 1,
    });
    expect(recovered.initial).toEqual(committed ? sorted : original);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.raw.scratch.map(([key]) => key)).toEqual([]);
    if (committed) {
      expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
      expect(recovered.rawBeforeOpen.head).toEqual(recovered.raw.head);
      expect(recovered.rawBeforeOpen.scratch.map(([key]) => key)).toEqual([]);
    } else {
      expect(recovered.rawBeforeOpen.head).toEqual(checkpoint.prior.head);
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.recoveredBranch).toEqual({ redo: true, marker: [[23]], undo: true });
    }
    if (phase === 'scratch-committed') {
      expect(recovered.rawBeforeOpen.scratch.length).toBeGreaterThan(0);
      expect(
        recovered.rawBeforeOpen.scratch.every(([key]) => key.startsWith(`${checkpoint.id}/sort/`)),
      ).toBe(true);
      expect(recovered.rawBeforeOpen.records).toEqual(checkpoint.prior.records);
    }
    if (phase === 'before-commit')
      expect(recovered.rawBeforeOpen.records.length).toBeGreaterThan(
        checkpoint.prior.records.length,
      );
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
    expect(recovered.sorted).toEqual(sorted);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(original);
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(sorted);
  });
}
