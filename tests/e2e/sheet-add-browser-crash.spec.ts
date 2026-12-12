import { expect } from '@playwright/test';
import { BLOCK_ROWS } from '../../packages/core/src/storage.js';
import { createSheet } from '../../packages/core/src/model.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const middle = BLOCK_ROWS + 1;
const last = 2 * BLOCK_ROWS + 1;
const localFormula = `A1+A${middle}+A${last}`;
const summaryFormula = `Seeded!B${last}*2`;

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`a populated sheet and its dependent formula recover after a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const initial = createSheet('Seeded', last, 2);
    for (const [rowId, value] of [
      [0, 4],
      [BLOCK_ROWS, 7],
      [2 * BLOCK_ROWS, 10],
    ]) {
      initial.cells[`${rowId}:0`] = { rowId, columnId: 0, input: { type: 'number', value } };
    }
    initial.cells[`${last - 1}:1`] = {
      rowId: last - 1,
      columnId: 1,
      input: { type: 'formula', expression: localFormula },
    };

    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, storageModule, initial, phase, workerPath, summaryFormula }) => {
        const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `sheet-add-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          { sheets: [{ name: 'Summary', rows: 1, columns: 2 }] },
          { database, workerFactory: () => worker },
        );
        const [summary] = book.getSheets();
        await summary.range('A1').setValues([[9]]);
        await summary.range('B1').setValues([[99]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');

        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        const add = () =>
          book.transaction({}, async (tx) => {
            await tx.execute({ type: 'core.sheet.add', payload: { sheet: initial } });
            await tx
              .getSheetById(summary.id)!
              .range('A1')
              .setFormulas([[summaryFormula]]);
          });
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await add();
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          if ((await Promise.race([add().then(() => 'acknowledged'), boundary])) !== phase)
            throw new Error('The sheet transaction acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          summaryId: summary.id,
          prior,
          revision,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, initial, phase, workerPath: headCrashWorker, summaryFormula },
    );
    expect(saved.observed).toBe(saved.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase !== 'page-committed' && phase !== 'before-commit';
    const result = await reopened.evaluate(
      async ({ core, storageModule, database, id, initial, last, committed, summaryFormula }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [summary] = book.getSheets();
          const read = async () => {
            const seeded = book.getSheetById(initial.id);
            return {
              sheets: book.getSheets().map(({ id, name }) => ({ id, name })),
              summaryValues: await summary.range('A1:B1').getValues(),
              summaryFormulas: await summary.range('A1:B1').getFormulas(),
              seededValues: seeded ? await seeded.range(`A1:B${last}`).getValues() : null,
              seededFormula: seeded ? await seeded.range(`B${last}`).getFormulas() : null,
            };
          };
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const recovered = await read();

          let oldBranch;
          if (!committed) {
            const redo = await book.redo();
            const value = await summary.range('B1').getValues();
            oldBranch = { redo, value, undo: await book.undo() };
            await book.transaction({}, async (tx) => {
              await tx.execute({ type: 'core.sheet.add', payload: { sheet: initial } });
              await tx
                .getSheetById(summary.id)!
                .range('A1')
                .setFormulas([[summaryFormula]]);
            });
          }
          const added = await read();
          const undo = await book.undo();
          const undone = await read();
          const redo = await book.redo();
          const redone = await read();
          return {
            staged,
            raw,
            bytes,
            audit,
            recovered,
            oldBranch,
            added,
            undo,
            undone,
            redo,
            redone,
            extraRedo: await book.redo(),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        database: saved.database,
        id: saved.id,
        initial,
        last,
        committed,
        summaryFormula,
      },
    );

    const before = {
      sheets: [{ id: saved.summaryId, name: 'Summary' }],
      summaryValues: [[9, null]],
      summaryFormulas: [[null, null]],
      seededValues: null,
      seededFormula: null,
    };
    const after = {
      sheets: [...before.sheets, { id: initial.id, name: initial.name }],
      summaryValues: [[42, null]],
      summaryFormulas: [[summaryFormula, null]],
      seededValues: Array.from({ length: last }, (_, row) => [
        row === 0 ? 4 : row === middle - 1 ? 7 : row === last - 1 ? 10 : null,
        row === last - 1 ? 21 : null,
      ]),
      seededFormula: [[localFormula]],
    };

    expect(result.recovered).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      undoEntries: 1 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.added).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.extraRedo).toBe(false);

    const priorKeys = new Set(saved.prior.records.map(([key]) => key));
    const stagedPages = result.staged.records.filter(
      ([key, bytes]) => !priorKeys.has(key) && bytes[0] === 1,
    );
    if (committed) {
      expect(result.raw.head).toEqual(result.staged.head);
      expect(result.raw.head).not.toEqual(saved.prior.head);
      expect(stagedPages).toHaveLength(4);
      if (phase === 'head-committed') {
        const liveKeys = new Set(result.raw.records.map(([key]) => key));
        expect(result.staged.records.some(([key]) => !liveKeys.has(key))).toBe(true);
      }
      if (phase === 'after-ack') expect(result.raw).toEqual(saved.acknowledged);
    } else {
      expect(result.oldBranch).toEqual({ redo: true, value: [[99]], undo: true });
      expect(result.staged.head).toEqual(saved.prior.head);
      expect(stagedPages).toHaveLength(phase === 'page-committed' ? 2 : 4);
      expect(result.raw).toEqual(saved.prior);
    }
  });
}
