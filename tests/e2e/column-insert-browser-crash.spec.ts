import { expect, type Page } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { BLOCK_ROWS } from '../../packages/core/src/block-layout.js';
import { test } from './browser-crash-fixture.js';
import {
  columnCount,
  firstReference,
  insertAt,
  lastReference,
  note,
} from './column-insert-crash-workload.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const root = `/@fs${process.cwd()}`;
const core = `${root}/packages/core/src`;
const storageModule = `${root}/tests/e2e/compaction-storage.ts`;
const workload = `${root}/tests/e2e/column-insert-crash-workload.ts`;
const last = BLOCK_ROWS + 1;

async function openHarness(page: Page) {
  await page.route('**/column-insert-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Column insertion recovery</title>',
    }),
  );
  await page.goto('/column-insert-crash.html');
}

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`inserting and filling columns survives a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(90_000);
    const launchOptions = { timeout: 30_000 };
    const page = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
    await openHarness(page);

    const checkpoint = await page.evaluate(
      async ({ storageModule, workerPath, workload, phase }) => {
        const {
          seedColumnInsertion,
          insertAndFillColumns,
          readColumnInsertion,
        }: typeof import('./column-insert-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `column-insert-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await seedColumnInsertion(database, worker);
        const initial = await readColumnInsertion(book);
        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await insertAndFillColumns(book);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          const write = insertAndFillColumns(book).then(() => 'acknowledged');
          if ((await Promise.race([write, boundary])) !== phase)
            throw new Error('Column insertion acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          sheetId: book.getSheets()[0].id,
          revision,
          observed: book.revision,
          initial,
          prior,
          acknowledged,
        };
      },
      { storageModule, workload, workerPath: headCrashWorker, phase },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await openHarness(reopened);
    const committed = phase !== 'page-committed' && phase !== 'before-commit';
    const result = await reopened.evaluate(
      async ({ core, storageModule, workload, database, id, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const {
          insertAndFillColumns,
          readColumnInsertion,
        }: typeof import('./column-insert-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const raw = await readCompactionStorage(database, id);
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          const initial = await readColumnInsertion(book);
          let priorBranch;
          if (!committed) {
            const redo = await book.redo();
            const sentinel = await book.getSheets()[1].range('B2').getValues();
            priorBranch = { redo, sentinel, undo: await book.undo() };
            await insertAndFillColumns(book);
          }
          const inserted = await readColumnInsertion(book);
          const undo = await book.undo();
          const undone = await readColumnInsertion(book);
          const redo = await book.redo();
          return {
            unopened,
            raw,
            audit,
            bytes,
            initial,
            priorBranch,
            inserted,
            undo,
            undone,
            redo,
            redone: await readColumnInsertion(book),
            extraRedo: await book.redo(),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        workload,
        database: checkpoint.database,
        id: checkpoint.id,
        committed,
      },
    );

    const namedRange = (endColumn: number) => ({
      id: 'tracked',
      name: 'Tracked',
      scopeSheetId: null,
      target: {
        sheetId: checkpoint.sheetId,
        range: { startRow: 0, endRow: 1, startColumn: 30, endColumn },
      },
    });
    const filter = (column: number) => ({
      mode: 'all',
      headerRows: 0,
      criteria: [{ column, operator: 'gt', value: 5 }],
    });
    const before = {
      columnOrder: Array.from({ length: columnCount }, (_, index) => index),
      nextColumnId: columnCount,
      columns: { 31: { size: 144 }, 32: { hidden: true } },
      merges: [{ startRow: 1, endRow: 2, startColumn: 31, endColumn: 33 }],
      filter: filter(32),
      hidden: Array.from({ length: last - 1 }, (_, index) => index + 1),
      names: [namedRange(33)],
      first: [10, 20, 30, 40, 60],
      last: [1, 2, 3, 4, 6],
      note: [[note]],
      localFormula: [['SUM($AE1:AG$1)']],
      localTail: [[`SUM($AE${last}:AG$${last})`]],
      summary: [60, 60],
      summaryFormulas: [firstReference, 'SUM(Tracked)'],
      summaryTail: [[3]],
      summaryTailFormula: [[lastReference]],
    };
    const after = {
      ...before,
      columnOrder: [
        ...before.columnOrder.slice(0, insertAt),
        columnCount,
        columnCount + 1,
        ...before.columnOrder.slice(insertAt),
      ],
      nextColumnId: columnCount + 2,
      merges: [{ startRow: 1, endRow: 2, startColumn: 33, endColumn: 35 }],
      filter: filter(34),
      names: [namedRange(35)],
      first: [10, 7, 11, 20, 30, 40, 78],
      last: [1, 13, 17, 2, 3, 4, 36],
      localFormula: [['SUM($AE1:AI$1)']],
      localTail: [[`SUM($AE${last}:AI$${last})`]],
      summary: [78, 78],
      summaryFormulas: ["SUM('Data'!$AE1:AI$1)", 'SUM(Tracked)'],
      summaryTailFormula: [[`'Data'!$AI$${last}`]],
    };
    expect(checkpoint.initial).toEqual(before);
    expect(result.initial).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: 1 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.inserted).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.extraRedo).toBe(false);

    const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
    const stagedPages = result.unopened.records.filter(
      ([key, bytes]) => !priorKeys.has(key) && bytes[0] === 1,
    );
    if (phase === 'page-committed') expect(stagedPages).toHaveLength(2);
    else {
      expect(stagedPages).toHaveLength(4);
      const insertedCells = stagedPages
        .flatMap(([, bytes]) => [...decodeBlock(Uint8Array.from(bytes.slice(1))).records()])
        .filter(({ columnId }) => columnId === columnCount || columnId === columnCount + 1)
        .sort((a, b) => a.rowId - b.rowId || a.columnId - b.columnId)
        .map(({ rowId, columnId, input }) => [rowId, columnId, input]);
      expect(insertedCells).toEqual([
        [0, columnCount, { type: 'number', value: 7 }],
        [0, columnCount + 1, { type: 'number', value: 11 }],
        [last - 1, columnCount, { type: 'number', value: 13 }],
        [last - 1, columnCount + 1, { type: 'number', value: 17 }],
      ]);
    }
    if (committed) {
      expect(result.raw.head).toEqual(result.unopened.head);
      expect(result.raw.head).not.toEqual(checkpoint.prior.head);
      const live = new Set(result.raw.records.map(([key]) => key));
      expect(stagedPages.every(([key]) => live.has(key))).toBe(true);
      if (phase === 'head-committed') {
        expect(result.unopened.records.some(([key]) => !live.has(key))).toBe(true);
      }
      if (phase === 'after-ack') expect(result.raw).toEqual(checkpoint.acknowledged);
    } else {
      expect(result.unopened.head).toEqual(checkpoint.prior.head);
      expect(result.raw).toEqual(checkpoint.prior);
      expect(result.priorBranch).toEqual({ redo: true, sentinel: [[91]], undo: true });
    }
  });
}
