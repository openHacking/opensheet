import { expect, type Page } from '@playwright/test';
import { filter, formula, lastRow } from './axis-visibility-crash-workload.js';
import { test } from './browser-crash-fixture.js';
import type { readCompactionStorage } from './compaction-storage.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const root = `/@fs${process.cwd()}`;
const core = `${root}/packages/core/src`;
const storageModule = `${root}/tests/e2e/compaction-storage.ts`;
const workload = `${root}/tests/e2e/axis-visibility-crash-workload.ts`;

async function openHarness(page: Page) {
  await page.route('**/axis-visibility-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Axis visibility recovery</title>',
    }),
  );
  await page.goto('/axis-visibility-crash.html');
}

function cellPages({ records }: Awaited<ReturnType<typeof readCompactionStorage>>) {
  return records.filter(([, bytes]) => bytes[0] === 1);
}

for (const phase of ['before-commit', 'head-committed', 'before-ack', 'after-ack'] as const) {
  test(`whole-axis visibility changes survive a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(90_000);
    const launchOptions = { timeout: 30_000 };
    const page = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
    await openHarness(page);
    const checkpoint = await page.evaluate(
      async ({ storageModule, workload, workerPath, phase }) => {
        const {
          seedAxisVisibility,
          changeAxisVisibility,
          readAxisVisibility,
        }: typeof import('./axis-visibility-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `axis-visibility-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const { book, seededStorage } = await seedAxisVisibility(database, worker);
        const prior = await readCompactionStorage(database, book.id);
        const initial = await readAxisVisibility(book);
        const revision = book.revision;
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await changeAxisVisibility(book);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const write = changeAxisVisibility(book).then(() => 'acknowledged');
          if ((await Promise.race([write, boundary])) !== phase)
            throw new Error('Axis visibility acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          revision,
          observed: book.revision,
          initial,
          seededStorage,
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
    const committed = phase !== 'before-commit';
    const result = await reopened.evaluate(
      async ({ core, storageModule, workload, database, id, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const {
          changeAxisVisibility,
          readAxisVisibility,
        }: typeof import('./axis-visibility-crash-workload.js') = await import(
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
          const initial = await readAxisVisibility(book);
          let priorBranch;
          if (!committed) {
            const redo = await book.redo();
            const sentinel = await book.getSheets()[1].range('B1').getValues();
            priorBranch = { redo, sentinel, undo: await book.undo() };
            await changeAxisVisibility(book);
          }
          const changed = await readAxisVisibility(book);
          const undo = await book.undo();
          const undone = await readAxisVisibility(book);
          const redo = await book.redo();
          return {
            raw,
            unopened,
            audit,
            bytes,
            initial,
            priorBranch,
            changed,
            undo,
            undone,
            redo,
            redone: await readAxisVisibility(book),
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

    const before = {
      rowHidden: [1, lastRow - 1],
      columnHidden: [1],
      rowHeight: 55,
      columnWidth: 144,
      filter,
      filteredRows: Array.from({ length: lastRow - 3 }, (_, index) => index + 2),
      values: [[['Amount'], [12], [1]], [[8]]],
      formula: [[formula]],
      total: [[20]],
    };
    const after = { ...before, rowHidden: [], columnHidden: [0, 1, 2] };
    expect(checkpoint.initial).toEqual(before);
    expect(result.initial).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: 1 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.raw.scratch).toEqual([]);
    expect(result.changed).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.extraRedo).toBe(false);

    const originalPages = cellPages(checkpoint.seededStorage);
    const previousPages = cellPages(checkpoint.prior);
    const previousKeys = new Set(checkpoint.prior.records.map(([key]) => key));
    const staged = result.unopened.records.filter(([key]) => !previousKeys.has(key));
    expect(staged).toHaveLength(2);
    expect(staged.every(([, bytes]) => bytes[0] !== 1)).toBe(true);
    expect(previousPages).toHaveLength(originalPages.length + 1);
    expect(cellPages(result.raw)).toEqual(committed ? originalPages : previousPages);
    if (committed) {
      expect(result.raw.head).toEqual(result.unopened.head);
      expect(result.unopened.head).not.toEqual(checkpoint.prior.head);
      if (phase === 'head-committed') expect(cellPages(result.unopened)).toEqual(previousPages);
      if (phase === 'after-ack') expect(result.raw).toEqual(checkpoint.acknowledged);
    } else {
      expect(result.unopened.head).toEqual(checkpoint.prior.head);
      expect(cellPages(result.unopened)).toEqual(previousPages);
      expect(result.raw).toEqual(checkpoint.prior);
      expect(result.priorBranch).toEqual({ redo: true, sentinel: [['previous redo']], undo: true });
    }
  });
}
