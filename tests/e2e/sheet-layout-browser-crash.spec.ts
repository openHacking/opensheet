import { expect, type Page } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';
import { initialLayout, reportLayout, totalFormula } from './sheet-layout-crash-workload.js';

const root = `/@fs${process.cwd()}`;
const core = `${root}/packages/core/src`;
const storageModule = `${root}/tests/e2e/compaction-storage.ts`;
const workload = `${root}/tests/e2e/sheet-layout-crash-workload.ts`;

async function openHarness(page: Page) {
  await page.route('**/sheet-layout-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Sheet layout recovery</title>',
    }),
  );
  await page.goto('/sheet-layout-crash.html');
}

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`worksheet layout and report data recover together after a browser crash ${phase}`, async ({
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
          seedSheetLayout,
          publishReport,
          readSheetLayout,
        }: typeof import('./sheet-layout-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `sheet-layout-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await seedSheetLayout(database, worker);
        const ids = book.getSheets().map((sheet) => sheet.id);
        const initial = await readSheetLayout(book);
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await publishReport(book);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 1 });
          const update = publishReport(book).then(() => 'acknowledged');
          if ((await Promise.race([update, boundary])) !== phase)
            throw new Error('Report publication acknowledged before the crash boundary');
        }
        return {
          database,
          ids,
          id: book.id,
          initial,
          observed: book.revision,
          revision,
          prior,
          acknowledged,
        };
      },
      { storageModule, workload, workerPath: headCrashWorker, phase },
    );
    const [dataId, reportId, archiveId] = checkpoint.ids;
    const archive = { id: archiveId, name: 'Archive', visibility: 'veryHidden' };
    const before = {
      tabs: [
        { id: dataId, name: 'Data', visibility: 'visible' },
        { id: reportId, name: 'Report', visibility: 'hidden' },
        archive,
      ],
      data: [[[5]], [[7]]],
      report: [
        ['Total', null],
        [12, null],
      ],
      formula: [[totalFormula]],
      printSettings: initialLayout,
      archive: [[99]],
    };
    const after = {
      ...before,
      tabs: [
        { id: reportId, name: 'Report', visibility: 'visible' },
        { id: dataId, name: 'Data', visibility: 'hidden' },
        archive,
      ],
      data: [[[20]], [[30]]],
      report: [
        ['Total', null],
        [50, null],
      ],
      printSettings: reportLayout,
    };
    expect(checkpoint.initial).toEqual(before);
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
          publishReport,
          readSheetLayout,
        }: typeof import('./sheet-layout-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const recovered = await readSheetLayout(book);
          let previousBranch;
          if (!committed) {
            const redo = await book.redo();
            const sentinel = await book.getSheetByName('Report')!.range('B2').getValues();
            previousBranch = { redo, sentinel, undo: await book.undo() };
            await publishReport(book);
          }
          const updated = await readSheetLayout(book);
          const undo = await book.undo();
          const undone = await readSheetLayout(book);
          const redo = await book.redo();
          const redone = await readSheetLayout(book);
          return {
            raw,
            unopened,
            bytes,
            audit,
            recovered,
            previousBranch,
            updated,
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
        workload,
        database: checkpoint.database,
        id: checkpoint.id,
        committed,
      },
    );

    expect(result.recovered).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: 1 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.updated).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.extraRedo).toBe(false);

    const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
    const stagedPages = result.unopened.records.filter(
      ([key, bytes]) => !priorKeys.has(key) && bytes[0] === 1,
    );
    expect(stagedPages).toHaveLength(phase === 'page-committed' ? 1 : 2);
    if (committed) {
      expect(result.raw.head).toEqual(result.unopened.head);
      expect(result.raw.head).not.toEqual(checkpoint.prior.head);
      const liveKeys = new Set(result.raw.records.map(([key]) => key));
      expect(stagedPages.every(([key]) => liveKeys.has(key))).toBe(true);
      if (phase === 'head-committed') {
        expect(result.unopened.records.some(([key]) => !liveKeys.has(key))).toBe(true);
      }
      if (phase === 'after-ack') expect(result.raw).toEqual(checkpoint.acknowledged);
    } else {
      expect(result.unopened.head).toEqual(checkpoint.prior.head);
      expect(result.raw).toEqual(checkpoint.prior);
      expect(result.previousBranch).toEqual({
        redo: true,
        sentinel: [['previous redo']],
        undo: true,
      });
    }
  });
}
