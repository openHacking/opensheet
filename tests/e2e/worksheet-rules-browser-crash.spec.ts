import { expect, type Page } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import type { readCompactionStorage } from './compaction-storage.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';
import {
  lastRow,
  originalFormat,
  originalValidation,
  totalFormula,
  updatedFormat,
  updatedValidation,
} from './worksheet-rules-crash-workload.js';

const root = `/@fs${process.cwd()}`;
const core = `${root}/packages/core/src`;
const storageModule = `${root}/tests/e2e/compaction-storage.ts`;
const workload = `${root}/tests/e2e/worksheet-rules-crash-workload.ts`;

async function openHarness(page: Page) {
  await page.route('**/worksheet-rules-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Worksheet rules recovery</title>',
    }),
  );
  await page.goto('/worksheet-rules-crash.html');
}

const blankRows = Array.from({ length: lastRow - 2 }, () => [null]);
const before = {
  values: [[10], ...blankRows, [20]],
  validation: [originalValidation],
  formats: [originalFormat],
  styles: [{ italic: true, color: '#aa0000' }, {}],
  total: [[30, null]],
  formula: [[totalFormula]],
};
const after = {
  ...before,
  values: [[30], ...blankRows, [40]],
  validation: [updatedValidation],
  formats: [updatedFormat],
  styles: [
    { italic: true, color: '#007700', bold: true },
    { color: '#007700', bold: true },
  ],
  total: [[70, null]],
};

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`data and worksheet rules recover together after a browser crash ${phase}`, async ({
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
          seedWorksheetRules,
          updateWorksheetRules,
          readWorksheetRules,
        }: typeof import('./worksheet-rules-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `worksheet-rules-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await seedWorksheetRules(database, worker);
        const initial = await readWorksheetRules(book);
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: Awaited<ReturnType<typeof readCompactionStorage>> | undefined;
        if (phase === 'after-ack') {
          await updateWorksheetRules(book);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 1 });
          const update = updateWorksheetRules(book).then(() => 'acknowledged');
          if ((await Promise.race([update, boundary])) !== phase)
            throw new Error('Worksheet rule update acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          observed: book.revision,
          revision,
          initial,
          prior,
          acknowledged,
        };
      },
      { storageModule, workload, workerPath: headCrashWorker, phase },
    );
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
          lastCell,
          updateWorksheetRules,
          readWorksheetRules,
        }: typeof import('./worksheet-rules-crash-workload.js') = await import(
          /* @vite-ignore */ workload
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [data, summary] = book.getSheets();
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const recovered = await readWorksheetRules(book);
          let previousBranch;
          if (!committed) {
            const redo = await book.redo();
            const sentinel = await summary.range('B1').getValues();
            previousBranch = { redo, sentinel, undo: await book.undo() };
            await updateWorksheetRules(book);
          }
          const updated = await readWorksheetRules(book);
          const undo = await book.undo();
          const undone = await readWorksheetRules(book);
          const redo = await book.redo();
          const redone = await readWorksheetRules(book);
          const extraRedo = await book.redo();

          const revision = book.revision;
          const rejected = await data
            .range(lastCell)
            .setValues([[15]])
            .then(
              () => 'accepted',
              (error: { code: string }) => error.code,
            );
          const rejectedRevision = book.revision;
          const afterRejection = await readWorksheetRules(book);
          if (!(await book.undo())) throw new Error('Missing previous rules');
          await data.range(lastCell).setValues([[15]]);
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
            extraRedo,
            rejected,
            revision,
            rejectedRevision,
            afterRejection,
            acceptedUnderPreviousRules: await data.range(lastCell).getValues(),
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
    expect(result.rejected).toBe('VALIDATION_REJECTED');
    expect(result.rejectedRevision).toBe(result.revision);
    expect(result.afterRejection).toEqual(after);
    expect(result.acceptedUnderPreviousRules).toEqual([[15]]);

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
