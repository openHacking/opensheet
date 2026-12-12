import { expect, type Page } from '@playwright/test';
import { BLOCK_ROWS } from '../../packages/core/src/block-layout.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const rows = 2 * BLOCK_ROWS + 1;
const area = `A1:A${rows}`;
const annotated = `A${BLOCK_ROWS + 1}`;
const note = 'Preserve this archived annotation';

async function openHarness(page: Page) {
  await page.route('**/selective-copy-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Copy recovery</title>',
    }),
  );
  await page.goto('/selective-copy-crash.html');
}

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`selective copy reads staged formula values and recovers after a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(90_000);
    const launchOptions = { timeout: 30_000 };
    const page = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
    await openHarness(page);

    const checkpoint = await page.evaluate(
      async ({ core, storageModule, workerPath, phase, rows, area, annotated, note }) => {
        const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `selective-copy-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Control', rows: 1, columns: 3 },
              { name: 'Source', rows, columns: 1 },
              { name: 'Archive', rows, columns: 1 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        await book.transaction({}, async (tx) => {
          const [control, source, archive] = tx.getSheets();
          await control.range('A1').setValues([[2]]);
          await control.range('B1').setFormulas([[`SUM(Archive!${area})`]]);
          await source
            .range(area)
            .setFormulas(Array.from({ length: rows }, (_, row) => [`Control!A1*${row + 1}`]));
          await archive
            .range(area)
            .setValues(Array.from({ length: rows }, (_, row) => [-(row + 1)]));
          await archive.range(`A${rows}`).setFormulas([['-1000']]);
          await archive.range(annotated).setStyle({ italic: true });
          await archive.range(annotated).setNote(note);
        });
        const [control, source] = book.getSheets();
        await control.range('C1').setValues([[99]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');

        // Warm the old values so the copy must evaluate against the staged dependency.
        const warmValues = await source.range(area).getValues();
        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        const copy = () =>
          book.transaction({}, async (tx) => {
            const [control, source, archive] = tx.getSheets();
            await control.range('A1').setValues([[5]]);
            await source.range(area).copyTo(archive.range(area), { mode: 'values' });
          });
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await copy();
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          if ((await Promise.race([copy().then(() => 'acknowledged'), boundary])) !== phase)
            throw new Error('The copy acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          prior,
          revision,
          warmValues,
          observed: book.revision,
          acknowledged,
        };
      },
      { core, storageModule, workerPath: headCrashWorker, phase, rows, area, annotated, note },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await openHarness(reopened);
    const committed = phase !== 'page-committed' && phase !== 'before-commit';
    const result = await reopened.evaluate(
      async ({ core, storageModule, database, id, area, annotated, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [control, source, archive] = book.getSheets();
          const read = async () => ({
            control: await control.range('A1:C1').getValues(),
            source: await source.range(area).getValues(),
            sourceFormulas: await source.range(area).getFormulas(),
            archive: await archive.range(area).getValues(),
            archiveFormulas: await archive.range(area).getFormulas(),
            note: await archive.range(annotated).getNotes(),
            style: book.getStyle(
              (await book.getCell(archive.id, archive.range(annotated).bounds.startRow, 0))
                ?.styleId,
            ),
          });
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const recovered = await read();
          let oldBranch;
          if (!committed) {
            const redo = await book.redo();
            const sentinel = await control.range('C1').getValues();
            oldBranch = { redo, sentinel, undo: await book.undo() };
            await book.transaction({}, async (tx) => {
              const [control, source, archive] = tx.getSheets();
              await control.range('A1').setValues([[5]]);
              await source.range(area).copyTo(archive.range(area), { mode: 'values' });
            });
          }
          const copied = await read();
          const undo = await book.undo();
          const undone = await read();
          const redo = await book.redo();
          const redone = await read();
          return {
            unopened,
            raw,
            bytes,
            audit,
            recovered,
            oldBranch,
            copied,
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
        database: checkpoint.database,
        id: checkpoint.id,
        area,
        annotated,
        committed,
      },
    );

    const series = (factor: number) =>
      Array.from({ length: rows }, (_, row) => [factor * (row + 1)]);
    const sum = (values: number[][]) => values.reduce((total, [value]) => total + value, 0);
    const oldArchive = series(-1);
    oldArchive[rows - 1] = [-1000];
    const before = {
      control: [[2, sum(oldArchive), null]],
      source: series(2),
      sourceFormulas: Array.from({ length: rows }, (_, row) => [`Control!A1*${row + 1}`]),
      archive: oldArchive,
      archiveFormulas: Array.from({ length: rows }, (_, row) => [
        row === rows - 1 ? '-1000' : null,
      ]),
      note: [[note]],
      style: { italic: true },
    };
    const newArchive = series(5);
    const after = {
      ...before,
      control: [[5, sum(newArchive), null]],
      source: newArchive,
      archive: newArchive,
      archiveFormulas: Array.from({ length: rows }, () => [null]),
    };
    expect(checkpoint.warmValues).toEqual(before.source);
    expect(result.recovered).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: 1 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.copied).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.extraRedo).toBe(false);

    const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
    const stagedPages = result.unopened.records.filter(
      ([key, bytes]) => !priorKeys.has(key) && bytes[0] === 1,
    );
    expect(stagedPages).toHaveLength(phase === 'page-committed' ? 2 : 4);
    if (committed) {
      expect(result.raw.head).toEqual(result.unopened.head);
      expect(result.raw.head).not.toEqual(checkpoint.prior.head);
      if (phase === 'head-committed') {
        const liveKeys = new Set(result.raw.records.map(([key]) => key));
        expect(result.unopened.records.some(([key]) => !liveKeys.has(key))).toBe(true);
      }
      if (phase === 'after-ack') expect(result.raw).toEqual(checkpoint.acknowledged);
    } else {
      expect(result.oldBranch).toEqual({ redo: true, sentinel: [[99]], undo: true });
      expect(result.unopened.head).toEqual(checkpoint.prior.head);
      expect(result.raw).toEqual(checkpoint.prior);
    }
  });
}
