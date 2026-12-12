import { expect, type Page } from '@playwright/test';
import { columnName } from '@opensheetjs/formula';
import { BLOCK_COLUMNS } from '../../packages/core/src/block-layout.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const root = `/@fs${process.cwd()}`;
const core = `${root}/packages/core/src`;
const storageModule = `${root}/tests/e2e/compaction-storage.ts`;
const copyModule = `${root}/packages/renderer/src/copy-clipboard.ts`;
const pasteModule = `${root}/packages/renderer/src/clipboard.ts`;

// The source's blank middle rows become one wholly skipped destination page.
const width = 2 * BLOCK_COLUMNS + 2;
const middleColumn = columnName(BLOCK_COLUMNS);
const lastColumn = columnName(width - 1);
const middleCell = `${middleColumn}2`;
const lastCell = `${lastColumn}2`;
const targetRange = `A1:${lastCell}`;
const existingMerge = `${middleColumn}1:${columnName(BLOCK_COLUMNS + 1)}1`;
const middleLink = { target: 'https://example.com/retained', tooltip: 'Keep this link' };
const sourceNote = 'Source note under merge';
const retainedNote = 'Target note on skipped page';

async function openHarness(page: Page) {
  // An empty document keeps the playground from opening a separate workbook.
  await page.route('**/sparse-paste-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Paste recovery</title>',
    }),
  );
  await page.goto('/sparse-paste-crash.html');
}

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`a sparse transposed paste recovers after a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(90_000);
    const launchOptions = { timeout: 30_000 };
    const page = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
    await openHarness(page);
    const checkpoint = await page.evaluate(
      async ({
        core,
        storageModule,
        copyModule,
        pasteModule,
        workerPath,
        phase,
        width,
        middleCell,
        lastCell,
        targetRange,
        existingMerge,
        middleLink,
        sourceNote,
        retainedNote,
      }) => {
        const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const { copyClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ copyModule
        );
        const { pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ pasteModule
        );
        const database = `sparse-paste-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Template', rows: width, columns: 2 },
              { name: 'Data', rows: 2, columns: width },
              { name: 'Summary', rows: 1, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [template, data, summary] = book.getSheets();
        await template.range('A1').setValues([[5]]);
        await template.range('A1').setStyle({ bold: true });
        await template.range('A2').setNote(sourceNote);
        await template.range('A1:A2').merge();
        await template.range('B1').setFormulas([['IF(TRUE,"",0)']]);
        await template.range(`A${width}`).setValues([[13]]);
        await template.range(`B${width}`).setFormulas([[`B${width - 1}+$A$1`]]);
        const clipboard = await copyClipboard(template.range(`A1:B${width}`));

        const target = data.range(targetRange);
        await target.setValues([
          Array.from({ length: width }, (_, column) => 20 + column),
          Array.from({ length: width }, (_, column) => 120 + column),
        ]);
        await data.range(existingMerge).merge({ discardCoveredValues: true });
        await data.range(middleCell).setFormulas([['A1+2']]);
        await data.range(middleCell).setStyle({ italic: true });
        await data.range(middleCell).setNote(retainedNote);
        await data.range(middleCell).setLink(middleLink);
        await summary.range('A1').setFormulas([[`SUM(Data!A1:${lastCell})`]]);
        await summary.range('B1').setValues([[99]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        const paste = () =>
          pasteClipboard(book, { sheetId: data.id, ...target.bounds }, clipboard, {
            skipBlanks: true,
            transpose: true,
          });

        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await paste();
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 1 });
          if ((await Promise.race([paste().then(() => 'acknowledged'), boundary])) !== phase)
            throw new Error('Paste acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          revision,
          prior,
          acknowledged,
          clipboard,
          observed: book.revision,
        };
      },
      {
        core,
        storageModule,
        copyModule,
        pasteModule,
        workerPath: headCrashWorker,
        phase,
        width,
        middleCell,
        lastCell,
        targetRange,
        existingMerge,
        middleLink,
        sourceNote,
        retainedNote,
      },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await openHarness(reopened);
    const committed = phase !== 'page-committed' && phase !== 'before-commit';
    const recovered = await reopened.evaluate(
      async ({
        core,
        storageModule,
        copyModule,
        pasteModule,
        database,
        id,
        width,
        middleColumnIndex,
        middleCell,
        lastCell,
        targetRange,
        clipboard,
        committed,
      }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const { copyClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ copyModule
        );
        const { pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ pasteModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [template, data, summary] = book.getSheets();
          const target = data.range(targetRange);
          const style = async (row: number, column: number) =>
            book.getStyle((await book.getCell(data.id, row, column))?.styleId);
          const read = async () => ({
            values: await target.getValues(),
            merges: [...book.sheetData(data.id).merges].sort(
              (a, b) => a.startColumn - b.startColumn,
            ),
            total: await summary.range('A1').getValues(),
            lastFormula: await data.range(lastCell).getFormulas(),
            retainedFormula: await data.range(middleCell).getFormulas(),
            retainedNote: await data.range(middleCell).getNotes(),
            retainedLink: await data.range(middleCell).getLinks(),
            coveredNote: await data.range('B1').getNotes(),
            anchorStyle: await style(0, 0),
            retainedStyle: await style(1, middleColumnIndex),
          });
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const initial = await read();
          let oldBranch;
          if (!committed) {
            const redo = await book.redo();
            const value = await summary.range('B1').getValues();
            oldBranch = { redo, value, undo: await book.undo() };
            await pasteClipboard(book, { sheetId: data.id, ...target.bounds }, clipboard, {
              skipBlanks: true,
              transpose: true,
            });
          }
          const pasted = await read();
          const undo = await book.undo();
          const undone = await read();
          const redo = await book.redo();
          const redone = await read();
          return {
            unopened,
            raw,
            bytes,
            audit,
            initial,
            oldBranch,
            pasted,
            undo,
            undone,
            redo,
            redone,
            extraRedo: await book.redo(),
            source: await copyClipboard(template.range(`A1:B${width}`)),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        copyModule,
        pasteModule,
        database: checkpoint.database,
        id: checkpoint.id,
        clipboard: checkpoint.clipboard,
        width,
        middleColumnIndex: BLOCK_COLUMNS,
        middleCell,
        lastCell,
        targetRange,
        committed,
      },
    );

    const priorValues: (string | number | null)[][] = [
      Array.from({ length: width }, (_, column) => 20 + column),
      Array.from({ length: width }, (_, column) => 120 + column),
    ];
    priorValues[0][BLOCK_COLUMNS + 1] = null;
    priorValues[1][BLOCK_COLUMNS] = 22;
    const pastedValues = priorValues.map((row) => [...row]);
    pastedValues[0][0] = 5;
    pastedValues[0][1] = null;
    pastedValues[1][0] = '';
    pastedValues[0][width - 1] = 13;
    pastedValues[1][width - 1] = 18;
    pastedValues[1][BLOCK_COLUMNS] = 7;
    const total = (values: (string | number | null)[][]) => [
      [
        values
          .flat()
          .reduce<number>((sum, value) => sum + (typeof value === 'number' ? value : 0), 0),
      ],
    ];
    const merge = {
      startRow: 0,
      endRow: 1,
      startColumn: BLOCK_COLUMNS,
      endColumn: BLOCK_COLUMNS + 2,
    };
    const before = {
      values: priorValues,
      merges: [merge],
      total: total(priorValues),
      lastFormula: [[null]],
      retainedFormula: [['A1+2']],
      retainedNote: [[retainedNote]],
      retainedLink: [[middleLink]],
      coveredNote: [[null]],
      anchorStyle: {},
      retainedStyle: { italic: true },
    };
    const after = {
      ...before,
      values: pastedValues,
      merges: [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 }, merge],
      total: total(pastedValues),
      lastFormula: [[`(${lastColumn}1+$A$1)`]],
      coveredNote: [[sourceNote]],
      anchorStyle: { bold: true },
    };
    expect(recovered.initial).toEqual(committed ? after : before);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.pasted).toEqual(after);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(before);
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(after);
    expect(recovered.extraRedo).toBe(false);
    expect(recovered.source).toEqual(checkpoint.clipboard);

    const oldKeys = new Set(checkpoint.prior.records.map(([key]) => key));
    const newPages = recovered.unopened.records.filter(
      ([key, bytes]) => !oldKeys.has(key) && bytes[0] === 1,
    );
    expect(newPages).toHaveLength(phase === 'page-committed' ? 1 : 2);
    if (!committed) {
      expect(recovered.unopened.head).toEqual(checkpoint.prior.head);
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.oldBranch).toEqual({ redo: true, value: [[99]], undo: true });
    } else {
      expect(recovered.raw.head).toEqual(recovered.unopened.head);
      expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
    }
    if (phase === 'head-committed') {
      const live = new Set(recovered.raw.records.map(([key]) => key));
      expect(recovered.unopened.records.some(([key]) => !live.has(key))).toBe(true);
    }
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
