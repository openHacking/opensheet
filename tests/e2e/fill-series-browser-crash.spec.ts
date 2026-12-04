import { expect, type Page } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';
import { workbookTool } from './workbook-tools.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const startDate = '2024-01-31';
const epoch = Date.UTC(1904, 0, 1);
const startSerial = (Date.parse(startDate) - epoch) / 86_400_000;

function readStorage(page: Page, { database, id }: { database: string; id: string }) {
  return page.evaluate(
    async ({ storageModule, database, id }) => {
      const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
        /* @vite-ignore */ storageModule
      );
      return readCompactionStorage(database, id);
    },
    { storageModule, database, id },
  );
}

for (const phase of ['page-committed', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash ${phase} of a monthly fill recovers dates and styles together`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, workerPath, phase }) => {
        const { BLOCK_ROWS, Workbook, createWorkbookFile }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${core}/index.ts`);
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const rows = BLOCK_ROWS * 2 + 1;
        const database = 'fill-series-crash-' + crypto.randomUUID();
        const worker = new Worker(workerPath, { type: 'module' });
        const file = createWorkbookFile({
          sheets: [
            { name: 'Dates', rows, columns: 3 },
            { name: 'Summary', rows: 1, columns: 2 },
          ],
        });
        file.dateSystem = '1904';
        const book = await new Workbook(file, { database, workerFactory: () => worker }).ready();
        const [dates, summary] = book.getSheets();
        const target = dates.range(`A1:B${rows}`);
        await target.setValues(Array.from({ length: rows }, (_, row) => [row + 1, 10]));
        await dates.range('B2').setStyle({ bold: true, numberFormat: '0.00' });
        await dates.range('B2').setNote('Keep this note');
        await dates.range(`C${rows}`).setValues([['outside selection']]);
        await summary.range('A1').setFormulas([[`SUM(Dates!A1:B${rows})`]]);
        await summary.range('B1').setValues([['redo branch']]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const prior = await readCompactionStorage(database, book.id);
        await window.opensheet.attachWorkbook(book);
        window.opensheet.selection.set({ sheetId: dates.id, ...target.bounds });
        if (phase !== 'after-ack') {
          worker.addEventListener('message', ({ data }) => {
            if (data.headCrashBoundary) document.body.dataset.headBoundary = data.headCrashBoundary;
          });
          // After writing each value page, the style command starts writing replacement pages.
          worker.postMessage({
            headCrashPhase: phase,
            workbookId: book.id,
            recordLimit: Math.ceil(rows / BLOCK_ROWS) + 1,
          });
        }
        return { database, id: book.id, rows, revision: book.revision, prior };
      },
      { core, storageModule, workerPath: headCrashWorker, phase },
    );
    await workbookTool(page, 'fill-series');
    await expect(page.getByLabel('Series type')).toBeEnabled();
    await page.getByLabel('Series type').selectOption('month');
    await page.getByLabel('Start date').fill(startDate);
    await page.getByRole('button', { name: 'Fill series', exact: true }).click();
    let acknowledged: typeof checkpoint.prior | undefined;
    if (phase === 'after-ack') {
      await expect(page.getByRole('dialog')).not.toBeVisible();
      acknowledged = await readStorage(page, checkpoint);
    } else {
      await expect(page.locator('body')).toHaveAttribute('data-head-boundary', phase);
      await expect(page.getByRole('dialog')).toBeVisible();
    }
    if (phase === 'page-committed') {
      const staged = await readStorage(page, checkpoint);
      expect(staged.head).toEqual(checkpoint.prior.head);
      const priorRecords = new Map(checkpoint.prior.records);
      const newPages = staged.records
        .filter(([key]) => !priorRecords.has(key))
        .map(([, bytes]) => {
          expect(bytes[0]).toBe(1);
          return decodeBlock(Uint8Array.from(bytes.slice(1)));
        });
      expect(newPages.map((block) => block.row).sort()).toEqual([0, 0, 1, 2]);
      expect(newPages.filter((block) => block.cell(0)?.styleId).map((block) => block.row)).toEqual([
        0,
      ]);
      expect(
        newPages.filter((block) => block.row === 0).map((block) => block.cell(0)?.input),
      ).toEqual([
        { type: 'number', value: startSerial },
        { type: 'number', value: startSerial },
      ]);
      expect(staged.scratch).toEqual([]);
    }
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(
      checkpoint.revision + Number(phase === 'after-ack'),
    );
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const { database, id, rows } = checkpoint;
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, rows, committed, startSerial }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const book = await openWorkbook(id, { database });
        try {
          const [dates, summary] = book.getSheets();
          const address = `A1:B${rows}`;
          const target = dates.range(address);
          const read = async () => ({
            values: await target.getValues(),
            display: await target.getDisplayValues(),
            total: (await summary.range('A1').getValues())[0][0],
            branch: (await summary.range('B1').getValues())[0][0],
            style: book.getStyle((await book.getCell(dates.id, 1, 1))?.styleId),
            note: (await dates.range('B2').getNotes())[0][0],
            neighbor: (await dates.range(`C${rows}`).getValues())[0][0],
          });
          const initial = await read();
          const audit = await book.verifyHistory();
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const undo = await book.undo();
          const undone = await read();
          const redo = await book.redo();
          const redone = await read();
          const replay = await book.redo();
          const branch = (await summary.range('B1').getValues())[0][0];
          if (!committed) {
            await book.transaction({ label: 'fill date series' }, async (tx) => {
              const range = tx.getSheetById(dates.id)!.range(address);
              await range.fillSeries({ start: startSerial, step: 1, calendar: 'month' });
              await range.setStyle({ numberFormat: 'yyyy-mm-dd' });
            });
          }
          return {
            initial,
            audit,
            raw,
            bytes,
            undo,
            undone,
            redo,
            redone,
            replay,
            branch,
            final: await read(),
          };
        } finally {
          await book.close();
        }
      },
      { core, storageModule, database, id, rows, committed, startSerial },
    );
    const dates = Array.from({ length: rows }, (_, row) => {
      const day = Math.min(31, new Date(Date.UTC(2024, row + 1, 0)).getUTCDate());
      return Date.UTC(2024, row, day);
    });
    const serials = dates.map((date) => (date - epoch) / 86_400_000);
    const original = {
      values: Array.from({ length: rows }, (_, row) => [row + 1, 10]),
      display: Array.from({ length: rows }, (_, row) => [
        String(row + 1),
        row === 1 ? '10.00' : '10',
      ]),
      total: (rows * (rows + 1)) / 2 + 10 * rows,
      branch: null,
      style: { bold: true, numberFormat: '0.00' },
      note: 'Keep this note',
      neighbor: 'outside selection',
    };
    const filled = {
      ...original,
      values: serials.map((serial) => [serial, serial]),
      display: dates.map((date) => Array(2).fill(new Date(date).toISOString().slice(0, 10))),
      total: 2 * serials.reduce((sum, value) => sum + value, 0),
      style: { ...original.style, numberFormat: 'yyyy-mm-dd' },
    };
    expect(recovered.initial).toEqual(committed ? filled : original);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: committed ? 6 : 5,
      redoEntries: committed ? 0 : 1,
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(committed ? original : { ...original, total: null });
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(recovered.initial);
    expect(recovered.replay).toBe(!committed);
    expect(recovered.branch).toBe(committed ? null : 'redo branch');
    expect(recovered.final).toEqual({ ...filled, branch: recovered.branch });
    if (committed) expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
    else expect(recovered.raw).toEqual(checkpoint.prior);
    if (acknowledged) expect(recovered.raw).toEqual(acknowledged);
  });
}
