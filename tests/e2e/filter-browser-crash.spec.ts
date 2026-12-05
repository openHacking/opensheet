import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storage = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const edits = [
  { sheet: 0, cell: 'A2', value: 16 },
  { sheet: 0, cell: 'A66', value: 1 },
  { sheet: 0, cell: 'A130', value: 20 },
  { sheet: 1, cell: 'A1', value: 12 },
];
const rows = 130;
const filter = {
  mode: 'all',
  range: { startRow: 0, endRow: rows, startColumn: 0, endColumn: 2 },
  headerRows: 1,
  criteria: [{ column: 1, operator: 'eq', value: true }],
} as const;

function expected(committed: boolean) {
  const limit = committed ? 12 : 8;
  const units = Array.from({ length: rows - 1 }, (_, row) => [2, 6, 10, 14][row % 4]);
  if (committed) {
    units[0] = 16;
    units[64] = 1;
    units[128] = 20;
  }
  return {
    filter,
    limit,
    filtered: units.flatMap((value, i) => (value > limit ? [] : [i + 1])),
    values: [['Units', 'Eligible'], ...units.map((value) => [value, value > limit])],
    formulas: units.map((_, i) => [`A${i + 2}>Limits!$A$1`]),
    manuallyHidden: true,
  };
}

for (const phase of ['page-committed', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`formula-filter visibility follows the durable inputs after a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, storage, workerPath, phase, rows, edits, filter }) => {
        const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storage
        );
        const database = `filter-browser-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows, columns: 2 },
              { name: 'Limits', rows: 1, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, limits] = book.getSheets();
        const ids = [data.id, limits.id];
        await data.range('A1:B1').setValues([['Units', 'Eligible']]);
        await data
          .range(`A2:A${rows}`)
          .setValues(Array.from({ length: rows - 1 }, (_, i) => [[2, 6, 10, 14][i % 4]]));
        await data
          .range(`B2:B${rows}`)
          .setFormulas(Array.from({ length: rows - 1 }, (_, i) => [`A${i + 2}>Limits!$A$1`]));
        await limits.range('A1').setValues([[8]]);
        await data.setRowHidden(3, true);
        await data.setFilter({ ...filter, criteria: [...filter.criteria] });
        await limits.range('B1').setValues([['previous redo']]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        const apply = () =>
          book.transaction({}, async (tx) => {
            for (const { sheet, cell, value } of edits)
              await tx
                .getSheetById(ids[sheet])!
                .range(cell)
                .setValues([[value]]);
          });
        if (phase === 'after-ack') {
          await apply();
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          const acknowledgement = apply().then(() => 'acknowledged');
          if ((await Promise.race([boundary, acknowledgement])) !== phase)
            throw new Error('Filtered edit acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          revision,
          prior,
          observedRevision: book.revision,
          observedFiltered: book.filteredRows(data.id),
        };
      },
      { core, storage, workerPath: headCrashWorker, phase, rows, edits, filter },
    );
    const preCrashAcknowledged = phase === 'after-ack';
    expect(saved.observedRevision).toBe(saved.revision + Number(preCrashAcknowledged));
    expect(saved.observedFiltered).toEqual(expected(preCrashAcknowledged).filtered);
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/#budget');
    await expect(reopened.locator('#scene-title')).toHaveText('Budget Simulator');
    const committed = phase === 'before-ack' || preCrashAcknowledged;
    const { database, id } = saved;
    const { staged, raw } = await reopened.evaluate(
      async ({ core, storage, database, id }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storage
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        const raw = await readCompactionStorage(database, id);
        const [data] = book.getSheets();
        const app = window.opensheet;
        await app.attachWorkbook(book);
        app.selection.set({ sheetId: data.id, ...data.range('A1').bounds });
        return { staged, raw };
      },
      { core, storage, database, id },
    );
    const grid = reopened.getByRole('grid', { name: 'Spreadsheet', exact: true });
    await grid.press('ArrowDown');
    expect(await reopened.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(
      committed ? 1 : 4,
    );
    const result = await reopened.evaluate(
      async ({ rows, edits, committed }) => {
        const book = window.opensheet.getWorkbook();
        const [data, limits] = book.getSheets();
        const ids = [data.id, limits.id];
        const read = async () => {
          const metadata = book.sheetData(data.id);
          return {
            filter: metadata.filter,
            limit: (await limits.range('A1').getValues())[0][0],
            filtered: book.filteredRows(data.id),
            values: await data.range(`A1:B${rows}`).getValues(),
            formulas: await data.range(`B2:B${rows}`).getFormulas(),
            manuallyHidden: metadata.rows[metadata.rowOrder[3]]?.hidden,
          };
        };
        const audit = await book.verifyHistory();
        const bytes = (await book.storageStats()).bytes;
        const initial = await read();
        let branch;
        if (!committed) {
          const redo = await book.redo();
          const marker = (await limits.range('B1').getValues())[0][0];
          const undo = await book.undo();
          branch = { redo, marker, undo };
          await book.transaction({}, async (tx) => {
            for (const { sheet, cell, value } of edits)
              await tx
                .getSheetById(ids[sheet])!
                .range(cell)
                .setValues([[value]]);
          });
        }
        const published = await read();
        const undo = await book.undo();
        const undone = await read();
        const redo = await book.redo();
        const redone = await read();
        const extraRedo = await book.redo();
        return {
          audit,
          bytes,
          initial,
          published,
          branch,
          undo,
          undone,
          redo,
          redone,
          extraRedo,
        };
      },
      { rows, edits, committed },
    );

    expect(result.initial).toEqual(expected(committed));
    expect(result.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(raw.scratch).toEqual([]);
    expect(result.bytes).toBe(raw.charged);
    expect(result.published).toEqual(expected(true));
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(expected(false));
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(expected(true));
    expect(result.extraRedo).toBe(false);
    if (committed) {
      const metadataId = (bytes: number[]) =>
        JSON.parse(new TextDecoder().decode(Uint8Array.from(bytes.slice(1))))[1].meta;
      expect(raw.head).not.toEqual(saved.prior.head);
      expect(metadataId(raw.head)).toBe(metadataId(saved.prior.head));
    } else {
      expect(staged.head).toEqual(saved.prior.head);
      const priorKeys = new Set(saved.prior.records.map(([key]) => key));
      const pages = staged.records
        .filter(([key, bytes]) => bytes[0] === 1 && !priorKeys.has(key))
        .map(([, bytes]) => decodeBlock(Uint8Array.from(bytes.slice(1))));
      const values = pages.map((page) => {
        const input = (page.cell(32) ?? page.cell(0))?.input;
        if (input?.type !== 'number') throw new Error('Missing staged numeric input');
        return input.value;
      });
      expect(values.sort((a, b) => a - b)).toEqual(
        phase === 'page-committed' ? [1, 16] : [1, 12, 16, 20],
      );
      expect(raw).toEqual(saved.prior);
      expect(result.branch).toEqual({ redo: true, marker: 'previous redo', undo: true });
    }
  });
}
