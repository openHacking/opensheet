import { expect, type Page } from '@playwright/test';
import { BLOCK_ROWS } from '../../packages/core/src/block-layout.js';
import { test } from './browser-crash-fixture.js';
import type { readCompactionStorage } from './compaction-storage.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const rows = 2 * BLOCK_ROWS + 1;
const area = `A1:A${rows}`;
const totalFormula = `SUM(Data!${area})`;
const finalFormula = 'Control!A1*2';
const note = 'Keep this annotation when clearing contents';
const link = { target: 'https://example.com/source' };
const values = Array.from({ length: rows }, (_, row) => [
  row === 1 ? null : row === rows - 1 ? 20 : row + 1,
]);

async function openHarness(page: Page) {
  await page.route('**/clear-range-crash.html', (route) =>
    route.fulfill({
      contentType: 'text/html',
      body: '<!doctype html><title>Clear contents recovery</title>',
    }),
  );
  await page.goto('/clear-range-crash.html');
}

function livePages(storage: Awaited<ReturnType<typeof readCompactionStorage>>) {
  const decode = (bytes: readonly number[]) =>
    JSON.parse(new TextDecoder().decode(Uint8Array.from(bytes.slice(1))))[1];
  const records = new Map(storage.records);
  const head: { directory: Record<string, string> } = decode(storage.head);
  const pages = new Map<string, string>();
  for (const id of Object.values(head.directory)) {
    const directory: Record<string, { id: string }> = decode(records.get(id)!);
    for (const [address, pointer] of Object.entries(directory)) {
      expect(records.get(pointer.id)?.[0]).toBe(1);
      pages.set(address, pointer.id);
    }
  }
  return pages;
}

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`clear contents recovers rewritten and removed pages after a browser crash ${phase}`, async ({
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
        workerPath,
        phase,
        rows,
        area,
        values,
        totalFormula,
        finalFormula,
        note,
        link,
      }) => {
        const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `clear-range-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows, columns: 2 },
              { name: 'Control', rows: 1, columns: 3 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        await book.transaction({}, async (tx) => {
          const [data, control] = tx.getSheets();
          await data.range(area).setValues(values);
          await data.range(`A${rows}`).setFormulas([[finalFormula]]);
          await data.range(`B${rows}`).setValues([['outside clear']]);
          await data.range('A1').setNote(note);
          await data.range('A1').setLink(link);
          await data.range('A1:A2').merge();
          await data.range('A1:A2').setStyle({ numberFormat: '0.00' });
          await control.range('A1').setValues([[10]]);
          await control.range('B1').setFormulas([[totalFormula]]);
        });
        const [data, control] = book.getSheets();
        await control.range('C1').setValues([['previous redo']]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const warmTotal = await control.range('B1').getValues();
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        const clear = () => data.range(area).clear();
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await clear();
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 1 });
          if ((await Promise.race([clear().then(() => 'acknowledged'), boundary])) !== phase)
            throw new Error('Clear contents acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          sheetId: data.id,
          observed: book.revision,
          revision,
          warmTotal,
          prior,
          acknowledged,
        };
      },
      {
        core,
        storageModule,
        workerPath: headCrashWorker,
        phase,
        rows,
        area,
        values,
        totalFormula,
        finalFormula,
        note,
        link,
      },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch(launchOptions)).pages()[0];
    await openHarness(reopened);
    const committed = phase !== 'page-committed' && phase !== 'before-commit';
    const result = await reopened.evaluate(
      async ({ core, storageModule, database, id, rows, area, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [data, control] = book.getSheets();
          const read = async () => {
            await book.prefetch(data.id, data.range(`A1:B${rows}`).bounds);
            return {
              values: await data.range(area).getValues(),
              formulas: await data.range(area).getFormulas(),
              displays: Array.from({ length: rows }, (_, row) => book.peekDisplay(data.id, row, 0)),
              outside: await data.range(`B${rows}`).getValues(),
              control: await control.range('A1:C1').getValues(),
              totalFormula: await control.range('B1').getFormulas(),
              note: await data.range('A1').getNotes(),
              link: await data.range('A1').getLinks(),
              style: book.getStyle(book.peekCell(data.id, 0, 0)?.styleId),
              merges: book.sheetData(data.id).merges,
            };
          };
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const recovered = await read();
          let oldBranch;
          if (!committed) {
            const redo = await book.redo();
            const sentinel = await control.range('C1').getValues();
            oldBranch = { redo, sentinel, undo: await book.undo() };
            await data.range(area).clear();
          }
          const cleared = await read();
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
            cleared,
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
        rows,
        area,
        committed,
      },
    );

    const total = values.reduce((sum, [value]) => sum + (value ?? 0), 0);
    const before = {
      values,
      formulas: values.map((_, row) => [row === rows - 1 ? finalFormula : null]),
      displays: values.map(([value], row) => (row === 0 ? '1.00' : String(value ?? ''))),
      outside: [['outside clear']],
      control: [[10, total, null]],
      totalFormula: [[totalFormula]],
      note: [[note]],
      link: [[link]],
      style: { numberFormat: '0.00' },
      merges: [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 }],
    };
    const after = {
      ...before,
      values: values.map(() => [null]),
      formulas: values.map(() => [null]),
      displays: values.map(() => ''),
      control: [[10, 0, null]],
    };
    expect(checkpoint.warmTotal).toEqual([[total]]);
    expect(result.recovered).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: 1 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.cleared).toEqual(after);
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
      if (phase === 'head-committed') {
        const liveKeys = new Set(result.raw.records.map(([key]) => key));
        expect(result.unopened.records.some(([key]) => !liveKeys.has(key))).toBe(true);
      }
      if (phase === 'after-ack') expect(result.raw).toEqual(checkpoint.acknowledged);
    } else {
      expect(result.oldBranch).toEqual({ redo: true, sentinel: [['previous redo']], undo: true });
      expect(result.unopened.head).toEqual(checkpoint.prior.head);
      expect(result.raw).toEqual(checkpoint.prior);
    }

    const [first, middle, last] = [0, 1, 2].map((pageRow) => `${checkpoint.sheetId}/${pageRow}/0`);
    const priorPages = livePages(checkpoint.prior);
    expect([first, middle, last].every((key) => priorPages.has(key))).toBe(true);
    const recoveredPages = livePages(result.raw);
    if (committed) {
      expect(recoveredPages.size).toBe(priorPages.size - 1);
      expect(recoveredPages.has(middle)).toBe(false);
      expect(result.raw.records.some(([key]) => key === priorPages.get(middle))).toBe(true);
      expect(stagedPages.map(([key]) => key).sort()).toEqual(
        [recoveredPages.get(first), recoveredPages.get(last)].sort(),
      );
    } else expect(recoveredPages).toEqual(priorPages);
  });
}
