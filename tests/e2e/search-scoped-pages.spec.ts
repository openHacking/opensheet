import { expect, test } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let searchProbeKey, searchReads = 0, directoryEntries = 0;
let holdDirectory = false, releaseDirectory;
for (const method of ['keys', 'entries']) {
  const enumerate = Object[method];
  Object[method] = function (object) {
    const result = enumerate(object);
    if (searchProbeKey && Object.hasOwn(object, searchProbeKey)) directoryEntries += result.length;
    return result;
  };
}
const originalGet = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function (...args) {
  if (searchProbeKey && this.name === 'records') searchReads++;
  return originalGet.apply(this, args);
};
const NativeChannel = MessageChannel;
self.MessageChannel = class extends NativeChannel {
  constructor() {
    super();
    if (!holdDirectory) return;
    holdDirectory = false;
    const send = this.port2.postMessage.bind(this.port2);
    this.port2.postMessage = (...args) => {
      releaseDirectory = () => send(...args);
      postMessage({directoryHeld: {searchReads, directoryEntries}});
    };
  }
};
addEventListener('message', ({data}) => {
  if (data.searchProbeKey) {
    searchProbeKey = data.searchProbeKey;
    searchReads = 0;
    directoryEntries = 0;
    holdDirectory = !!data.holdDirectory;
    postMessage({probeReady: true});
  }
  if (data.reportSearchProbe) postMessage({searchProbe: {searchReads, directoryEntries}});
  if (data.method === 'cancelRequest' && releaseDirectory) {
    releaseDirectory();
    releaseDirectory = undefined;
  }
});`,
    });
  });
  await page.goto('/');
});

test('scoped Find probes small ranges directly and cancels a wider scan before reading pages', async ({
  page,
}) => {
  const result = await page.evaluate(async (moduleUrl) => {
    const { createWorkbook, BLOCK_ROWS, BLOCK_COLUMNS }: typeof import('@opensheetjs/core') =
      await import(/* @vite-ignore */ moduleUrl);
    const row = 32 * BLOCK_ROWS;
    const column = 10 * BLOCK_COLUMNS;
    const wide = {
      startRow: row,
      endRow: row + 65 * BLOCK_ROWS,
      startColumn: column,
      endColumn: column + 2,
    };
    const small = { ...wide, endRow: wide.endRow - BLOCK_ROWS };
    const book = await createWorkbook(
      { sheets: [{ name: 'Data', rows: wide.endRow, columns: column + BLOCK_COLUMNS }] },
      { database: 'scoped-search-' + crypto.randomUUID(), cacheBytes: 0 },
    );
    try {
      const sheet = book.getSheets()[0];
      await book.execute({
        type: 'core.cells.set',
        payload: {
          sheetId: sheet.id,
          cells: [
            ...Array.from({ length: 320 }, (_, i) => ({
              row: Math.floor(i / 10) * BLOCK_ROWS,
              column: (i % 10) * BLOCK_COLUMNS,
              input: { type: 'number' as const, value: i },
            })),
            { row, column, input: { type: 'string', value: 'key' } },
            { row: row + 1, column: column + 1, input: { type: 'string', value: 'key' } },
            { row, column: column + 2, input: { type: 'string', value: 'key' } },
          ],
        },
      });
      const worker = (book as unknown as { worker: Worker }).worker;
      type Counts = { searchReads: number; directoryEntries: number };
      const wait = <T>(key: string) =>
        new Promise<T>((resolve) => {
          function receive({ data }: MessageEvent) {
            if (!Object.hasOwn(data, key)) return;
            worker.removeEventListener('message', receive);
            resolve(data[key]);
          }
          worker.addEventListener('message', receive);
        });
      const reset = (holdDirectory = false) => {
        const ready = wait<boolean>('probeReady');
        worker.postMessage({ searchProbeKey: `${sheet.id}/0/0`, holdDirectory });
        return ready;
      };
      const counts = () => {
        const response = wait<Counts>('searchProbe');
        worker.postMessage({ reportSearchProbe: true });
        return response;
      };
      await reset();
      const found = await book.search(sheet.id, 'key', -1, { range: small, wholeCell: true });
      const smallCounts = await counts();
      await reset();
      const empty = await book.search(sheet.id, 'key', -1, {
        range: { ...small, startRow: row + BLOCK_ROWS },
      });
      const emptyCounts = await counts();
      await reset(true);
      const controller = new AbortController();
      const held = wait<Counts>('directoryHeld');
      const search = book
        .search(sheet.id, 'key', -1, { range: wide, signal: controller.signal })
        .then(
          () => 'completed',
          (error: { code?: string }) => error.code,
        );
      const checkpoint = await Promise.race([held, search.then(() => null)]);
      controller.abort();
      const cancelled = await search;
      await reset();
      const reverse = await book.search(sheet.id, 'key', -1, {
        range: wide,
        wholeCell: true,
        direction: 'previous',
      });
      const wideCounts = await counts();
      // A newly allocated row lives in a distant band, although the visual range stays the same.
      await sheet.insertRows(row + 1, 1);
      await reset();
      const fragmented = await book.search(sheet.id, 'key', -1, {
        range: small,
        wholeCell: true,
        direction: 'previous',
      });
      const fragmentedCounts = await counts();
      await book.undo();
      await reset();
      const restored = await book.search(sheet.id, 'key', -1, {
        range: small,
        wholeCell: true,
        direction: 'previous',
      });
      return {
        found,
        smallCounts,
        empty,
        emptyCounts,
        cancelled,
        checkpoint,
        reverse,
        wideCounts,
        fragmented,
        fragmentedCounts,
        restored,
        restoredCounts: await counts(),
        row,
        column,
      };
    } finally {
      await book.close();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.found).toEqual({ count: 2, match: { row: result.row, column: result.column } });
  expect(result.smallCounts).toEqual({ searchReads: 1, directoryEntries: 0 });
  expect(result.empty).toEqual({ count: 0, match: undefined });
  expect(result.emptyCounts).toEqual({ searchReads: 0, directoryEntries: 0 });
  expect(result.checkpoint).toEqual({ searchReads: 0, directoryEntries: 321 });
  expect(result.cancelled).toBe('ABORTED');
  expect(result.reverse).toEqual({
    count: 2,
    match: { row: result.row + 1, column: result.column + 1 },
  });
  expect(result.wideCounts).toEqual({ searchReads: 1, directoryEntries: 321 });
  expect(result.fragmented).toEqual({
    count: 2,
    match: { row: result.row + 2, column: result.column + 1 },
  });
  expect(result.fragmentedCounts).toEqual({ searchReads: 1, directoryEntries: 321 });
  expect(result.restored).toEqual(result.reverse);
  expect(result.restoredCounts).toEqual(result.smallCounts);
});

test('scoped Replace previews without scanning the directory and follows staged row identities', async ({
  page,
}) => {
  const result = await page.evaluate(async (moduleUrl) => {
    const {
      createWorkbook,
      openWorkbook,
      BLOCK_ROWS,
      BLOCK_COLUMNS,
    }: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ moduleUrl);
    const row = 32 * BLOCK_ROWS;
    const column = 10 * BLOCK_COLUMNS;
    const range = { startRow: row, endRow: row + 2, startColumn: column, endColumn: column + 2 };
    const wide = { ...range, endRow: row + 65 * BLOCK_ROWS };
    const database = 'scoped-replace-' + crypto.randomUUID();
    let book = await createWorkbook(
      { sheets: [{ name: 'Data', rows: wide.endRow, columns: column + BLOCK_COLUMNS }] },
      { database, cacheBytes: 0 },
    );
    try {
      const sheet = book.getSheets()[0];
      await book.execute({
        type: 'core.cells.set',
        payload: {
          sheetId: sheet.id,
          cells: Array.from({ length: 320 }, (_, index) => ({
            row: Math.floor(index / 10) * BLOCK_ROWS,
            column: (index % 10) * BLOCK_COLUMNS,
            input: { type: 'number' as const, value: index },
          })),
        },
      });
      const inspected = { ...range, endRow: row + 3, endColumn: column + 3 };
      await sheet.range(inspected).setValues([
        ['key', null, 'key'],
        [null, 'key', null],
        [null, null, null],
      ]);
      const worker = (book as unknown as { worker: Worker }).worker;
      type Counts = { searchReads: number; directoryEntries: number };
      const wait = <T>(key: string) =>
        new Promise<T>((resolve) => {
          function receive({ data }: MessageEvent) {
            if (!Object.hasOwn(data, key)) return;
            worker.removeEventListener('message', receive);
            resolve(data[key]);
          }
          worker.addEventListener('message', receive);
        });
      const reset = (holdDirectory = false) => {
        const ready = wait<boolean>('probeReady');
        worker.postMessage({ searchProbeKey: `${sheet.id}/0/0`, holdDirectory });
        return ready;
      };
      await reset();
      const revision = book.revision;
      const preview = await book.previewReplaceText(sheet.id, 'key', 'staged', { range });
      const probe = wait<Counts>('searchProbe');
      worker.postMessage({ reportSearchProbe: true });
      const previewCounts = await probe;
      await reset(true);
      const controller = new AbortController();
      const held = wait<Counts>('directoryHeld');
      const pending = book
        .previewReplaceText(sheet.id, 'key', 'staged', { range: wide, signal: controller.signal })
        .then(
          () => 'completed',
          (error: { code?: string }) => error.code,
        );
      const checkpoint = await Promise.race([held, pending.then(() => null)]);
      controller.abort();
      const cancelled = await pending;
      const widePreview = await book.previewReplaceText(sheet.id, 'key', 'staged', { range: wide });
      const afterPreview = book.revision;

      await book.transaction({ label: 'Replace around staged insertion' }, async (tx) => {
        const staged = tx.getSheetById(sheet.id)!;
        await tx.replaceText(sheet.id, 'key', 'staged', range);
        await staged.insertRows(row, 1);
        await staged.range({ ...range, endRow: row + 1 }).setValues([['staged', null]]);
        await tx.replaceText(sheet.id, 'staged', 'updated', range);
      });
      const finalRevision = book.revision;
      const read = () => sheet.range(inspected).getValues();
      const values = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      const redone = await read();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { database });
      return {
        preview,
        previewCounts,
        widePreview,
        checkpoint,
        cancelled,
        revision,
        afterPreview,
        finalRevision,
        values,
        undone,
        redone,
        reopened: await book.getSheets()[0].range(inspected).getValues(),
      };
    } finally {
      await book.close();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.preview).toEqual({ revision: result.revision, cells: 2 });
  expect(result.previewCounts).toEqual({ searchReads: 1, directoryEntries: 0 });
  expect(result.checkpoint).toEqual({ searchReads: 0, directoryEntries: 321 });
  expect(result.cancelled).toBe('ABORTED');
  expect(result.widePreview).toEqual(result.preview);
  expect(result.afterPreview).toBe(result.revision);
  expect(result.finalRevision).toBe(result.revision + 1);
  expect(result.values).toEqual([
    ['updated', null, null],
    ['updated', null, 'key'],
    [null, 'staged', null],
  ]);
  expect(result.undone).toEqual([
    ['key', null, 'key'],
    [null, 'key', null],
    [null, null, null],
  ]);
  expect(result.redone).toEqual(result.values);
  expect(result.reopened).toEqual(result.values);
});
