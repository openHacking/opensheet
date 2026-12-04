import { expect, test } from '@playwright/test';
import type { CellCursor } from '@opensheetjs/core';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('retains a scan rectangle across pages and reopen and maps inserted identities to current coordinates', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ coreUrl);
    const options = { database: 'scan-range-history' };
    let book = await createWorkbook(
      { sheets: [{ name: 'Data', rows: 190, columns: 70 }] },
      options,
    );
    const errorCode = (read: Promise<unknown>) =>
      read.then(
        () => 'accepted',
        (error: { code?: string }) => error.code,
      );
    try {
      let [sheet] = book.getSheets();
      await sheet.range('A1:C2').setValues([
        ['before', 'before', 'before'],
        ['left', 0, false],
      ]);
      await sheet.range('AG2').setValues([[32]]);
      await sheet.range('A65:B65').setValues([['left', 64]]);
      await sheet.range('B66').setStyle({ bold: true });
      await sheet.range('B129').setValues([['below']]);
      const range = sheet.range('B2:AH66').bounds;
      const first = await book.scanCells(sheet.id, { range, limit: 1 });
      if (!first.cursor) throw new Error('Missing cursor');
      const unscoped = await book.scanCells(sheet.id, { limit: 1 });
      if (!unscoped.cursor) throw new Error('Missing unscoped cursor');
      const changedRange = await errorCode(
        book.scanCells(sheet.id, { cursor: first.cursor, range: sheet.range('A1:AH66').bounds }),
      );
      const scopeAdded = await errorCode(
        book.scanCells(sheet.id, { cursor: unscoped.cursor, range }),
      );
      const invalidRange = await errorCode(
        book.scanCells(sheet.id, { range: { ...range, startRow: -1 } }),
      );
      const outOfBounds = await errorCode(
        book.scanCells(sheet.id, { range: { ...range, endColumn: 71 } }),
      );
      const empty = await book.scanCells(sheet.id, { range: sheet.range('Z110').bounds });
      const partlyEmpty = await book.scanCells(sheet.id, { range: sheet.range('B3:AH65').bounds });
      async function remaining(cursor?: CellCursor) {
        const cells = [];
        for (let index = 0; cursor && index < 10; index++) {
          const next = await book.scanCells(sheet.id, {
            cursor,
            limit: 1,
            fields: ['input', 'style'],
          });
          cells.push(...next.cells);
          cursor = next.cursor;
        }
        if (cursor) throw new Error('Scan did not finish');
        return cells;
      }
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, options);
      [sheet] = book.getSheets();
      const reopened = await remaining(first.cursor);
      const afterEmpty = await remaining(partlyEmpty.cursor);
      await sheet.insertRows(1);
      await sheet.insertColumns(1);
      await sheet.range('B2').setValues([['inserted']]);
      const expired = await errorCode(book.scanCells(sheet.id, { cursor: first.cursor }));
      const moved = await book.scanCells(sheet.id, {
        range: sheet.range('B2:AI67').bounds,
        limit: 1,
      });
      const remapped = [...moved.cells, ...(await remaining(moved.cursor))];
      return {
        first,
        changedRange,
        scopeAdded,
        invalidRange,
        outOfBounds,
        empty,
        partlyEmpty,
        afterEmpty,
        reopened,
        expired,
        remapped,
      };
    } finally {
      await book.deleteStorage();
    }
  }, coreUrl);
  expect(result.first.cells).toEqual([{ row: 1, column: 1, input: { type: 'number', value: 0 } }]);
  expect(result.first.cursor.range).toEqual({
    startRow: 1,
    endRow: 66,
    startColumn: 1,
    endColumn: 34,
  });
  expect(result.changedRange).toBe('REVISION_CONFLICT');
  expect(result.scopeAdded).toBe('REVISION_CONFLICT');
  expect(result.invalidRange).toBe('INVALID_RANGE');
  expect(result.outOfBounds).toBe('INVALID_RANGE');
  expect(result.empty).toEqual({ revision: result.first.revision, cells: [] });
  expect(result.partlyEmpty.cells).toEqual([]);
  expect(result.partlyEmpty.cursor).toBeDefined();
  expect(result.afterEmpty).toEqual([
    { row: 64, column: 1, input: { type: 'number', value: 64 }, style: {} },
  ]);
  expect(result.reopened).toEqual([
    { row: 1, column: 2, input: { type: 'boolean', value: false }, style: {} },
    { row: 1, column: 32, input: { type: 'number', value: 32 }, style: {} },
    { row: 64, column: 1, input: { type: 'number', value: 64 }, style: {} },
    { row: 65, column: 1, input: { type: 'blank' }, style: { bold: true } },
  ]);
  expect(result.expired).toBe('REVISION_CONFLICT');
  expect(result.remapped.map(({ row, column, input }) => [row, column, input])).toEqual([
    [2, 2, { type: 'number', value: 0 }],
    [2, 3, { type: 'boolean', value: false }],
    [2, 33, { type: 'number', value: 32 }],
    [65, 2, { type: 'number', value: 64 }],
    [66, 2, { type: 'blank' }],
    [1, 1, { type: 'string', value: 'inserted' }],
  ]);
});

test('a cold small scan skips the directory sort and a wider scan remains cancellable', async ({
  page,
}) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        String.raw`
let scopedReadCount = 0;
let scopedDirectorySort = 0;
const originalSort = Array.prototype.sort;
Array.prototype.sort = function (...args) {
  if (this.length > 64 && typeof this[0] === 'string' && /\/\d+\/\d+$/.test(this[0])) {
    scopedDirectorySort += this.length;
  }
  return originalSort.apply(this, args);
};
let holdScopedDirectory = false, releaseScopedDirectory;
const NativeScanChannel = MessageChannel;
self.MessageChannel = class extends NativeScanChannel {
  constructor() {
    super();
    if (!holdScopedDirectory) return;
    holdScopedDirectory = false;
    const send = this.port2.postMessage.bind(this.port2);
    this.port2.postMessage = (...args) => {
      releaseScopedDirectory = () => send(...args);
      postMessage({scopedDirectoryHeld: scopedReadCount});
    };
  }
};
const scanGet = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function(...args) {
  if (this.name === 'records') scopedReadCount++;
  return scanGet.apply(this, args);
};
addEventListener('message', ({data}) => {
  if (data.armScopedDirectory) holdScopedDirectory = true;
  if (data.resetScopedReadCount) {
    scopedReadCount = 0;
    scopedDirectorySort = 0;
    postMessage({scopedReadCount: 0});
  }
  if (data.getScopedReadCount) postMessage({scopedReadCount});
  if (data.getScopedDirectorySort) postMessage({scopedDirectorySort});
  if (data.method === 'cancelRequest' && data.args[0] > 0 && releaseScopedDirectory) {
    releaseScopedDirectory();
    releaseScopedDirectory = undefined;
  }
});`,
    });
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const { createWorkbook } = await import(/* @vite-ignore */ coreUrl);
    const book = await createWorkbook(
      { sheets: [{ name: 'Data', rows: 4800, columns: 330 }] },
      {
        database: 'scan-range-page-count',
        cacheBytes: 0,
      },
    );
    try {
      const [sheet] = book.getSheets();
      // 73 distinct blocks before the target, including three that intersect only one axis.
      await book.execute({
        type: 'core.cells.set',
        payload: {
          sheetId: sheet.id,
          cells: [
            ...Array.from({ length: 70 }, (_, index) => ({
              row: Math.floor(index / 10) * 64,
              column: (index % 10) * 32,
              input: { type: 'number', value: index },
            })),
            { row: 0, column: 320, input: { type: 'number', value: -1 } },
            { row: 128, column: 320, input: { type: 'number', value: -3 } },
            { row: 640, column: 0, input: { type: 'number', value: -2 } },
            { row: 640, column: 320, input: { type: 'number', value: 42 } },
          ],
        },
      });
      const worker = book.worker as Worker;
      const report = (key: string) =>
        new Promise<number>((resolve, reject) => {
          const timer = setTimeout(() => {
            worker.removeEventListener('message', receive);
            reject(new Error('Missing worker probe response'));
          }, 10_000);
          function receive({ data }: MessageEvent) {
            if (!Object.hasOwn(data, key)) return;
            clearTimeout(timer);
            worker.removeEventListener('message', receive);
            resolve(data[key]);
          }
          worker.addEventListener('message', receive);
        });
      const probe = (key: string, result = 'scopedReadCount') => {
        const pending = report(result);
        worker.postMessage({ [key]: true });
        return pending;
      };
      const directorySorted = () => probe('getScopedDirectorySort', 'scopedDirectorySort');
      await probe('resetScopedReadCount');
      // Both ranges can return only the target. Their areas cover 64 and 65 physical pages.
      const range = { startRow: 640, endRow: 4800, startColumn: 320, endColumn: 322 };
      const small = await book.scanCells(sheet.id, { range: { ...range, endRow: 4736 } });
      const smallReads = await probe('getScopedReadCount');
      const smallSorted = await directorySorted();
      await probe('resetScopedReadCount');
      const absent = await book.scanCells(sheet.id, {
        range: { ...range, startRow: 580, endRow: 582 },
      });
      const missingReads = await probe('getScopedReadCount');
      const missingSorted = await directorySorted();

      const armed = report('scopedReadCount');
      worker.postMessage({ armScopedDirectory: true, resetScopedReadCount: true });
      await armed;
      const held = report('scopedDirectoryHeld');
      const controller = new AbortController();
      const interrupted = book.scanCells(sheet.id, { range, signal: controller.signal }).then(
        () => 'completed',
        (error: { code?: string }) => error.code,
      );
      const readsAtYield = await held;
      controller.abort();
      const cancelled = await interrupted;
      const scanned = await book.scanCells(sheet.id, { range });
      const loaded = await probe('getScopedReadCount');
      const wideSorted = await directorySorted();
      const orderedRows = [];
      let ordered = await book.scanCells(sheet.id, {
        range: { ...range, startRow: 0, endRow: 642 },
      });
      for (let batch = 0; batch < 3; batch++) {
        orderedRows.push(...ordered.cells.map((cell: { row: number }) => cell.row));
        if (!ordered.cursor) break;
        if (batch === 2) throw new Error('Unexpected continuation');
        ordered = await book.scanCells(sheet.id, { cursor: ordered.cursor });
      }
      return {
        small,
        smallReads,
        smallSorted,
        cancelled,
        readsAtYield,
        scanned,
        absent,
        loaded,
        wideSorted,
        orderedRows,
        missingReads,
        missingSorted,
      };
    } finally {
      await book.deleteStorage();
    }
  }, coreUrl);
  expect(result.cancelled).toBe('ABORTED');
  expect(result.readsAtYield).toBe(0);
  expect(result.scanned.cells).toEqual([
    { row: 640, column: 320, input: { type: 'number', value: 42 } },
  ]);
  expect(result.scanned.cursor).toBeUndefined();
  expect(result.small).toEqual(result.scanned);
  expect(result.smallReads).toBe(1);
  expect(result.smallSorted).toBe(0);
  expect(result.loaded).toBe(1);
  expect(result.wideSorted).toBe(74);
  expect(result.orderedRows).toEqual([0, 128, 640]);
  expect(result.absent).toEqual({ revision: result.scanned.revision, cells: [] });
  expect(result.missingReads).toBe(0);
  expect(result.missingSorted).toBe(0);
});
