import { expect, test } from '@playwright/test';
import type { Workbook, WorksheetFilter } from '@opensheetjs/core';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

for (const fixture of ['typed conditions', 'legacy long text'] as const) {
  test(`cancels ${fixture} while evaluating filters before publishing the staged edit`, async ({
    page,
  }) => {
    await page.route('**/engine.worker.js*', async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        body:
          (await response.text()) +
          `
let watchFilter = false, filterRequest, releaseFilter, stagedRecords = 0, headWrites = 0;
const NativeFilterChannel = MessageChannel;
self.MessageChannel = class extends NativeFilterChannel {
  constructor() {
    super();
    if (filterRequest === undefined || !stagedRecords || headWrites || releaseFilter) return;
    const send = this.port2.postMessage.bind(this.port2);
    this.port2.postMessage = (...args) => {
      releaseFilter = () => send(...args);
      postMessage({filterPaused: {stagedRecords, headWrites}});
    };
  }
};
const originalFilterPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  if (filterRequest !== undefined) {
    if (this.name === 'heads') headWrites++;
    if (this.name === 'records') stagedRecords++;
  }
  return originalFilterPut.apply(this, args);
};
const receiveFilterMessage = self.onmessage;
self.onmessage = (event) => {
  const {data} = event;
  if (data.watchFilter) {
    watchFilter = true;
    return;
  }
  if (watchFilter && data.method === 'execute' && data.args[0].some(c => c.type === 'core.sheet.filter')) {
    watchFilter = false;
    filterRequest = data.id;
  }
  receiveFilterMessage.call(self, event);
  if (data.method === 'cancelRequest' && data.args[0] === filterRequest) {
    filterRequest = undefined;
    releaseFilter?.();
  }
};`,
      });
    });
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ coreUrl, fixture }) => {
        const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ coreUrl);
        const storage = { database: 'filter-scan-cancel' };
        const typed = fixture === 'typed conditions';
        const rows = typed ? 20 : 12;
        let book: Workbook = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows, columns: 1 },
              { name: 'Marker', rows: 1, columns: 1 },
            ],
          },
          storage,
        );
        const [data, marker] = book.getSheets();
        const id = data.id;
        const previous: WorksheetFilter = {
          mode: 'all',
          range: data.range('A1').bounds,
          headerRows: 0,
          criteria: [{ column: 0, operator: 'isBlank' }],
        };
        // Fewer than 1,024 rows in both cases. Typed predicates cross the comparison limit within a row.
        const filter: WorksheetFilter = typed
          ? {
              mode: 'all',
              headerRows: 0,
              criteria: Array.from({ length: 64 }, (_, value) => ({
                column: 0,
                operator: 'gt',
                value,
              })),
            }
          : { column: 0, query: 'needle' };
        const read = async () => ({
          revision: book.revision,
          filter: book.sheetData(id).filter,
          hidden: book.filteredRows(id),
          marker: (await book.getSheets()[1].range('A1').getValues())[0][0],
          canRedo: book.canRedo,
          bytes: (await book.storageStats()).bytes,
        });
        try {
          const text = `Needle${'X'.repeat(32762)}`;
          await data
            .range(`A1:A${rows}`)
            .setValues(
              Array.from({ length: rows }, (_, row) => [
                row === rows - 1 ? -1 : typed ? 100 : text,
              ]),
            );
          await data.setFilter(previous);
          await marker.range('A1').setValues([[1]]);
          await marker.range('A1').setValues([[2]]);
          await book.undo();
          const before = await read();
          const worker = (book as unknown as { worker: Worker }).worker;
          const paused = new Promise<unknown>((resolve, reject) => {
            const timer = setTimeout(() => reject(new Error('Missing filter checkpoint')), 5_000);
            worker.addEventListener('message', function receive({ data }) {
              if (!data.filterPaused) return;
              worker.removeEventListener('message', receive);
              clearTimeout(timer);
              resolve(data.filterPaused);
            });
          });
          worker.postMessage({ watchFilter: true });
          const apply = (signal?: AbortSignal) =>
            book.transaction({ signal }, async (tx) => {
              const [sheet, stagedMarker] = tx.getSheets();
              await stagedMarker.range('A1').setValues([[99]]);
              await sheet.setFilter(filter);
            });
          const controller = new AbortController();
          const pending = apply(controller.signal).then(
            () => 'committed',
            (error: { code: string }) => error.code,
          );
          const atCheckpoint = await paused;
          controller.abort();
          const cancelled = await pending;
          const afterCancel = await read();
          const workbookId = book.id;
          await book.close();
          book = await openWorkbook(workbookId, storage);
          const reopened = await read();
          await apply();
          const applied = await read();
          await book.undo();
          const undone = await read();
          await book.redo();
          await book.close();
          book = await openWorkbook(workbookId, storage);
          const redone = await read();
          return {
            atCheckpoint,
            cancelled,
            before,
            afterCancel,
            reopened,
            applied,
            undone,
            redone,
            filter,
            lastRow: rows - 1,
          };
        } finally {
          await book.deleteStorage();
        }
      },
      { coreUrl, fixture },
    );
    expect(result.atCheckpoint).toMatchObject({ headWrites: 0, stagedRecords: 1 });
    expect(result.cancelled).toBe('ABORTED');
    expect(result.before).toMatchObject({ canRedo: true, hidden: [0], marker: 1 });
    expect(result.afterCancel).toEqual(result.before);
    expect(result.reopened).toEqual(result.before);
    expect(result.applied).toMatchObject({
      canRedo: false,
      hidden: [result.lastRow],
      marker: 99,
      filter: result.filter,
    });
    expect(result.undone).toMatchObject({ hidden: [0], marker: 1, filter: result.before.filter });
    expect(result.redone).toMatchObject({
      canRedo: false,
      hidden: [result.lastRow],
      marker: 99,
      filter: result.filter,
    });
  });
}
