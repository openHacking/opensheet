import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;
const codec = `/@fs${process.cwd()}/packages/core/src/block-codec.ts`;

for (const cacheBytes of [0, 64 * 1024, 1024 * 1024]) {
  test(`decodes only projected packed-page records with a ${cacheBytes}-byte cache`, async ({
    page,
  }, testInfo) => {
    await page.route('**/engine.worker.js*', async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        body:
          (await response.text()) +
          `
import { ColumnPage as ProbedPage } from ${JSON.stringify(codec)};
let watching = false, maps = 0, cells = 0, slotLists = 0;
const originalMap = Object.getOwnPropertyDescriptor(ProbedPage.prototype, 'cells');
Object.defineProperty(ProbedPage.prototype, 'cells', {
  ...originalMap,
  get() {
    if (watching) maps++;
    return originalMap.get.call(this);
  },
});
const originalCell = ProbedPage.prototype.cell;
ProbedPage.prototype.cell = function (offset) {
  if (watching) cells++;
  return originalCell.call(this, offset);
};
const originalSlotList = ProbedPage.prototype.scanOffsets;
const seenLists = new WeakSet();
if (originalSlotList) ProbedPage.prototype.scanOffsets = function () {
  const list = originalSlotList.call(this);
  if (watching && !seenLists.has(list)) slotLists++;
  seenLists.add(list);
  return list;
};
addEventListener('message', ({ data }) => {
  if (data.startScanWork) {
    maps = cells = slotLists = 0;
    watching = true;
    postMessage({ scanWorkReady: true });
  }
  if (data.endScanWork) {
    watching = false;
    postMessage({ scanWork: { maps, cells, slotLists } });
  }
});`,
      });
    });
    await page.goto('/');
    const result = await page.evaluate(
      async ({ core, cacheBytes }) => {
        const { BLOCK_ROWS, BLOCK_COLUMNS, createWorkbook }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ core);
        const book = await createWorkbook(
          { sheets: [{ name: 'Packed', rows: BLOCK_ROWS, columns: BLOCK_COLUMNS }] },
          { cacheBytes },
        );
        try {
          const [sheet] = book.getSheets();
          const end = sheet.range('AE64:AF64');
          await sheet
            .range('A1:AF64')
            .setValues(
              Array.from({ length: BLOCK_ROWS }, (_, row) =>
                Array.from({ length: BLOCK_COLUMNS }, (_, column) => row * BLOCK_COLUMNS + column),
              ),
            );
          await sheet.range('AE64').setFormulas([['2+3']]);
          await sheet.range('AF64').setValues([[null]]);
          await sheet.range('AF64').setNote('Retained blank');
          await sheet.range('AF64').setStyle({ bold: true });
          await sheet.range('A1').getValues();
          const beforeCache = (await book.storageStats()).cacheBytes;
          const worker = book['worker'];
          type Work = { maps: number; cells: number; slotLists: number };
          const message = <T>(key: string, command: Record<string, boolean>) =>
            new Promise<T>((resolve) => {
              const receive = ({ data }: MessageEvent) => {
                if (!Object.hasOwn(data, key)) return;
                worker.removeEventListener('message', receive);
                resolve(data[key]);
              };
              worker.addEventListener('message', receive);
              worker.postMessage(command);
            });
          const begin = () => message<boolean>('scanWorkReady', { startScanWork: true });
          const endProbe = () => message<Work>('scanWork', { endScanWork: true });
          const revision = book.revision;
          await begin();
          const first = await book.scanCells(sheet.id, { limit: 1 });
          const firstWork = await endProbe();
          const scanCache = (await book.storageStats()).cacheBytes;
          if (!first.cursor) throw new Error('Expected an in-page cursor');
          await begin();
          const second = await book.scanCells(sheet.id, { cursor: first.cursor, limit: 1 });
          const secondWork = await endProbe();
          await begin();
          const scoped = await book.scanCells(sheet.id, {
            range: end.bounds,
            fields: ['input', 'note', 'style'],
          });
          const scopedWork = await endProbe();
          await begin();
          const projected = await book.scanCells(sheet.id, {
            limit: 1,
            fields: ['input', 'value', 'display'],
          });
          const projectedWork = await endProbe();

          await sheet.range('A1').setValues([[null]]);
          await begin();
          const edited = await book.scanCells(sheet.id, { limit: 1 });
          const editedWork = await endProbe();
          const undo = await book.undo();
          const restored = await book.scanCells(sheet.id, { limit: 1 });
          return {
            revision,
            first,
            second,
            scoped,
            projected,
            edited,
            undo,
            restored,
            firstWork,
            secondWork,
            scopedWork,
            projectedWork,
            editedWork,
            scanCache,
            beforeCache,
          };
        } finally {
          await book.deleteStorage();
        }
      },
      { core, cacheBytes },
    );
    expect(result.first.cells).toEqual([
      { row: 0, column: 0, input: { type: 'number', value: 0 } },
    ]);
    expect(result.first.cursor?.offset).toBe(1);
    expect(result.second.cells).toEqual([
      { row: 0, column: 1, input: { type: 'number', value: 1 } },
    ]);
    expect(result.second.cursor?.offset).toBe(2);
    expect(result.scoped).toEqual({
      revision: result.revision,
      cells: [
        { row: 63, column: 30, input: { type: 'formula', expression: '2+3' }, style: {} },
        {
          row: 63,
          column: 31,
          input: { type: 'blank' },
          style: { bold: true },
          note: 'Retained blank',
        },
      ],
    });
    expect(result.edited.revision).toBe(result.revision + 1);
    expect(result.projected.cells).toEqual([{ ...result.first.cells[0], value: 0, display: '0' }]);
    expect(result.edited.cells).toEqual(result.second.cells);
    expect(result.undo).toBe(true);
    expect(result.restored.cells).toEqual(result.first.cells);
    const work = {
      first: result.firstWork,
      second: result.secondWork,
      scoped: result.scopedWork,
      projected: result.projectedWork,
      edited: result.editedWork,
    };
    await testInfo.attach('scan-page-work', {
      body: JSON.stringify(work),
      contentType: 'application/json',
    });
    expect(work).toEqual({
      first: { maps: 0, cells: 1, slotLists: 1 },
      second: { maps: 0, cells: 1, slotLists: cacheBytes ? 0 : 1 },
      scoped: { maps: 0, cells: 2, slotLists: cacheBytes ? 0 : 1 },
      projected: { maps: 0, cells: 1, slotLists: cacheBytes ? 0 : 1 },
      edited: { maps: 0, cells: 1, slotLists: 1 },
    });
    expect(result.scanCache).toBeLessThanOrEqual(cacheBytes);
    if (cacheBytes === 0) expect(result.scanCache).toBe(0);
    if (cacheBytes === 1024 * 1024) expect(result.scanCache - result.beforeCache).toBe(4096);
  });
}
