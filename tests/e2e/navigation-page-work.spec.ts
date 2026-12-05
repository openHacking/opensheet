import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('data jumps skip stored pages whose masks exclude the target row or column', async ({
  page,
}, testInfo) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let reads, prefix;
const get = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function (key) {
  if (reads && this.name === 'records' && typeof key === 'string' && key.startsWith(prefix))
    reads.push(key);
  return get.call(this, key);
};
addEventListener('message', ({ data }) => {
  if (data.navigationProbeStart) {
    reads = [];
    prefix = data.navigationProbeStart + '/';
    postMessage({ navigationProbeReady: true });
  }
  if (data.navigationProbeStop) {
    postMessage({ navigationProbeReads: reads });
    reads = undefined;
  }
});`,
    });
  });
  await page.goto('/');
  const result = await page.evaluate(async (core) => {
    const {
      BLOCK_ROWS,
      BLOCK_COLUMNS,
      createWorkbook,
      openWorkbook,
    }: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ core);
    const rows = 64 * BLOCK_ROWS;
    const columns = 9 * BLOCK_COLUMNS;
    const database = `navigation-page-work-${crypto.randomUUID()}`;
    let book = await createWorkbook(
      {
        sheets: [
          { name: 'Tall', rows, columns: BLOCK_COLUMNS },
          { name: 'Wide', rows: BLOCK_ROWS, columns },
        ],
      },
      { database, cacheBytes: 0 },
    );
    const id = book.id;
    const [tallId, wideId] = book.getSheets().map((sheet) => sheet.id);
    const lastLocalColumn = BLOCK_COLUMNS - 1;
    const lastLocalRow = BLOCK_ROWS - 1;
    try {
      await book.transaction({}, async (tx) => {
        const tall = tx.getSheetById(tallId)!;
        const wide = tx.getSheetById(wideId)!;
        const cell = (sheet: typeof tall, row: number, column: number) =>
          sheet.range({
            startRow: row,
            endRow: row + 1,
            startColumn: column,
            endColumn: column + 1,
          });
        for (let row = 0; row < rows; row += BLOCK_ROWS)
          await cell(tall, row, lastLocalColumn - 1).setValues([[1]]);
        for (let column = 0; column < columns; column += BLOCK_COLUMNS)
          await cell(wide, lastLocalRow - 32, column).setValues([[1]]);
        await cell(tall, 0, lastLocalColumn).setValues([[2]]);
        await cell(tall, rows - 1, lastLocalColumn).setValues([[3]]);
        await cell(wide, lastLocalRow, 0).setValues([[2]]);
        await cell(wide, lastLocalRow, columns - 1).setValues([[3]]);
      });
      await book.close();
      book = await openWorkbook(id, { database, cacheBytes: 0 });
      const worker = book['worker'];
      const message = <T>(key: string, command: Record<string, unknown>) =>
        new Promise<T>((resolve) => {
          const receive = ({ data }: MessageEvent) => {
            if (!Object.hasOwn(data, key)) return;
            worker.removeEventListener('message', receive);
            resolve(data[key]);
          };
          worker.addEventListener('message', receive);
          worker.postMessage(command);
        });
      const measure = async (jump: () => ReturnType<typeof book.navigateData>) => {
        await message('navigationProbeReady', { navigationProbeStart: id });
        const destination = await jump();
        const reads = await message<string[]>('navigationProbeReads', {
          navigationProbeStop: true,
        });
        return { destination, reads: reads.length, unique: new Set(reads).size };
      };
      const revision = book.revision;
      const tall = (row: number, direction: -1 | 1) =>
        book.navigateData(tallId, row, lastLocalColumn, 'row', direction);
      const wide = (column: number, direction: -1 | 1) =>
        book.navigateData(wideId, lastLocalRow, column, 'column', direction);
      const vertical = [await measure(() => tall(0, 1)), await measure(() => tall(rows - 1, -1))];
      const horizontal = [
        await measure(() => wide(0, 1)),
        await measure(() => wide(columns - 1, -1)),
      ];

      const middle = 32 * BLOCK_ROWS;
      const sheet = book.getSheetById(tallId)!;
      await sheet.range('AF129').setNote('A note without a cell value');
      const annotated = await tall(0, 1);
      await sheet
        .range({
          startRow: middle,
          endRow: middle + 2,
          startColumn: lastLocalColumn - 1,
          endColumn: lastLocalColumn + 1,
        })
        .merge();
      const merged = [await tall(0, 1), await tall(rows - 1, -1)];
      const undo = await book.undo();
      const undone = await tall(0, 1);
      const redo = await book.redo();
      const redone = await tall(0, 1);
      return { vertical, horizontal, revision, annotated, merged, undo, undone, redo, redone };
    } finally {
      await book.deleteStorage();
    }
  }, core);
  await testInfo.attach('navigation-page-reads', {
    body: JSON.stringify(result),
    contentType: 'application/json',
  });
  expect(result.vertical).toEqual([
    { destination: { row: 4095, column: 31, revision: result.revision }, reads: 2, unique: 2 },
    { destination: { row: 0, column: 31, revision: result.revision }, reads: 2, unique: 2 },
  ]);
  expect(result.horizontal).toEqual([
    { destination: { row: 63, column: 287, revision: result.revision }, reads: 2, unique: 2 },
    { destination: { row: 63, column: 0, revision: result.revision }, reads: 2, unique: 2 },
  ]);
  expect(result.annotated).toMatchObject({ row: 4095, column: 31 });
  expect(result.merged).toMatchObject([
    { row: 2048, column: 31 },
    { row: 2049, column: 31 },
  ]);
  expect(result.undo).toBe(true);
  expect(result.undone).toMatchObject({ row: 4095, column: 31 });
  expect(result.redo).toBe(true);
  expect(result.redone).toMatchObject({ row: 2048, column: 31 });
});
