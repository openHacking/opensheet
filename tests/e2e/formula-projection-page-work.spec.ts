import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('formula projections reuse the active page while reading cross-sheet dependencies', async ({
  page,
}, testInfo) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let prefix, reads, keys;
const get = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function (key) {
  if (prefix && this.name === 'records' && typeof key === 'string' && key.startsWith(prefix)) {
    reads++;
    keys.add(key);
  }
  return get.call(this, key);
};
addEventListener('message', ({ data }) => {
  if (data.startFormulaProjection) {
    prefix = data.startFormulaProjection + '/';
    reads = 0;
    keys = new Set();
    postMessage({ formulaProjectionReady: true });
  }
  if (data.endFormulaProjection) {
    prefix = undefined;
    postMessage({ formulaProjectionReads: { reads, unique: keys.size } });
  }
});`,
    });
  });
  await page.goto('/');
  const result = await page.evaluate(async (core) => {
    const { createWorkbook, openWorkbook }: typeof import('@opensheetjs/core') = await import(
      /* @vite-ignore */ core
    );
    const options = { database: `formula-projection-${crypto.randomUUID()}`, cacheBytes: 0 };
    let book = await createWorkbook(
      {
        sheets: [
          { name: 'Data', rows: 65, columns: 2 },
          { name: 'Rates', rows: 1, columns: 1 },
        ],
      },
      options,
    );
    const id = book.id;
    try {
      const [data, rates] = book.getSheets();
      await data.range('A1:A2').setValues([[10], [20]]);
      await rates.range('A1').setValues([[3]]);
      await data.range('B1:B2').setFormulas([['A1+Rates!A1+A2'], ['B1+A2']]);
      await data.range('A65').setValues([[2]]);
      await data.range('B65').setFormulas([['A65+Rates!A1+B1']]);
      await book.close();
      book = await openWorkbook(id, options);
      const output = book.getSheets()[0].range('B1:B2');
      const worker = book['worker'];
      const message = <T>(key: string, command: Record<string, string | boolean>) =>
        new Promise<T>((resolve) => {
          const receive = ({ data }: MessageEvent) => {
            if (!Object.hasOwn(data, key)) return;
            worker.removeEventListener('message', receive);
            resolve(data[key]);
          };
          worker.addEventListener('message', receive);
          worker.postMessage(command);
        });
      const measure = async <T>(read: () => Promise<T>) => {
        await message('formulaProjectionReady', { startFormulaProjection: id });
        const value = await read();
        const work = await message<{ reads: number; unique: number }>('formulaProjectionReads', {
          endFormulaProjection: true,
        });
        return { value, work };
      };
      const scan = () =>
        book.scanCells(data.id, { range: output.bounds, fields: ['input', 'value', 'display'] });
      const revision = book.revision;
      const scanned = await measure(scan);
      const ranged = await measure(() => output.getDisplayValues());
      const acrossPages = await book.getSheets()[0].range('B1:B65').getValues();
      const afterReads = book.revision;
      await book
        .getSheets()[1]
        .range('A1')
        .setValues([[7]]);
      const edited = await measure(scan);
      const undo = await book.undo();
      const restored = await output.getValues();
      return { revision, afterReads, scanned, ranged, acrossPages, edited, undo, restored };
    } finally {
      await book.deleteStorage();
    }
  }, core);
  const expectedScan = (revision: number, first: number, second: number) => ({
    revision,
    cells: [
      {
        row: 0,
        column: 1,
        input: { type: 'formula', expression: 'A1+Rates!A1+A2' },
        value: first,
        display: String(first),
      },
      {
        row: 1,
        column: 1,
        input: { type: 'formula', expression: 'B1+A2' },
        value: second,
        display: String(second),
      },
    ],
  });
  expect(result.afterReads).toBe(result.revision);
  expect(result.scanned.value).toEqual(expectedScan(result.revision, 33, 53));
  expect(result.ranged.value).toEqual([['33'], ['53']]);
  expect(result.acrossPages).toEqual([
    [33],
    [53],
    ...Array.from({ length: 62 }, () => [null]),
    [38],
  ]);
  expect(result.edited.value).toEqual(expectedScan(result.revision + 1, 37, 57));
  expect(result.undo).toBe(true);
  expect(result.restored).toEqual([[33], [53]]);
  const work = { scan: result.scanned.work, range: result.ranged.work, edited: result.edited.work };
  await testInfo.attach('formula-projection-reads', {
    body: JSON.stringify(work),
    contentType: 'application/json',
  });
  expect(work).toEqual({
    scan: { reads: 3, unique: 2 },
    range: { reads: 2, unique: 2 },
    edited: { reads: 3, unique: 2 },
  });
});
