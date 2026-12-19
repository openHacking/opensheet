import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src`;

test('known-empty viewport tiles skip cell probes while split physical pages retain content', async ({
  page,
}, testInfo) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
import { ColumnPage } from ${JSON.stringify(`${core}/block-codec.ts`)};
let measure = false, probes = 0;
const cell = ColumnPage.prototype.cell;
ColumnPage.prototype.cell = function (...args) {
  if (measure) probes++;
  return cell.apply(this, args);
};
addEventListener('message', ({ data }) => {
  if (data.beginCellProbe) {
    measure = true;
    probes = 0;
    postMessage({ probeStarted: true });
  }
  if (data.endCellProbe) {
    measure = false;
    postMessage({ probes });
  }
});`,
    });
  });
  await page.goto('/');
  const report = await page.evaluate(async (core) => {
    const { BLOCK_ROWS, BLOCK_COLUMNS, createWorkbook }: typeof import('@opensheetjs/core') =
      await import(/* @vite-ignore */ `${core}/index.ts`);
    const operations: import('@opensheetjs/core').OperationTiming[] = [];
    const book = await createWorkbook(
      { sheets: [{ name: 'Sparse', rows: BLOCK_ROWS * 2, columns: BLOCK_COLUMNS * 2 }] },
      { onOperationTiming: (operation) => operations.push(operation) },
    );
    const worker = book['worker'];
    const message = <T>(key: string, command: string) =>
      new Promise<T>((resolve) => {
        const receive = ({ data }: MessageEvent) => {
          if (!Object.hasOwn(data, key)) return;
          worker.removeEventListener('message', receive);
          resolve(data[key]);
        };
        worker.addEventListener('message', receive);
        worker.postMessage({ [command]: true });
      });
    const [sheet] = book.getSheets();
    const range = sheet.range('AG65:BL128').bounds;
    const measure = async (read: () => Promise<unknown>) => {
      await message('probeStarted', 'beginCellProbe');
      await read();
      const probes = await message<number>('probes', 'endCellProbe');
      const timing = operations.filter(({ method }) => method === 'read').at(-1)?.read;
      return { probes, timings: timing };
    };
    const inspect = () => {
      let loaded = 0;
      const occupied = [];
      for (let row = range.startRow; row < range.endRow; row++)
        for (let column = range.startColumn; column < range.endColumn; column++) {
          if (book.isLoaded(sheet.id, row, column)) loaded++;
          const record = book.peekCell(sheet.id, row, column);
          const value = book.peekValue(sheet.id, row, column);
          const display = book.peekDisplay(sheet.id, row, column);
          if (record || value !== null || display !== '')
            occupied.push({
              row,
              column,
              input: record?.input,
              note: record?.note,
              value,
              display,
            });
        }
      return { loaded, occupied };
    };
    try {
      // Keep the sheet populated without creating a record for the target tile.
      await sheet.range('A1').setValues([[7]]);
      const prefetch = () => book.prefetch(sheet.id, range);
      const empty = await measure(prefetch);
      const initial = inspect();
      let ordinaryFull = false;
      const ordinary = await measure(async () => {
        const data = await book.readRange(sheet.id, range);
        const displays = Object.values(data.display);
        const values = Object.values(data.calculated);
        ordinaryFull =
          Object.keys(data.cells).length === 0 &&
          values.length === 2048 &&
          values.every((value) => value === null) &&
          displays.length === 2048 &&
          displays.every((display) => display === '');
      });
      await book.transaction({}, async (tx) => {
        const [data] = tx.getSheets();
        await data.insertColumns(BLOCK_COLUMNS, 1);
        await data.range('AG65').setFormulas([['A1+2']]);
        await data.range('AH65').setNote('A blank input can still have a note');
      });
      const split = await measure(prefetch);
      const edited = inspect();
      const undo = await book.undo();
      const undone = await measure(prefetch);
      const restored = inspect();
      const redo = await book.redo();
      await prefetch();
      const redone = inspect();
      // The new column forms the first physical page. After removing its only
      // cell, it is absent, but the second physical page still has the note.
      await sheet.range('AG65').clear();
      const firstPageAbsent = await measure(prefetch);
      return {
        empty,
        initial,
        ordinary,
        ordinaryFull,
        split,
        edited,
        undo,
        undone,
        restored,
        redo,
        redone,
        firstPageAbsent,
        noteOnly: inspect(),
      };
    } finally {
      await book.deleteStorage();
    }
  }, core);
  await testInfo.attach('empty-viewport-page-work', {
    body: JSON.stringify(report, null, 2),
    contentType: 'application/json',
  });
  const empty = { loaded: 2048, occupied: [] };
  const edited = {
    loaded: 2048,
    occupied: [
      {
        row: 64,
        column: 32,
        input: { type: 'formula', expression: 'A1+2' },
        value: 9,
        display: '9',
      },
      {
        row: 64,
        column: 33,
        input: { type: 'blank' },
        note: 'A blank input can still have a note',
        value: null,
        display: '',
      },
    ],
  };
  expect(report.initial).toEqual(empty);
  expect(report.ordinaryFull).toBe(true);
  expect(report.ordinary).toMatchObject({ probes: 2048, timings: { absentPages: 1 } });
  expect(report.edited).toEqual(edited);
  expect(report.split.probes).toBeGreaterThanOrEqual(2048);
  expect(report.undo).toBe(true);
  expect(report.restored).toEqual(empty);
  expect(report.redo).toBe(true);
  expect(report.redone).toEqual(edited);
  expect(report.firstPageAbsent).toMatchObject({ probes: 2048, timings: { absentPages: 1 } });
  expect(report.noteOnly).toEqual({ ...edited, occupied: edited.occupied.slice(1) });
  expect(report.empty).toMatchObject({ probes: 0, timings: { absentPages: 1 } });
  expect(report.undone).toMatchObject({ probes: 0, timings: { absentPages: 1 } });
});
