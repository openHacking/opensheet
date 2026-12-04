import { expect, test } from '@playwright/test';

test('partial range deletion keeps surviving cells through history and reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(
      createWorkbookFile({
        sheets: [
          { name: 'Source', rows: 8, columns: 3 },
          { name: 'Other', rows: 3, columns: 5 },
        ],
      }),
    );
    let book = app.getWorkbook();
    let [source, other] = book.getSheets();
    await source.range('A1:A5').setValues([[1], [2], [3], [4], [5]]);
    await other
      .range('A1:D1')
      .setFormulas([
        ['SUM(Source!A1:A5)', 'SUM(Source!A5:A2)', 'SUM(Source!A1:A2)', 'SUM(Source!A2:A4)'],
      ]);
    const read = async () => ({
      formulas: await other.range('A1:D1').getFormulas(),
      values: await other.range('A1:D1').getValues(),
    });
    const before = await read();
    await source.deleteRows(0, 2);
    const after = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    [source, other] = book.getSheets();
    const reopened = await read();
    await source.range('B1:C1').setValues([[7, 8]]);
    await source.range('C2').setFormulas([['SUM(A1:C1)']]);
    await other
      .range('A2:C2')
      .setFormulas([['SUM(Source!A1:C1)', 'SUM(Source!C1:A1)', 'Source!A1']]);
    const readColumns = async (local: string) => ({
      other: await other.range('A2:C2').getValues(),
      local: await source.range(local).getValues(),
      formula: await source.range(local).getFormulas(),
    });
    const columnsBefore = await readColumns('C2');
    await source.deleteColumns(0);
    const columnsAfter = await readColumns('B2');
    await book.undo();
    const columnsUndo = await readColumns('C2');
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    [source, other] = book.getSheets();
    return {
      before,
      after,
      undone,
      reopened,
      columnsBefore,
      columnsAfter,
      columnsUndo,
      columnsReopened: await readColumns('B2'),
    };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.before.values).toEqual([[15, 14, 3, 9]]);
  expect(result.after.values).toEqual([[12, 12, { error: '#REF!' }, 7]]);
  expect(result.undone).toEqual(result.before);
  expect(result.reopened).toEqual(result.after);
  expect(result.columnsBefore.other).toEqual([[18, 18, 3]]);
  expect(result.columnsBefore.local).toEqual([[18]]);
  expect(result.columnsAfter.other).toEqual([[15, 15, { error: '#REF!' }]]);
  expect(result.columnsAfter.local).toEqual([[15]]);
  expect(result.columnsUndo).toEqual(result.columnsBefore);
  expect(result.columnsReopened).toEqual(result.columnsAfter);
});

test('cross-sheet copies keep local references local after axis edits', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (url) => {
    const { createWorkbookFile }: typeof import('@opensheetjs/core') = await import(
      /* @vite-ignore */ url
    );
    const app = window.opensheet;
    await app.load(
      createWorkbookFile({
        sheets: [
          { name: 'Source', rows: 6, columns: 5 },
          { name: 'Destination', rows: 6, columns: 5 },
        ],
      }),
    );
    let book = app.getWorkbook();
    let [source, destination] = book.getSheets();
    await source.range('A1:C2').setValues([
      [2, 3, 5],
      [null, 4, null],
    ]);
    await destination.range('A2:C3').setValues([
      [20, 30, 50],
      [200, 300, 500],
    ]);
    await source.range('E3').setFormulas([['A1+SUM($B$1:B2)+Source!$C$1']]);

    await source.insertRows(0);
    const inserted = {
      formula: await source.range('E4').getFormulas(),
      value: await source.range('E4').getValues(),
    };
    await source.deleteRows(2);
    const afterDelete = {
      formula: await source.range('E3').getFormulas(),
      value: await source.range('E3').getValues(),
    };
    await source.range('E3').copyTo(destination.range('E3'));
    await source.range('E3').copyTo(destination.range('E4'), { mode: 'formulas' });
    const copies = async () => ({
      formulas: await destination.range('E3:E4').getFormulas(),
      values: await destination.range('E3:E4').getValues(),
    });
    const copied = await copies();
    const undoFormulas = await book.undo();
    const undoAll = await book.undo();
    const undone = await copies();
    const redoAll = await book.redo();
    const redoFormulas = await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    [source, destination] = book.getSheets();
    return {
      inserted,
      afterDelete,
      copied,
      undoFormulas,
      undoAll,
      undone,
      redoAll,
      redoFormulas,
      reopened: await copies(),
    };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  const copied = {
    formulas: [["((A2+SUM($B$2:B2))+'Source'!$C$2)"], ["((A3+SUM($B$2:B3))+'Source'!$C$2)"]],
    values: [[55], [535]],
  };
  expect(result).toEqual({
    inserted: { formula: [["((A2+SUM($B$2:B3))+'Source'!$C$2)"]], value: [[14]] },
    afterDelete: { formula: [["((A2+SUM($B$2:B2))+'Source'!$C$2)"]], value: [[10]] },
    copied,
    undoFormulas: true,
    undoAll: true,
    undone: { formulas: [[null], [null]], values: [[null], [null]] },
    redoAll: true,
    redoFormulas: true,
    reopened: copied,
  });
});
