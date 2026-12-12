import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('legacy and precise multiple rounding survives edits, history and XLSX conversion', async ({
  page,
}) => {
  test.setTimeout(60_000);
  const functions = ['CEILING', 'FLOOR', 'CEILING.PRECISE', 'FLOOR.PRECISE', 'ISO.CEILING'];
  const formulas = [
    ...functions.map((name) => `${name}(Inputs!A1,Inputs!B1)`),
    'CEILING.PRECISE(4.3,)',
    '"CEILING.PRECISE("',
  ];
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Totals' }, { name: 'Inputs' }] }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const result = await page.evaluate(
    async ({ snapshot, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [totals, inputs] = book.getSheets();
      const range = totals.range('A1:A7');
      await inputs.range('A1:B1').setValues([[-2.5, -2]]);
      await range.setFormulas(formulas.map((formula) => [formula]));
      const initial = await range.getValues();
      await inputs.range('A1').setValues([[2.5]]);
      const changed = await range.getValues();
      const undo = await book.undo();
      const undone = await range.getValues();
      const redo = await book.redo();
      await app.open(book.id);
      const reopened = await app.getWorkbook().getSheets()[0].range('A1:A7').getValues();
      return { initial, changed, undo, undone, redo, reopened, sourceId: book.id };
    },
    { snapshot, formulas },
  );
  const initial = [[-4], [-2], [-2], [-4], [-2], [5], ['CEILING.PRECISE(']];
  const error = { error: '#NUM!' };
  const changed = [[error], [error], [4], [2], [4], [5], ['CEILING.PRECISE(']];
  expect(result).toMatchObject({
    initial,
    changed,
    undo: true,
    undone: initial,
    redo: true,
    reopened: changed,
  });

  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const buffer = readFileSync(await (await download).path());
  const exported = XLSX.read(buffer, { xlfn: true, sheetStubs: true }).Sheets.Totals;
  expect(formulas.map((_, i) => exported[`A${i + 1}`]?.f)).toEqual(
    formulas.map((formula, i) => ([2, 3, 5].includes(i) ? `_xlfn.${formula}` : formula)),
  );

  await page.locator('#file').setInputFiles({
    name: 'multiple-rounding.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, result.sourceId);
  const afterImport = await page.evaluate(async () => {
    const [totals, inputs] = window.opensheet.getWorkbook().getSheets();
    const range = totals.range('A1:A7');
    const retained = await range.getValues();
    await inputs.range('B1').setValues([[0]]);
    return { retained, recalculated: await range.getValues() };
  });
  expect(afterImport).toEqual({
    retained: changed,
    recalculated: [[0], [{ error: '#DIV/0!' }], [0], [0], [0], [5], ['CEILING.PRECISE(']],
  });
});
