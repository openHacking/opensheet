import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('PRODUCT and SUMSQ recalculate across sheets, history and XLSX', async ({ page }) => {
  const formulas = ['PRODUCT(Inputs!A63:A66,2)', 'SUMSQ(Inputs!A63:A66)'];
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Inputs', rows: 100 }, { name: 'Totals' }] }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ snapshot, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [inputs, totals] = book.getSheets();
      const results = totals.range('A1:A2');
      const read = async () => (await results.getValues()).flat();
      await inputs.range('A63:A66').setValues([[3], ['7'], [-2], [true]]);
      await results.setFormulas(formulas.map((formula) => [formula]));
      const initial = await read();
      await inputs.range('A65').setValues([[4]]);
      const edited = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      await app.open(book.id);
      const reopened = app.getWorkbook().getSheets()[1].range('A1:A2');
      return {
        initial,
        edited,
        undone,
        reopened: (await reopened.getValues()).flat(),
        id: book.id,
      };
    },
    { snapshot, formulas },
  );
  expect(history).toEqual({
    initial: [-12, 13],
    edited: [24, 25],
    undone: [-12, 13],
    reopened: [24, 25],
    id: expect.any(String),
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const totals = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Totals;
  expect([totals.A1.f, totals.A2.f]).toEqual(formulas);

  await page.locator('#file').setInputFiles({
    name: 'numeric-aggregation.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.id);
  await report.getByRole('button', { name: 'Close dialog' }).click();
  const roundTrip = await page.evaluate(async () => {
    const [inputs, totals] = window.opensheet.getWorkbook().getSheets();
    const results = totals.range('A1:A2');
    const imported = (await results.getValues()).flat();
    await inputs.range('A63').setValues([[5]]);
    return { imported, changed: (await results.getValues()).flat() };
  });
  expect(roundTrip).toEqual({ imported: [24, 25], changed: [40, 41] });
});
