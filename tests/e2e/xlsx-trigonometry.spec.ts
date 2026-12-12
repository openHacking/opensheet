import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('angle formulas follow cross-sheet edits, history and XLSX round trips', async ({ page }) => {
  test.setTimeout(60_000);
  const formulas = [
    'ROUND(SIN(RADIANS(Inputs!A1)),9)',
    'ROUND(COS(RADIANS(Inputs!A1)),9)',
    'ROUND(TAN(RADIANS(Inputs!A1)),9)',
    'ROUND(DEGREES(ATAN2(Inputs!B1,Inputs!C1)),9)',
    'ROUND(DEGREES(ASIN(Inputs!B1)),9)',
    'ROUND(DEGREES(ACOS(Inputs!B1)),9)',
    'ROUND(DEGREES(ATAN(Inputs!B1)),9)',
    'ROUND(PI(),9)',
  ];
  const initial = [0.5, 0.866025404, 0.577350269, 90, 0, 90, 0, 3.141592654];
  const edited = [0.866025404, -0.5, -1.732050808, { error: '#DIV/0!' }, 0, 90, 0, 3.141592654];
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Inputs' }, { name: 'Angles' }] }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ snapshot, expressions }) => {
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [inputs, angles] = book.getSheets();
      const source = inputs.range('A1:C1');
      const results = angles.range('A1:A8');
      await source.setValues([[30, 0, 2]]);
      await results.setFormulas(expressions.map((expression) => [expression]));
      const initial = (await results.getValues()).flat();
      await source.setValues([[120, 0, 0]]);
      const edited = (await results.getValues()).flat();
      await book.undo();
      const undone = (await results.getValues()).flat();
      await book.redo();
      await app.open(book.id);
      const reopened = app.getWorkbook().getSheets()[1].range('A1:A8');
      return {
        initial,
        edited,
        undone,
        reopened: (await reopened.getValues()).flat(),
        id: book.id,
      };
    },
    { snapshot, expressions: formulas },
  );
  expect(history).toEqual({
    initial,
    edited,
    undone: initial,
    reopened: edited,
    id: expect.any(String),
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const exported = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Angles;
  expect(formulas.map((_, index) => exported[`A${index + 1}`]?.f)).toEqual(formulas);

  await page.locator('#file').setInputFiles({
    name: 'angles.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.id);
  await expect(report).toContainText('0 approximations · 0 omitted features · 0 blocked features');
  await report.getByRole('button', { name: 'Close dialog' }).click();
  const roundTrip = await page.evaluate(async () => {
    const [inputs, angles] = window.opensheet.getWorkbook().getSheets();
    const results = angles.range('A1:A8');
    const imported = (await results.getValues()).flat();
    await inputs.range('A1:C1').setValues([[-45, -1, 1]]);
    return { imported, changed: (await results.getValues()).flat() };
  });
  expect(roundTrip).toEqual({
    imported: edited,
    changed: [-0.707106781, 0.707106781, -1, 135, -90, 180, -45, 3.141592654],
  });
});
