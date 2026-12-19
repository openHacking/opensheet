import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('CHOOSE follows branch changes across sheets, history, reopen and XLSX', async ({ page }) => {
  const formulas = [
    'CHOOSE(Inputs!A65,Inputs!B65,Inputs!C65,,1/0)',
    'CHOOSE(3,Inputs!B65,Inputs!C65,,1/0)',
    'SUM(CHOOSE(1,Inputs!B65:C65,8))',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100 },
      { name: 'Budget', columns: 3 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'choice-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('choice-inputs');
  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, budget] = book.getSheets();
    const output = budget.range('A1:C1');
    await inputs.range('A65:C65').setValues([[1, 12, 36]]);
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await inputs.range('A65').setValues([[2.8]]);
    const edited = await output.getValues();
    await book.undo();
    const undone = await output.getValues();
    await book.redo();
    await app.open(book.id);
    return {
      initial,
      edited,
      undone,
      reopened: await app.getWorkbook().getSheets()[1].range('A1:C1').getValues(),
    };
  }, formulas);
  const rangeError = { error: '#VALUE!' };
  expect(history).toEqual({
    initial: [[12, 0, rangeError]],
    edited: [[36, 0, rangeError]],
    undone: [[12, 0, rangeError]],
    reopened: [[36, 0, rangeError]],
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Budget: C1: OpenSheet CHOOSE requires a scalar index/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const sheet = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Budget;
  expect([sheet.A1.f, sheet.B1.f, sheet.C1.f]).toEqual(formulas);
  await page.locator('#file').setInputFiles({
    name: 'choose.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('choose');
  const roundTrip = await page.evaluate(async () => {
    const [inputs, budget] = window.opensheet.getWorkbook().getSheets();
    const output = budget.range('A1:C1');
    const imported = await output.getValues();
    await inputs.range('A65').setValues([[4]]);
    const selectedError = await output.getValues();
    await inputs.range('A65').setValues([[3]]);
    return { imported, selectedError, selectedBlank: await output.getValues() };
  });
  expect(roundTrip).toEqual({
    imported: [[36, 0, rangeError]],
    selectedError: [[{ error: '#DIV/0!' }, 0, rangeError]],
    selectedBlank: [[0, 0, rangeError]],
  });
});
