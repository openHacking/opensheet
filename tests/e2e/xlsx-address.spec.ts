import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('ADDRESS recalculates cross-sheet text through history, reopen and XLSX', async ({ page }) => {
  const formulas = [
    'ADDRESS(Inputs!A65,Inputs!B65,,,Inputs!C65)',
    'ADDRESS(Inputs!A65,Inputs!B65,2,FALSE)',
    'ADDRESS(Inputs!A65,Inputs!B65,4)',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100 },
      { name: 'Addresses', columns: 3 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'address-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('address-inputs');
  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, addresses] = book.getSheets();
    const output = addresses.range('A1:C1');
    await inputs.range('A65:C65').setValues([[2, 27, 'Q 4']]);
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await inputs.range('A65:C65').setValues([[1048576, 16384, "O'Brien"]]);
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
  const initial = [["'Q 4'!$AA$2", 'R2C[27]', 'AA2']];
  const edited = [["'O''Brien'!$XFD$1048576", { error: '#VALUE!' }, 'XFD1048576']];
  expect(history).toEqual({ initial, edited, undone: initial, reopened: edited });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Spreadsheet applications may differ on ADDRESS qualifiers/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const saved = XLSX.read(bytes, { xlfn: true }).Sheets.Addresses;
  expect([saved.A1.f, saved.B1.f, saved.C1.f]).toEqual(formulas);
  await page.locator('#file').setInputFiles({
    name: 'addresses.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('addresses');
  const roundTrip = await page.evaluate(async () => {
    const [inputs, addresses] = window.opensheet.getWorkbook().getSheets();
    const output = addresses.range('A1:C1');
    const imported = await output.getValues();
    await inputs.range('A65:C65').setValues([[3.9, 26.8, 'Sheet2']]);
    return { imported, changed: await output.getValues() };
  });
  expect(roundTrip).toEqual({
    imported: edited,
    changed: [['Sheet2!$Z$3', 'R3C[26]', 'Z3']],
  });
});
