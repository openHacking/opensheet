import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';

test('reviews COUNT reference coercion before XLSX import and export', async ({
  page,
}, testInfo) => {
  const sheet = XLSX.utils.aoa_to_sheet([
    [true, 0],
    [2, 0],
    [false, 0],
  ]);
  const formulas = ['COUNT(A1:A3)', 'COUNT(A1,A2,A3)', 'COUNT(1,"7",TRUE)'];
  formulas.forEach((expression, index) => {
    sheet[`B${index + 1}`] = { t: 'n', f: expression };
  });
  const buffer = XLSX.write(XLSX.utils.book_new(sheet, 'Counts'), {
    type: 'buffer',
    bookType: 'xlsx',
  });
  const warning = 'COUNT may include referenced Boolean cells in some spreadsheet applications';
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const identity = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    });
  const before = await identity();
  await page.locator('#file').setInputFiles({
    name: 'counts.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer,
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog.locator('li', { hasText: 'Counts: B1:' })).toContainText(warning);
  expect(await identity()).toEqual(before);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');

  const expected = [
    [true, 1],
    [2, 1],
    [false, 3],
  ];
  const readValues = () =>
    page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].range('A1:B3').getValues());
  expect(await readValues()).toEqual(expected);
  const imported = await identity();
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Counts', exact: true })).toBeVisible();
  expect(await identity()).toEqual(imported);
  expect(await readValues()).toEqual(expected);

  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning);
  const downloaded = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('counts.xlsx');
  await (await downloaded).saveAs(path);
  const output = XLSX.read(await readFile(path), { type: 'buffer', sheetStubs: true });
  expect(formulas.map((_, index) => output.Sheets.Counts[`B${index + 1}`]?.f)).toEqual(formulas);
  expect(await identity()).toEqual(imported);
});
