import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';

const source = readFileSync(
  new URL(
    '../../benchmarks/formula-reader-text-join-2026-12-04.recalculated.xlsx',
    import.meta.url,
  ),
);
const warning = 'CONCAT and TEXTJOIN may convert logical values differently';

test('reviews logical text joins on XLSX import and export', async ({ page }, testInfo) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const current = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    });
  const before = await current();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  const choose = () =>
    page.locator('#file').setInputFiles({
      name: 'text-join.xlsx',
      mimeType: 'application/octet-stream',
      buffer: source,
    });
  await choose();
  await expect(dialog).toContainText(warning);
  expect(await current()).toEqual(before);
  await page.locator('#dialog-close').click();
  await expect(dialog).toBeHidden();
  expect(await current()).toEqual(before);
  await choose();
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Semantics', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const id = book.id;
    let sheet = book.getSheets()[0];
    const reads = async () => [
      (await sheet.range('B2').getValues())[0][0],
      (await sheet.range('B7').getValues())[0][0],
    ];
    await sheet.range('C1').setValues([['Expire imported caches']]);
    const original = await reads();
    await sheet.range('A1').setValues([[false]]);
    const edited = await reads();
    const undo = await book.undo();
    const undone = await reads();
    const redo = await book.redo();
    await app.open(id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return { original, edited, undo, undone, redo, reopened: await reads() };
  });
  expect(result).toEqual({
    original: ['TRUEFALSE', 'TRUE|7|2'],
    edited: ['FALSEFALSE', 'FALSE|7|2'],
    undo: true,
    undone: ['TRUEFALSE', 'TRUE|7|2'],
    redo: true,
    reopened: ['FALSEFALSE', 'FALSE|7|2'],
  });
  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning);
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('converted.xlsx');
  await (await download).saveAs(path);
  const saved = XLSX.read(readFileSync(path), { xlfn: true }).Sheets.Semantics;
  expect(saved.B2.f).toBe('_xlfn.CONCAT(A1,A7)');
  expect(saved.B7.f).toMatch(/^_xlfn\.TEXTJOIN\(/);
});
