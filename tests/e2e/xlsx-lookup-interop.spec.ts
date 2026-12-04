import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';

const source = readFileSync(
  new URL('../../benchmarks/lookup-error-reader-2026-11-22.source.xlsx', import.meta.url),
);
const warning =
  'MATCH, VLOOKUP, HLOOKUP, XLOOKUP and XMATCH may handle mixed types, duplicate keys, lookup errors, blanks or wildcards differently across spreadsheet applications';

test('previews lookup semantics before XLSX import and export', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(() => ({
    id: window.opensheet.getWorkbook().id,
    revision: window.opensheet.getWorkbook().revision,
  }));
  await page
    .locator('#file')
    .setInputFiles({ name: 'lookup.xlsx', mimeType: 'application/octet-stream', buffer: source });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText(warning);
  expect(
    await page.evaluate(() => ({
      id: window.opensheet.getWorkbook().id,
      revision: window.opensheet.getWorkbook().revision,
    })),
  ).toEqual(before);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Lookup', exact: true })).toBeVisible();
  const values = await page.evaluate(async () => {
    const app = window.opensheet;
    const initial = await app.getWorkbook().getSheets()[0].range('D1:D3').getValues();
    await app.open(app.getWorkbook().id);
    return { initial, reopened: await app.getWorkbook().getSheets()[0].range('D1:D3').getValues() };
  });
  expect(values).toEqual({
    initial: [[{ error: '#DIV/0!' }], [1], [{ error: '#DIV/0!' }]],
    reopened: [[{ error: '#DIV/0!' }], [1], [{ error: '#DIV/0!' }]],
  });
  await page.getByRole('button', { name: 'Export XLSX', exact: false }).click();
  const exportDialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(exportDialog).toContainText(warning);
  const download = page.waitForEvent('download');
  await exportDialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  expect((await download).suggestedFilename()).toMatch(/\.xlsx$/);
});

test('reviews a Calc XLOOKUP and preserves the formula after recalculation', async ({
  page,
}, testInfo) => {
  const reader = XLSX.read(
    readFileSync(
      new URL(
        '../../benchmarks/formula-reader-stable-2026-12-03-1900.recalculated.xlsx',
        import.meta.url,
      ),
    ),
    { xlfn: true },
  ).Sheets.Semantics;
  const lookup = reader.B202;
  expect(lookup.v).toBe(40);
  const subset: XLSX.WorkSheet = { '!ref': 'A1:I5', A1: lookup };
  for (let i = 1; i <= 5; i++) {
    subset[`H${i}`] = reader[`H${i}`];
    subset[`I${i}`] = reader[`I${i}`];
  }
  const input = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(input, subset, 'Lookup');
  const buffer = XLSX.write(input, { type: 'buffer', bookType: 'xlsx' });
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await page
    .locator('#file')
    .setInputFiles({ name: 'xlookup.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(dialog).toContainText(warning);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Lookup', exact: true })).toBeVisible();
  const values = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    await sheet.range('C1').setValues([['Expire cached results']]);
    const initial = await sheet.range('A1').getValues();
    await sheet.range('H3').setValues([[75]]);
    const edited = await sheet.range('A1').getValues();
    await book.undo();
    const undone = await sheet.range('A1').getValues();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return { initial, edited, undone, reopened: await sheet.range('A1').getValues() };
  });
  expect(values).toEqual({ initial: [[21]], edited: [[75]], undone: [[21]], reopened: [[75]] });
  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning);
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('xlookup.xlsx');
  await (await download).saveAs(path);
  const output = XLSX.read(readFileSync(path), { xlfn: true }).Sheets.Lookup;
  expect(output.A1.f).toBe('_xlfn.XLOOKUP(2,I1:I5,H1:H5,"missing",0,-2)');
});
