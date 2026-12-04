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

test('exports trailing XLOOKUP omissions in their portable form', async ({ page }, testInfo) => {
  const buffer = readFileSync(
    new URL(
      '../../benchmarks/formula-reader-xlookup-omitted-2026-12-05.source.xlsx',
      import.meta.url,
    ),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await page
    .locator('#file')
    .setInputFiles({ name: 'xlookup-omitted.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(dialog).toContainText(warning);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Semantics', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const read = () => sheet.range('B1:B2').getValues();
    const initial = await read();
    await sheet.range('H2').setValues([[75]]);
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return {
      initial,
      changed,
      undone,
      restored: await reopened.range('B1:B2').getValues(),
      native: await reopened.range('B1:B2').getFormulas(),
    };
  });
  expect(result).toMatchObject({
    initial: [[21], [20]],
    changed: [[21], [75]],
    undone: [[21], [20]],
    restored: [[21], [75]],
  });
  expect(result.native[0][0]).toMatch(/XLOOKUP\(2,G1:G5,H1:H5,,,-1\)$/);
  expect(result.native[1][0]).toMatch(/XLOOKUP\(2,G1:G5,H1:H5,,,\)$/);
  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning);
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('xlookup-omitted.xlsx');
  await (await download).saveAs(path);
  const output = XLSX.read(readFileSync(path), { xlfn: true }).Sheets.Semantics;
  expect(output.B1.f).toBe('_xlfn.XLOOKUP(2,G1:G5,H1:H5,,,-1)');
  expect(output.B2.f).toBe('_xlfn.XLOOKUP(2,G1:G5,H1:H5)');
});

test('exports XMATCH without empty trailing options and retains interior slots', async ({
  page,
}, testInfo) => {
  const formulas = ['_xlfn.XMATCH(2,A1:A5,0,)', '_xlfn.XMATCH(2,A1:A5,,-1)'];
  const sheet = XLSX.utils.aoa_to_sheet([[1], [2], [2], [4], [5]]);
  sheet.B1 = { t: 'n', f: formulas[0] };
  sheet.B2 = { t: 'n', f: formulas[1] };
  sheet['!ref'] = 'A1:B5';
  const input = XLSX.utils.book_new(sheet, 'Positions');
  const buffer = XLSX.write(input, { type: 'buffer', bookType: 'xlsx' });

  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles({ name: 'xmatch-omitted.xlsx', mimeType: 'application/octet-stream', buffer });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText(warning);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Positions', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const read = () => sheet.range('B1:B2').getValues();
    const initial = await read();
    await sheet.range('A2').setValues([[9]]);
    const edited = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const range = app.getWorkbook().getSheets()[0].range('B1:B2');
    return {
      initial,
      edited,
      undone,
      reopened: await range.getValues(),
      formulas: await range.getFormulas(),
    };
  });
  expect(result).toMatchObject({
    initial: [[2], [3]],
    edited: [[3], [3]],
    undone: [[2], [3]],
    reopened: [[3], [3]],
  });
  expect(result.formulas[0][0]).toMatch(/XMATCH\(2,A1:A5,0,\)$/);
  expect(result.formulas[1][0]).toMatch(/XMATCH\(2,A1:A5,,-1\)$/);

  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning);
  const pending = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('xmatch.xlsx');
  await (await pending).saveAs(path);
  const output = XLSX.read(readFileSync(path), { xlfn: true }).Sheets.Positions;
  expect(output.B1.f).toBe('_xlfn.XMATCH(2,A1:A5,0)');
  expect(output.B2.f).toBe(formulas[1]);
});
