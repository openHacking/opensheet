import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJS } from '@opensheetjs/adapter-sheetjs';

test('reports non-default selection and active tab without frozen panes', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'unfrozen-view.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync('benchmarks/xlsx-unfrozen-view-openpyxl-2026-11-12.xlsx'),
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Worksheet tab selection is not imported');
  await expect(dialog).toContainText('Worksheet selection and active cell are not imported');
  await expect(dialog).not.toContainText('Some frozen or split worksheet panes are not imported');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(before);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'View', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    await app.open(book.id);
    book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    return { freeze: book.sheetData(sheet.id).freeze, value: await sheet.range('A1').getValues() };
  });
  expect(result).toEqual({ freeze: { rows: 0, columns: 0 }, value: [[42]] });
});

test('imports frozen panes and reports split panes from an independent workbook', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(() => window.opensheet.getWorkbook().id);
  const upload = () =>
    page.locator('#file').setInputFiles({
      name: 'panes.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: readFileSync('benchmarks/xlsx-pane-openpyxl-2026-11-12.xlsx'),
    });
  await upload();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Some frozen or split worksheet panes are not imported');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(before);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Frozen', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const initial = await book.getSheets()[0].range('A1').getValues();
    await app.open(book.id);
    book = app.getWorkbook();
    return {
      initial,
      values: await book.getSheets()[0].range('A1').getValues(),
      freeze: book.sheetData(book.getSheets()[0].id).freeze,
    };
  });
  expect(result).toEqual({ initial: [[7]], values: [[7]], freeze: { rows: 3, columns: 2 } });
});

test('imports three independent frozen-pane variants and retains them after reopening', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles({
    name: 'freeze.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync('benchmarks/xlsx-freeze-openpyxl-2026-11-12.xlsx'),
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Worksheet print settings imported');
  await expect(dialog).not.toContainText('Some frozen or split worksheet panes are not imported');
  const accept = dialog.getByRole('button', { name: 'Import converted workbook' });
  if (await accept.isVisible()) await accept.click();
  else await dialog.press('Escape');
  await expect(page.getByRole('tab', { name: 'Rows', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const get = () => book.getSheets().map((sheet) => book.sheetData(sheet.id).freeze);
    const before = get();
    await app.open(book.id);
    book = app.getWorkbook();
    return { before, after: get() };
  });
  const expected = [
    { rows: 4, columns: 0 },
    { rows: 0, columns: 3 },
    { rows: 3, columns: 2 },
  ];
  expect(result).toEqual({ before: expected, after: expected });
});

test('restores exported panes after a LibreOffice save and discloses view losses', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles({
    name: 'freeze-libreoffice.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync('benchmarks/xlsx-freeze-export-reader-2026-11-12.saved.xlsx'),
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).not.toContainText('Some frozen or split worksheet panes are not imported');
  await expect(dialog).toContainText('Worksheet tab selection is not imported');
  await expect(dialog).toContainText('Worksheet selection and active cell are not imported');
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Rows', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const snapshot = async () =>
      Promise.all(
        book.getSheets().map(async (sheet) => ({
          name: sheet.name,
          freeze: book.sheetData(sheet.id).freeze,
          value: await sheet.range('A1').getValues(),
        })),
      );
    const before = await snapshot();
    await app.open(book.id);
    book = app.getWorkbook();
    return { before, after: await snapshot() };
  });
  const expected = [
    { name: 'Rows', freeze: { rows: 4, columns: 0 }, value: [[100]] },
    { name: 'Columns', freeze: { rows: 0, columns: 3 }, value: [[101]] },
    { name: "Both '中' &", freeze: { rows: 3, columns: 2 }, value: [[102]] },
    { name: 'Unfrozen', freeze: { rows: 0, columns: 0 }, value: [[103]] },
  ];
  expect(result).toEqual({ before: expected, after: expected });
});

for (const author of ['openpyxl', 'calc'] as const) {
  test(`keeps scrolled frozen panes from ${author} and exports the reset view`, async ({
    page,
  }, info) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const previous = await page.evaluate(() => window.opensheet.getWorkbook().id);
    const name = `xlsx-scrolled-freeze-${author}-2026-12-05.xlsx`;
    await page.locator('#file').setInputFiles({
      name,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: readFileSync(`benchmarks/${name}`),
    });
    const report = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(report).toContainText('Saved frozen-pane scroll positions are reset');
    await expect(report).not.toContainText('Some frozen or split worksheet panes are not imported');
    expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(previous);
    await report.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Rows', exact: true })).toBeVisible();
    await page.reload();
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const reopened = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const scroller = app.getGrid()!.scroller;
      const origins = ['E80', 'M41', 'G20'];
      const sheets = await Promise.all(
        book.getSheets().map(async (sheet, index) => ({
          freeze: book.sheetData(sheet.id).freeze,
          anchor: (await sheet.range('A1').getValues())[0][0],
          origin: (await sheet.range(origins[index]).getValues())[0][0],
        })),
      );
      return { sheets, scroll: [scroller.scrollLeft, scroller.scrollTop] };
    });
    const expected = [
      { rows: 4, columns: 0 },
      { rows: 0, columns: 3 },
      { rows: 3, columns: 2 },
    ];
    expect(reopened).toEqual({
      sheets: ['Rows', 'Columns', 'Both'].map((name, index) => ({
        freeze: expected[index],
        anchor: index + 1,
        origin: `${name} scroll origin`,
      })),
      scroll: [0, 0],
    });

    const downloading = page.waitForEvent('download');
    await page.locator('#export-xlsx').click();
    await expect(report).toContainText('Saved frozen-pane scroll positions are reset');
    await report.getByRole('button', { name: 'Download converted XLSX' }).click();
    const output = info.outputPath('reset-panes.xlsx');
    await (await downloading).saveAs(output);
    const parsed = XLSX.read(readFileSync(output), { bookFiles: true });
    const exported = fromSheetJS(parsed, { unsupported: 'strict' });
    expect(exported.file.sheets.map((sheet) => sheet.freeze)).toEqual(expected);
    expect(exported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'WORKSHEET_PANE_SCROLL_DROPPED' }),
    );
  });
}
