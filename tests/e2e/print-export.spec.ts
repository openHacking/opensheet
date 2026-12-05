import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';
import { exportPrint } from '@opensheetjs/formats';

const fixture = new URL(
  '../../benchmarks/xlsx-print-layout-2026-12-05/source.xlsx',
  import.meta.url,
);

test('prints four pages with repeated titles and both manual break axes', async ({
  page,
  browserName,
}, info) => {
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(fixture), { bookFiles: true }));
  const { text, report } = exportPrint(file, {
    sheetId: file.sheets[0].id,
    range: 'A1:D20',
    layout: {
      paper: 'A5',
      orientation: 'landscape',
      scale: 75,
      repeatRows: [0, 1],
      repeatColumns: [0, 1],
      rowBreaks: [11],
      columnBreaks: [2],
    },
  });
  expect(report).toMatchObject({ pages: 4, scale: 75, errorCells: 0 });
  await page.setContent(text);
  const pages = page.locator('.page');
  await expect(pages).toHaveCount(4);
  for (const sheetPage of await pages.all()) {
    await expect(sheetPage.getByText('Repeat key', { exact: true })).toBeVisible();
    await expect(sheetPage.getByText('excluded 22')).toHaveCount(0);
  }
  await expect(pages.nth(0).getByText('item 11')).toBeVisible();
  await expect(pages.nth(1).getByText('Amount')).toBeVisible();
  await expect(pages.nth(2).getByText('item 12')).toBeVisible();
  await expect(pages.nth(3).getByText('row 20')).toBeVisible();
  await expect(page.locator('#overflow')).toHaveAttribute('data-count', '0');
  if (browserName === 'chromium') {
    await page.pdf({
      path: info.outputPath('print-layout.pdf'),
      preferCSSPageSize: true,
      printBackground: true,
    });
  }
});

test('downloads a standalone layout from the playground and reports clipped cells', async ({
  page,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(fixture), { bookFiles: true }));
  const sourceState = await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([['Long cell '.repeat(20)]]);
    await sheet.range('A1').setStyle({ align: 'right' });
    await sheet.setColumnWidth(0, 32);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:D20').bounds });
    return { id: book.id, revision: book.revision };
  }, JSON.stringify(file));
  await page.getByRole('tab', { name: 'Code export' }).click();
  await page.getByRole('checkbox', { name: 'Selected cells only' }).check();
  await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  await expect(dialog.getByLabel('Print area')).toHaveValue('A1:D20');
  const downloadReady = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download print layout' }).click();
  const download = await downloadReady;
  expect(download.suggestedFilename()).toMatch(/-print\.html$/);
  expect(
    await page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    }),
  ).toEqual(sourceState);
  const html = info.outputPath('downloaded-print.html');
  await download.saveAs(html);
  const output = await page.context().newPage();
  await output.goto(pathToFileURL(html).href);
  await expect(output.getByRole('button', { name: 'Print / Save as PDF' })).toBeVisible();
  await expect(output.locator('#overflow')).toContainText('A1');
  await expect(output.locator('[data-cell="A1"]')).toContainText('Long cell');
  await expect(output.getByText('excluded 22')).toHaveCount(0);
});

test('saves print settings per worksheet and uses them after reopening', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(fixture), { bookFiles: true }));
  await page.evaluate((snapshot) => window.opensheet.loadJSON(snapshot), JSON.stringify(file));
  await page.getByRole('tab', { name: 'Code export' }).click();
  const button = page.getByRole('button', { name: 'Print layout', exact: true });
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  await button.click();
  await dialog.getByLabel('Print area').fill('A1:D20');
  await dialog.getByLabel('Paper').selectOption('A5');
  await dialog.getByLabel('Orientation').selectOption('landscape');
  await dialog.getByLabel('Scale (%) or fit-width', { exact: true }).fill('75');
  await dialog.getByLabel('Repeat rows').fill('1');
  await dialog.getByLabel('Repeat columns').fill('A');
  await dialog.getByLabel('Break before rows').fill('12');
  await dialog.getByLabel('Break before columns').fill('E');
  const save = dialog.getByRole('button', { name: 'Save settings' });
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Page breaks must be between cells');
  await dialog.getByLabel('Break before columns').fill('C');
  await save.click();
  await expect(dialog).toBeHidden();
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  await page.getByRole('tab', { name: 'Code export' }).click();
  await button.click();
  await expect(dialog.getByLabel('Print area')).toHaveValue('A1:D20');
  await expect(dialog.getByLabel('Repeat columns')).toHaveValue('A:A');
  await expect(dialog.getByLabel('Break before rows')).toHaveValue('12');
  const downloaded = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download print layout' }).click();
  const path = info.outputPath('saved-print-layout.html');
  await (await downloaded).saveAs(path);
  const preview = await page.context().newPage();
  await preview.goto(pathToFileURL(path).href);
  await expect(preview.locator('.page')).toHaveCount(4);
  await expect(preview.getByText('Repeat key', { exact: true })).toHaveCount(4);
  await expect(preview.getByText('excluded 22')).toHaveCount(0);
  await expect(preview.locator('#overflow')).toHaveAttribute('data-count', '0');
  if (browserName === 'chromium')
    await preview.pdf({
      path: info.outputPath('saved-print-layout.pdf'),
      preferCSSPageSize: true,
      printBackground: true,
    });

  await button.click();
  await dialog.getByLabel('Paper').selectOption('letter');
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('E22').setValues([['New revision']]);
  });
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Workbook changed');
  await expect
    .poll(() =>
      page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].getPrintSettings()?.paper),
    )
    .toBe('A5');
});
