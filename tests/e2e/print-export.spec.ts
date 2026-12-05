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
  const downloadReady = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Print layout', exact: true }).click();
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
