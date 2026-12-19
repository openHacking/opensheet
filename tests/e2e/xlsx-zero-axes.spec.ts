import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';

const source = 'benchmarks/xlsx-zero-axes-2026-12-20/source.xlsx';

function readVisibility(page: Page) {
  return page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const [{ id }] = book.getSheets();
    const sheet = book.sheetData(id);
    return {
      rows: [1, 2, 3, 119].map((row) => sheet.rows[sheet.rowOrder[row]] ?? null),
      columns: [1, 11].map((column) => sheet.columns[sheet.columnOrder[column]] ?? null),
      excluded: book.filteredRows(id),
    };
  });
}

async function importWorkbook(page: Page, path: string) {
  await page.locator('#file').setInputFiles({
    name: 'dimensions.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync(path),
  });
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(report).toContainText('Worksheet filter imported');
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Dimensions', exact: true })).toBeVisible();
}

async function checkNavigation(page: Page) {
  const address = page.getByRole('textbox', { name: 'Cell address', exact: true });
  await address.fill('A1');
  await address.press('Enter');
  const grid = page.getByRole('grid', { exact: true });
  await grid.press('ArrowDown');
  await expect(address).toHaveValue('A5');
  await grid.press('ArrowRight');
  await expect(address).toHaveValue('C5');
}

test('preserves zero-dimension axis visibility when downloading and reopening XLSX', async ({
  page,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await importWorkbook(page, source);
  await expect
    .poll(() => readVisibility(page))
    .toEqual({
      rows: [{ size: 0 }, null, { size: 30, hidden: true }, { size: 0 }],
      columns: [{ size: 0 }, { size: 0 }],
      excluded: [1, 2],
    });
  await checkNavigation(page);

  await page.locator('#export-xlsx').click();
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(report).toContainText('Rows with zero height are exported as hidden rows');
  await expect(report).toContainText('Columns with zero width are exported as hidden columns');
  await expect(report).toContainText('Worksheet filter written with hidden row flags');
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const exported = info.outputPath('zero-axes.xlsx');
  await (await download).saveAs(exported);

  await importWorkbook(page, exported);
  await expect
    .poll(() => readVisibility(page))
    .toEqual({
      rows: [{ hidden: true }, { hidden: true }, { size: 30, hidden: true }, { hidden: true }],
      columns: [{ hidden: true }, { hidden: true }],
      excluded: [1, 2],
    });
  await checkNavigation(page);
});
