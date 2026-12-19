import { readFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';

test('prints black and white without changing worksheet styles or the formula', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-black-white-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet print settings imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Report', exact: true })).toBeVisible();

  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const monochrome = dialog.getByRole('checkbox', { name: 'Black and white' });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const print = async (color: boolean) => {
    const filename = color ? 'color' : 'black-and-white';
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const path = info.outputPath(`${filename}.html`);
    await (await download).saveAs(path);
    const output = await page.context().newPage();
    await output.goto(pathToFileURL(path).href);
    await expect(output.locator('.page')).toHaveCount(1);
    const heading = output.locator('[data-cell="A1"]');
    const total = output.locator('[data-cell="B1"]');
    await expect(heading).toHaveText('Subtotal');
    await expect(total).toHaveText('30');
    await expect(heading).toHaveCSS('font-weight', '700');
    await expect(total).toHaveCSS('font-style', 'italic');
    await expect(heading).toHaveCSS('color', color ? 'rgb(255, 255, 255)' : 'rgb(0, 0, 0)');
    await expect(heading).toHaveCSS(
      'background-color',
      color ? 'rgb(153, 0, 0)' : 'rgba(0, 0, 0, 0)',
    );
    await expect(heading).toHaveCSS(
      'border-top-color',
      color ? 'rgb(0, 102, 204)' : 'rgb(0, 0, 0)',
    );
    await expect(total).toHaveCSS('color', color ? 'rgb(0, 51, 153)' : 'rgb(0, 0, 0)');
    await expect(total).toHaveCSS(
      'background-color',
      color ? 'rgb(255, 204, 0)' : 'rgba(0, 0, 0, 0)',
    );
    if (browserName === 'chromium')
      await output.pdf({
        path: info.outputPath(`${filename}.pdf`),
        preferCSSPageSize: true,
        printBackground: true,
      });
    await output.close();
  };

  await open();
  await expect(monochrome).toBeChecked();
  await print(false);
  await open();
  await monochrome.uncheck();
  await print(true);
  await open();
  await expect(monochrome).toBeChecked();
  await monochrome.uncheck();
  await dialog.getByRole('button', { name: 'Save settings' }).click();
  await expect(dialog).toBeHidden();

  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.undo();
    const undone = book.getSheets()[0].getPrintSettings()?.blackAndWhite;
    await book.redo();
    await app.open(book.id);
    const [report, notes] = app.getWorkbook().getSheets();
    return {
      undone,
      reopened: report.getPrintSettings()?.blackAndWhite,
      notes: notes.getPrintSettings()?.blackAndWhite,
      formula: await report.range('B1').getFormulas(),
    };
  });
  expect(history).toEqual({
    undone: true,
    reopened: false,
    notes: false,
    formula: [['SUM(A2:A3)']],
  });
  await open();
  await expect(monochrome).not.toBeChecked();
  await monochrome.check();
  await dialog.getByRole('button', { name: 'Save settings' }).click();
  await expect(dialog).toBeHidden();

  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet print settings written to XLSX');
  const xlsxDownload = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await xlsxDownload).path());
  const { file } = fromSheetJSWithRules(XLSX.read(bytes, { bookFiles: true }));
  expect(file.sheets.map(({ printSettings }) => printSettings?.blackAndWhite)).toEqual([
    true,
    false,
  ]);
  await page.locator('#file').setInputFiles({
    name: 'black-and-white.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('black-and-white');
  await expect(review).toContainText('Worksheet print settings imported');
  await review.getByRole('button', { name: 'Close dialog' }).click();
  await open();
  await expect(monochrome).toBeChecked();
});
