import { expect, test, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';

function paintedLines(page: Page) {
  return page.locator('.os-canvas').evaluate((element) => {
    const canvas = element as HTMLCanvasElement;
    const ctx = canvas.getContext('2d')!;
    const x = Math.round(60 * devicePixelRatio);
    const y = Math.round(30 * devicePixelRatio);
    const { data } = ctx.getImageData(
      x,
      y,
      Math.min(canvas.width - x, Math.round(490 * devicePixelRatio)),
      Math.min(canvas.height - y, Math.round(200 * devicePixelRatio)),
    );
    let grid = 0;
    let border = 0;
    for (let i = 0; i < data.length; i += 4) {
      if (data[i] === 233 && data[i + 1] === 238 && data[i + 2] === 235) grid++;
      if (data[i] === 195 && data[i + 1] === 76 && data[i + 2] === 76) border++;
    }
    return { grid: grid > 0, border: border > 0 };
  });
}

test('toggles worksheet gridlines while retaining explicit borders, frozen panes and print gridlines', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-worksheet-gridlines-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet gridline visibility imported');
  const approve = review.getByRole('button', { name: 'Import converted workbook' });
  if (await approve.isVisible()) await approve.click();
  else await review.press('Escape');
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const orders = tabs.getByRole('tab', { name: 'Orders' });
  await orders.click();
  await expect.poll(() => paintedLines(page)).toEqual({ grid: false, border: true });
  if (browserName === 'chromium')
    await page.locator('.os-canvas').screenshot({ path: info.outputPath('gridlines-hidden.png') });
  await tabs.getByRole('tab', { name: 'Rates' }).click();
  await expect.poll(() => paintedLines(page)).toEqual({ grid: true, border: false });
  await orders.click();
  await tabs.getByRole('button', { name: 'Options for Orders' }).click();
  await page.getByRole('menuitem', { name: 'Show gridlines' }).click();
  await expect.poll(() => paintedLines(page)).toEqual({ grid: true, border: true });
  if (browserName === 'chromium')
    await page.locator('.os-canvas').screenshot({ path: info.outputPath('gridlines-shown.png') });

  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const undone = book.getSheetByName('Orders')!.getGridLinesVisible();
      await book.redo();
      const redone = book.getSheetByName('Orders')!.getGridLinesVisible();
      return [undone, redone];
    }),
  ).toEqual([false, true]);
  await tabs.getByRole('button', { name: 'Options for Orders' }).click();
  await page.getByRole('menuitem', { name: 'Hide gridlines' }).click();
  await expect.poll(() => paintedLines(page)).toEqual({ grid: false, border: true });
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  await orders.click();
  await expect.poll(() => paintedLines(page)).toEqual({ grid: false, border: true });

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet gridline visibility written to XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await download).saveAs(path);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(path), { bookFiles: true }));
  expect(file.sheets[0]).toMatchObject({
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
    printSettings: { appearance: { gridLines: true } },
  });
});
