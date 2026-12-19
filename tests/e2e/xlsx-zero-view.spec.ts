import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';

test('hides only numeric zero values in the worksheet grid and retains them in XLSX', async ({
  page,
  browserName,
}, info) => {
  await page.addInitScript(() => {
    const context = CanvasRenderingContext2D.prototype;
    const fillRect = context.fillRect;
    context.fillRect = function (x, y, width, height) {
      if (
        this.canvas.classList.contains('os-canvas') &&
        x === 0 &&
        y === 0 &&
        Math.round(width * devicePixelRatio) === this.canvas.width &&
        Math.round(height * devicePixelRatio) === this.canvas.height
      )
        this.canvas.dataset.zeroCount = '0';
      fillRect.call(this, x, y, width, height);
    };
    const fillText = context.fillText;
    context.fillText = function (text, x, y, maxWidth?) {
      if (text === '0' && this.canvas.classList.contains('os-canvas'))
        this.canvas.dataset.zeroCount = String(Number(this.canvas.dataset.zeroCount) + 1);
      fillText.call(this, text, x, y, maxWidth);
    };
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-worksheet-zero-view-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet zero-value visibility imported');
  const approve = review.getByRole('button', { name: 'Import converted workbook' });
  if (await approve.isVisible()) await approve.click();
  else await review.press('Escape');
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');

  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const canvas = page.locator('.os-canvas');
  const active = page.getByRole('gridcell');
  const select = (address: string, name = 'Summary') =>
    page.evaluate(
      async ({ address, name }) => {
        const app = window.opensheet;
        const sheet = app.getWorkbook().getSheetByName(name)!;
        app.selection.set({ ...sheet.range(address).bounds, sheetId: sheet.id });
        await app.getGrid()!.ready();
      },
      { address, name },
    );
  const menu = async (name: string) => {
    await tabs.getByRole('button', { name: 'Options for Summary' }).click();
    await page.getByRole('menuitem', { name, exact: true }).click();
  };
  await tabs.getByRole('tab', { name: 'Summary' }).click();
  for (const [cell, display] of [
    ['B2', ''],
    ['B3', ''],
    ['C2', ' 0'],
    ['C3', ' 0'],
    ['A4', ' FALSE'],
  ]) {
    await select(cell);
    await expect(active).toHaveText(cell + ':' + display);
  }

  await select('B2');
  await expect(canvas).toHaveAttribute('data-zero-count', '2');
  if (browserName === 'chromium') await canvas.screenshot({ path: info.outputPath('hidden.png') });
  await menu('Show zero values');
  await expect(active).toHaveText('B2: 0');
  await expect(canvas).toHaveAttribute('data-zero-count', '4');
  if (browserName === 'chromium') await canvas.screenshot({ path: info.outputPath('visible.png') });
  await menu('Hide zero values');
  await expect(canvas).toHaveAttribute('data-zero-count', '2');

  await select('B3');
  await menu('Show formulas');
  await expect(active).toHaveText('B3: =1-1');
  await menu('Show formula results');
  await expect(active).toHaveText('B3:');

  await tabs.getByRole('tab', { name: 'Rates' }).click();
  await select('B2', 'Rates');
  await expect(active).toHaveText('B2: 0');
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  await tabs.getByRole('tab', { name: 'Summary' }).click();
  await select('B2');
  await expect(active).toHaveText('B2:');
  await expect(canvas).toHaveAttribute('data-zero-count', '2');

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet zero-value visibility written to XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await download).saveAs(path);
  const output = XLSX.read(readFileSync(path), { bookFiles: true });
  const { file } = fromSheetJSWithRules(output);
  expect(file.sheets[0]).toMatchObject({
    showZeros: false,
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
  });
  expect(file.sheets[1].showZeros).toBeUndefined();
  expect(output.Sheets.Summary.B2).toMatchObject({ t: 'n', v: 0 });
  expect(output.Sheets.Summary.B3).toMatchObject({ f: '1-1' });
  expect(output.Sheets.Summary.C2).toMatchObject({ t: 's', v: '0' });
  expect(output.Sheets.Summary.C3).toMatchObject({ t: 'n', v: 0.4 });
});
