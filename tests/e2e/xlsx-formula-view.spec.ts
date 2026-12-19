import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';

test('switches worksheet formula view while keeping calculated values and XLSX settings', async ({
  page,
  browserName,
}, info) => {
  await page.addInitScript(() => {
    const fill = CanvasRenderingContext2D.prototype.fillText;
    CanvasRenderingContext2D.prototype.fillText = function (
      this: CanvasRenderingContext2D,
      text,
      x,
      y,
      maxWidth?,
    ) {
      if (text === '=Rates!A1+2' || text === '1286') this.canvas.dataset.formulaViewText = text;
      fill.call(this, text, x, y, maxWidth);
    };
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-worksheet-formula-view-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet formula view imported');
  const approve = review.getByRole('button', { name: 'Import converted workbook' });
  if (await approve.isVisible()) await approve.click();
  else await review.press('Escape');
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const selectFormula = async () => {
    await tabs.getByRole('tab', { name: 'Summary' }).click();
    await page.evaluate(async () => {
      const app = window.opensheet;
      const sheet = app.getWorkbook().getSheetByName('Summary')!;
      app.selection.set({ ...sheet.range('B2').bounds, sheetId: sheet.id });
      await app.getGrid()!.ready();
    });
  };
  const canvas = page.locator('.os-canvas');
  const activeCell = page.getByRole('gridcell');
  await selectFormula();
  await expect(activeCell).toHaveText('B2: =Rates!A1+2');
  await expect(canvas).toHaveAttribute('data-formula-view-text', '=Rates!A1+2');
  if (browserName === 'chromium')
    await canvas.screenshot({ path: info.outputPath('formulas.png') });

  await tabs.getByRole('button', { name: 'Options for Summary' }).click();
  await page.getByRole('menuitem', { name: 'Show formula results' }).click();
  await expect(activeCell).toHaveText('B2: 1286');
  await expect(canvas).toHaveAttribute('data-formula-view-text', '1286');
  if (browserName === 'chromium') await canvas.screenshot({ path: info.outputPath('results.png') });
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const undone = book.getSheetByName('Summary')!.getFormulasVisible();
      await book.redo();
      const redone = book.getSheetByName('Summary')!.getFormulasVisible();
      return [undone, redone, await book.getSheetByName('Summary')!.range('B2').getValues()];
    }),
  ).toEqual([true, false, [[1286]]]);
  await tabs.getByRole('button', { name: 'Options for Summary' }).click();
  await page.getByRole('menuitem', { name: 'Show formulas' }).click();
  await expect(activeCell).toHaveText('B2: =Rates!A1+2');
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  await selectFormula();
  await expect(activeCell).toHaveText('B2: =Rates!A1+2');

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet formula view written to XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await download).saveAs(path);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(path), { bookFiles: true }));
  expect(file.sheets[0]).toMatchObject({
    showFormulas: true,
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
  });
  expect(file.sheets[1].showFormulas).toBeUndefined();
});
