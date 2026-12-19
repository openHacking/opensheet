import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';

test('saved worksheet zoom is independent of temporary zoom and survives native and XLSX round trips', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const zoom = page.getByLabel('Zoom', { exact: true });
  await zoom.selectOption('1.5');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-worksheet-zoom-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet zoom imported');
  const approve = review.getByRole('button', { name: 'Import converted workbook' });
  if (await approve.isVisible()) await approve.click();
  else await review.press('Escape');
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');
  await expect(zoom).toHaveValue('1.35');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const canvas = page.locator('.os-canvas');
  const active = page.getByRole('gridcell');
  if (browserName === 'chromium')
    await canvas.screenshot({ path: info.outputPath('135-percent.png') });

  await tabs.getByRole('tab', { name: 'Rates' }).click();
  await expect(zoom).toHaveValue('1');
  await tabs.getByRole('tab', { name: 'Scratch' }).click();
  await expect(zoom).toHaveValue('1.5');
  await tabs.getByRole('tab', { name: 'Summary' }).click();
  await expect(zoom).toHaveValue('1.35');

  await zoom.selectOption('2');
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheetByName('Scratch')!
      .range('A2')
      .setValues([[2]]),
  );
  await expect(zoom).toHaveValue('2');
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheetByName('Summary')!.getViewZoom(),
    ),
  ).toBe(135);

  const edit = async () => {
    await tabs.getByRole('button', { name: 'Options for Summary' }).click();
    await page.getByRole('menuitem', { name: 'Worksheet zoom…' }).click();
  };
  const settings = page.getByRole('dialog', { name: 'Worksheet zoom — Summary' });
  await edit();
  await settings.getByRole('spinbutton', { name: 'Zoom (%)' }).fill('160');
  await settings.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(settings).toBeHidden();
  await expect(zoom).toHaveValue('1.6');

  const position = (x: number, y: number) =>
    canvas.boundingBox().then((rect) => ({
      x: rect!.x + x,
      y: rect!.y + y,
    }));
  const click = async (x: number, y: number) => {
    const p = await position(x, y);
    await page.mouse.click(p.x, p.y);
  };
  await click(178, 43);
  await expect(active).toHaveText('A1: 10');
  await click(215, 64);
  await expect(active).toHaveText('B2: 30');
  if (browserName === 'chromium')
    await canvas.screenshot({ path: info.outputPath('160-percent.png') });

  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(zoom).toHaveValue('1.35');
  await page.evaluate(() => window.opensheet.getWorkbook().redo());
  await expect(zoom).toHaveValue('1.6');
  await edit();
  await settings.getByRole('button', { name: 'Clear saved zoom' }).click();
  await expect(settings).toBeHidden();
  await expect(zoom).toHaveValue('2');
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.undo();
    await app.open(book.id);
  });
  await expect(zoom).toHaveValue('1.6');

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet zoom written to XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await download).saveAs(path);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(path), { bookFiles: true }));
  expect(file.sheets.map((sheet) => sheet.zoomScale)).toEqual([160, 100, undefined]);
  expect(file.sheets[0]).toMatchObject({
    showRowColHeaders: false,
    freeze: { rows: 1, columns: 1 },
    printSettings: { appearance: { headings: true } },
  });
});
