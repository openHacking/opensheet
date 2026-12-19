import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';

test('screen headings move the grid origin and round-trip independently of print headings', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-worksheet-headings-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet row and column headings imported');
  const approve = review.getByRole('button', { name: 'Import converted workbook' });
  if (await approve.isVisible()) await approve.click();
  else await review.press('Escape');
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const canvas = page.locator('.os-canvas');
  const active = page.getByRole('gridcell');
  const editor = page.getByRole('textbox', { name: 'Edit cell' });
  const ready = () => page.evaluate(() => window.opensheet.getGrid()!.ready());
  const point = async (x: number, y: number) => {
    const rect = (await canvas.boundingBox())!;
    return { x: rect.x + x, y: rect.y + y };
  };
  const click = async (x: number, y: number) => {
    const position = await point(x, y);
    await page.mouse.click(position.x, position.y);
  };
  const measureEditor = async (left: number, top: number) => {
    await page.getByRole('grid').press('F2');
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue('10');
    const rect = (await editor.boundingBox())!;
    const origin = await point(left, top);
    expect(rect.x).toBeCloseTo(origin.x, 0);
    expect(rect.y).toBeCloseTo(origin.y, 0);
    await editor.press('Escape');
  };
  const toggle = async (visible: boolean) => {
    const name = visible ? 'Show row and column headings' : 'Hide row and column headings';
    await tabs.getByRole('button', { name: 'Options for Summary' }).click();
    await page.getByRole('menuitem', { name, exact: true }).click();
    await page.waitForFunction(
      (visible) =>
        window.opensheet.getWorkbook().getSheetByName('Summary')!.getHeadersVisible() === visible,
      visible,
    );
    await ready();
  };

  await click(12, 12);
  await expect(active).toHaveText('A1: 10');
  await measureEditor(0, 0);
  await click(270, 43);
  await expect(active).toHaveText('C2: 7');
  const handle = page.locator('.os-fill-handle');
  await expect(handle).toBeVisible();
  const bounds = (await handle.boundingBox())!;
  const destination = await point(440, 43);
  const beforeFill = await page.evaluate(() => window.opensheet.getWorkbook().revision);
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.mouse.down();
  await page.mouse.move(destination.x, destination.y, { steps: 6 });
  await page.mouse.up();
  const readFill = () =>
    page.evaluate(() =>
      window.opensheet.getWorkbook().getSheetByName('Summary')!.range('D2').getValues(),
    );
  await page.waitForFunction((rev) => window.opensheet.getWorkbook().revision > rev, beforeFill);
  expect(await readFill()).toEqual([[7]]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect(await readFill()).toEqual([[null]]);
  await click(135, 43);
  await expect(active).toHaveText('B2: 30');
  if (browserName === 'chromium') await canvas.screenshot({ path: info.outputPath('hidden.png') });
  await toggle(true);
  await click(60, 42);
  await expect(active).toHaveText('A1: 10');
  await measureEditor(48, 30);
  if (browserName === 'chromium') await canvas.screenshot({ path: info.outputPath('visible.png') });

  const states = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [summary, rates] = book.getSheets();
    await book.undo();
    const undone = summary.getHeadersVisible();
    await book.redo();
    return [undone, summary.getHeadersVisible(), rates.getHeadersVisible()];
  });
  expect(states).toEqual([false, true, true]);
  await toggle(false);
  await tabs.getByRole('tab', { name: 'Rates' }).click();
  await click(60, 42);
  await expect(active).toHaveText('A1: 3');
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  await tabs.getByRole('tab', { name: 'Summary' }).click();
  await ready();
  await page.locator('.os-scroll').evaluate((element) => {
    element.scrollLeft = 128;
    element.scrollTop = 30;
  });
  await ready();
  await click(12, 12);
  await expect(active).toHaveText('A1: 10');
  await click(135, 12);
  await expect(active).toHaveText('C1: Frozen row');
  await click(12, 43);
  await expect(active).toHaveText('A3: Frozen column');

  const downloaded = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet row and column headings written to XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await downloaded).saveAs(path);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(path), { bookFiles: true }));
  expect(file.sheets[0]).toMatchObject({
    showRowColHeaders: false,
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
    printSettings: { appearance: { headings: true } },
  });
  expect(file.sheets[1].showRowColHeaders).toBeUndefined();
});
