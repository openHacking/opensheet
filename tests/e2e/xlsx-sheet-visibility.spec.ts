import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';

test('keeps very hidden XLSX tabs out of the show menu and preserves their formulas and visibility', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-worksheet-visibility-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Very hidden worksheet imported');
  const approve = review.getByRole('button', { name: 'Import converted workbook' });
  if (await approve.isVisible()) await approve.click();
  else await review.press('Escape');
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');

  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const report = tabs.getByRole('tab', { name: 'Report' });
  const options = tabs.getByRole('button', { name: 'Options for Report' });
  const show = page.getByRole('menuitem', { name: 'Show hidden sheet', exact: true });
  await expect(tabs.getByRole('tab')).toHaveText(['Report']);
  await expect(report).toHaveAttribute('aria-selected', 'true');
  await options.press('Enter');
  await show.press('ArrowRight');
  await expect(page.getByRole('menuitem', { name: 'Show Notes', exact: true })).toBeFocused();
  await expect(page.getByRole('menuitem', { name: 'Show Rates', exact: true })).toHaveCount(0);
  if (browserName === 'chromium')
    await page.screenshot({ path: info.outputPath('unhide-menu.png') });
  await page.keyboard.press('Enter');
  await expect(tabs.getByRole('tab')).toHaveText(['Report', 'Notes']);

  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const rates = book.getSheetByName('Rates')!;
    await rates.setHidden(true);
    const downgraded = rates.getVisibility();
    await book.undo();
    const undone = rates.getVisibility();
    await book.redo();
    const redone = rates.getVisibility();
    await rates.setHidden('veryHidden');
    await book.getSheetByName('Notes')!.setHidden(true);
    await app.open(book.id);
    const reopened = app.getWorkbook();
    return {
      downgraded,
      undone,
      redone,
      rates: reopened.getSheetByName('Rates')!.getVisibility(),
      result: await reopened.getSheetByName('Report')!.range('B2').getValues(),
    };
  });
  expect(history).toEqual({
    downgraded: 'hidden',
    undone: 'veryHidden',
    redone: 'hidden',
    rates: 'veryHidden',
    result: [[34]],
  });
  await expect(tabs.getByRole('tab')).toHaveText(['Report']);
  await options.press('Enter');
  await show.press('ArrowRight');
  await expect(page.getByRole('menuitem', { name: 'Show Notes', exact: true })).toBeFocused();
  await expect(page.getByRole('menuitem', { name: 'Show Rates', exact: true })).toHaveCount(0);
  await page.keyboard.press('Escape');
  await page.keyboard.press('Escape');

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Very hidden worksheet retained in XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await download).saveAs(path);
  const output = XLSX.read(readFileSync(path), { sheetStubs: true });
  expect(output.SheetNames).toEqual(['Rates', 'Report', 'Notes']);
  expect(output.Workbook!.Sheets!.map((sheet) => sheet.Hidden)).toEqual([2, 0, 1]);
  expect(output.Sheets.Report.B2.f).toBe('Rates!A1*2');
});
