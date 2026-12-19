import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';

test('edits worksheet tab colors and keeps them with their sheets through XLSX', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-sheet-tab-color-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet tab color imported as a fixed RGB color');
  await compatibility.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('source');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const dispatch = tabs.getByRole('tab', { name: 'Dispatch', exact: true });
  const stock = tabs.getByRole('tab', { name: 'Stock', exact: true });
  const color = (r: number, g: number, b: number) => new RegExp(`rgb\\(${r}, ${g}, ${b}\\)`);
  await expect(dispatch).toHaveCSS('box-shadow', color(125, 46, 104));
  await expect(stock).toHaveCSS('box-shadow', color(123, 161, 206));
  await expect(tabs.getByRole('tab', { name: 'Reference' })).toHaveCSS('box-shadow', 'none');

  const openColor = async () => {
    await tabs.getByRole('button', { name: 'Options for Dispatch', exact: true }).click();
    await page.getByRole('menuitem', { name: 'Tab color…' }).click();
  };
  const dialog = page.getByRole('dialog', { name: 'Tab color — Dispatch' });
  await openColor();
  const field = dialog.getByRole('textbox', { name: 'Tab color' });
  await expect(field).toBeFocused();
  await expect(field).toHaveValue('#7d2e68');
  await field.fill('#105b98');
  await dialog.getByRole('button', { name: 'Save' }).click();
  await expect(dialog).toBeHidden();
  await expect(dispatch).toHaveCSS('box-shadow', color(16, 91, 152));
  await openColor();
  await dialog.getByRole('button', { name: 'Remove color' }).click();
  await expect(dispatch).toHaveCSS('box-shadow', 'none');
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const restored = book.getSheetByName('Dispatch')!.getTabColor();
      await book.redo();
      const removed = book.getSheetByName('Dispatch')!.getTabColor();
      await book.undo();
      const id = book.getSheetByName('Dispatch')!.id;
      await book.renameSheet(id, 'Fulfillment');
      await book.moveSheet(id, 2);
      await app.open(book.id);
      return [
        restored,
        removed,
        await app.getWorkbook().getSheetByName('Stock')!.range('B1').getValues(),
      ];
    }),
  ).toEqual(['#105b98', undefined, [[20]]]);
  await expect(tabs.getByRole('tab')).toHaveText(['Stock', 'Reference', 'Fulfillment']);
  await expect(tabs.getByRole('tab', { name: 'Fulfillment' })).toHaveCSS(
    'box-shadow',
    color(16, 91, 152),
  );
  if (browserName === 'chromium') await tabs.screenshot({ path: info.outputPath('tabs.png') });

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet tab color written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('edited.xlsx');
  await (await download).saveAs(path);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(path), { bookFiles: true }));
  expect(file.sheets.map(({ name, tabColor }) => [name, tabColor])).toEqual([
    ['Stock', '#7ba1ce'],
    ['Reference', undefined],
    ['Fulfillment', '#105b98'],
  ]);
  expect(file.sheets[2].printSettings?.scale).toBe('fit-page');
});
