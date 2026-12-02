import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { toolbarTool } from './workbook-tools.js';

async function setup(page: Page, hideRates = false) {
  const file = createWorkbookFile({ sheets: [{ name: 'Orders' }, { name: 'Rates' }] });
  file.sheets[1].hidden = hideRates;
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async (source) => {
    const app = window.opensheet;
    await app.load(JSON.parse(source));
    const [orders, rates] = app.getWorkbook().getSheets();
    await orders.range('A1:A2').setValues([[3], [4]]);
    await rates.range('A1').setValues([[12]]);
    app.selection.set({ ...orders.range('A1:A2').bounds, sheetId: orders.id });
  }, JSON.stringify(file));
}

async function openNames(page: Page) {
  await (await toolbarTool(page, 'Named ranges')).click();
  const dialog = page.getByRole('dialog', { name: 'Named ranges', exact: true });
  await expect(dialog.getByRole('combobox', { name: 'Named range', exact: true })).toBeVisible();
  return dialog;
}

test('creates scoped names, navigates across sheets, and edits formula references', async ({
  page,
}) => {
  await setup(page);
  let dialog = await openNames(page);
  await expect(dialog.getByLabel('Target range')).toHaveText('Orders!A1:A2');
  await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('Units');
  await dialog.getByRole('button', { name: 'Create name' }).click();
  await expect(dialog).toBeHidden();

  await page.evaluate(() => {
    const app = window.opensheet;
    const rates = app.getWorkbook().getSheets()[1];
    app.selection.set({ ...rates.range('A1').bounds, sheetId: rates.id });
  });
  dialog = await openNames(page);
  await dialog.getByRole('combobox', { name: 'Named range', exact: true }).selectOption('');
  await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('Units');
  await dialog
    .getByRole('combobox', { name: 'Scope', exact: true })
    .selectOption({ label: 'Rates' });
  await dialog.getByRole('button', { name: 'Create name' }).click();
  await expect(dialog).toBeHidden();

  const tracked = await page.evaluate(async () => {
    const [orders, rates] = window.opensheet.getWorkbook().getSheets();
    await orders.range('B1').setFormulas([['=SUM(Units)']]);
    await rates.range('B1').setFormulas([['=Units']]);
    return { orders: orders.id, rates: rates.id };
  });
  dialog = await openNames(page);
  await dialog
    .getByRole('combobox', { name: 'Named range', exact: true })
    .selectOption({ label: 'Units · Workbook' });
  await dialog.getByRole('button', { name: 'Go to range' }).click();
  await expect(dialog).toBeHidden();
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: tracked.orders,
    startRow: 0,
    endRow: 2,
    startColumn: 0,
    endColumn: 1,
  });

  dialog = await openNames(page);
  await dialog
    .getByRole('combobox', { name: 'Named range', exact: true })
    .selectOption({ label: 'Units · Rates' });
  await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('RateUnits');
  await dialog.getByRole('button', { name: 'Rename', exact: true }).click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const [orders, rates] = window.opensheet.getWorkbook().getSheets();
      return {
        total: await orders.range('B1').getValues(),
        rateFormula: await rates.range('B1').getFormulas(),
      };
    }),
  ).toEqual({ total: [[7]], rateFormula: [['RateUnits']] });

  dialog = await openNames(page);
  await dialog
    .getByRole('combobox', { name: 'Named range', exact: true })
    .selectOption({ label: 'RateUnits · Rates' });
  await dialog.getByRole('button', { name: 'Delete name' }).click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const rate = book.getSheets()[1].range('B1');
      const removed = await rate.getValues();
      await book.undo();
      return { removed, restored: await rate.getValues() };
    }),
  ).toEqual({ removed: [[{ error: '#REF!' }]], restored: [[12]] });

  await page.evaluate(() => window.opensheet.setMode('read'));
  dialog = await openNames(page);
  await expect(dialog.getByRole('button', { name: 'Go to range' })).toBeEnabled();
  await expect(dialog.getByRole('textbox', { name: 'Name', exact: true })).toBeHidden();
  await expect(dialog.getByRole('button', { name: 'Delete name' })).toBeHidden();
});

test('rejects creation from a stale selection revision', async ({ page }) => {
  await setup(page);
  const dialog = await openNames(page);
  await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('Units');
  await page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].insertRows(0));
  await dialog.getByRole('button', { name: 'Create name' }).click();
  await expect(dialog.getByRole('alert')).toHaveText(
    'Workbook changed. Reopen Named ranges to continue.',
  );
  expect(await page.evaluate(() => window.opensheet.getWorkbook().getNamedRanges())).toEqual([]);
});

test('keeps blocked targets visible and reports duplicate names in the narrow toolbar layout', async ({
  page,
}) => {
  await page.setViewportSize({ width: 480, height: 760 });
  await setup(page, true);
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [orders, rates] = book.getSheets();
    await book.setNamedRanges([
      { id: 'broken', name: 'Missing', scopeSheetId: null, target: null },
      {
        id: 'hidden',
        name: 'HiddenRange',
        scopeSheetId: null,
        target: { sheetId: rates.id, range: rates.range('A1').bounds },
      },
    ]);
    window.opensheet.selection.set({ ...orders.range('A1').bounds, sheetId: orders.id });
  });
  const dialog = await openNames(page);
  await expect(dialog.getByLabel('Target range')).toHaveText('#REF!');
  await expect(dialog.getByRole('button', { name: 'Go to range' })).toBeDisabled();
  const definitions = dialog.getByRole('combobox', { name: 'Named range', exact: true });
  await definitions.selectOption({ label: 'HiddenRange · Workbook' });
  await expect(dialog.getByLabel('Target range')).toHaveText('Rates!A1 (hidden)');
  await expect(dialog.getByRole('button', { name: 'Go to range' })).toBeDisabled();
  await definitions.selectOption('');
  await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('missing');
  await dialog.getByRole('button', { name: 'Create name' }).click();
  await expect(dialog.getByRole('alert')).toContainText('Duplicate named range');
  expect(
    await page.evaluate(async () => (await window.opensheet.getWorkbook().getNamedRanges()).length),
  ).toBe(2);
});
