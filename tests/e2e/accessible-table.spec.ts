import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test('opens the table at the selected cell and pages by rows and columns', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 760 });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const [sheet] = app.getWorkbook().getSheets();
      await sheet.range('CC201').setValues([['Selected record']]);
      await sheet.range('CC251').setValues([['Next row page']]);
      await sheet.range('CW251').setValues([['Next column page']]);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('CC201').bounds });
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Records', rows: 300, columns: 110 }] })),
  );
  await page.getByRole('combobox', { name: 'Zoom', exact: true }).selectOption('2');
  const open = page.getByRole('button', { name: 'Table view', exact: true });
  await open.focus();
  await open.press('Enter');
  const dialog = page.getByRole('dialog', { name: 'Accessible table view' });
  await expect(dialog.getByRole('cell', { name: 'Selected record', exact: true })).toBeVisible();
  await expect(dialog.getByRole('rowheader', { name: '201', exact: true })).toHaveCount(1);
  await expect(dialog.getByRole('columnheader', { name: 'CC', exact: true })).toHaveCount(1);
  await expect(dialog.getByRole('table', { name: 'Records — CC201:CV250' })).toBeVisible();
  const scrollArea = dialog.getByRole('region', { name: 'Worksheet cells' });
  await scrollArea.focus();
  await expect(scrollArea).toBeFocused();
  expect(await scrollArea.evaluate((el) => el.scrollWidth > el.clientWidth)).toBe(true);
  const dialogBounds = (await dialog.boundingBox())!;
  expect(dialogBounds.x + dialogBounds.width).toBeLessThanOrEqual(390);

  const nextRows = dialog.getByRole('button', { name: 'Next rows' });
  await nextRows.focus();
  await nextRows.press('Enter');
  await expect(dialog.getByRole('cell', { name: 'Next row page', exact: true })).toBeVisible();
  await expect(nextRows).toHaveAttribute('aria-disabled', 'true');
  await expect(nextRows).toBeFocused();
  await nextRows.press('Enter');
  await expect(dialog.getByRole('rowheader', { name: '251', exact: true })).toHaveCount(1);

  const nextColumns = dialog.getByRole('button', { name: 'Next columns' });
  await nextColumns.focus();
  await nextColumns.press('Enter');
  await expect(dialog.getByRole('cell', { name: 'Next column page', exact: true })).toBeVisible();
  await expect(dialog.getByRole('columnheader', { name: 'CW', exact: true })).toHaveCount(1);
  await expect(dialog.getByRole('table', { name: 'Records — CW251' })).toBeVisible();
  await nextColumns.press('Escape');
  await expect(dialog).toBeHidden();
  await expect(open).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.selection.get())).toMatchObject({
    startRow: 200,
    startColumn: 80,
  });
});

test('cancels a closing table read and discards data after a workbook change', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([['Original record']]);
    const readCells = book.readCells.bind(book);
    book.readCells = async (id, range, options) => {
      if (options?.fields?.join() !== 'display') return readCells(id, range, options);
      book.readCells = readCells;
      const data = await readCells(id, range, { fields: ['display'] });
      const state = document.documentElement.dataset;
      options.signal?.addEventListener('abort', () => {
        state.tableRead = 'aborted';
      });
      await new Promise<void>((resolve) => {
        Object.assign(window, { releaseTableRead: resolve });
        state.tableRead = 'held';
      });
      state.tableReadFinished = 'true';
      return data;
    };
  });

  const open = page.getByRole('button', { name: 'Table view', exact: true });
  const dialog = page.getByRole('dialog', { name: 'Accessible table view' });
  await open.press('Enter');
  await expect(dialog.getByRole('status')).toHaveText('Loading cells…');
  await expect(page.locator('html')).toHaveAttribute('data-table-read', 'held');
  await dialog.getByRole('button', { name: 'Close dialog' }).press('Escape');
  await expect(dialog).toBeHidden();
  await expect(page.locator('html')).toHaveAttribute('data-table-read', 'aborted');

  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['Current record']]),
  );
  await open.press('Enter');
  await expect(dialog.getByRole('cell', { name: 'Current record', exact: true })).toBeVisible();
  await page.evaluate(() =>
    (window as unknown as { releaseTableRead: () => void }).releaseTableRead(),
  );
  await expect(page.locator('html')).toHaveAttribute('data-table-read-finished', 'true');
  await expect(dialog.getByRole('cell', { name: 'Current record', exact: true })).toBeVisible();
  await expect(dialog.getByRole('cell', { name: 'Original record', exact: true })).toHaveCount(0);

  await dialog.getByRole('region', { name: 'Worksheet cells' }).focus();
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['Edited record']]),
  );
  await expect(dialog.getByRole('table')).toBeHidden();
  await expect(dialog.getByRole('button', { name: 'Close dialog' })).toBeFocused();
  await expect(dialog.getByRole('status')).toHaveText(
    'Workbook changed. Reopen Table view to see the current sheet.',
  );
});
