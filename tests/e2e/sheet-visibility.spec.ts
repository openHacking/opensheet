import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test.beforeEach(async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const file = createWorkbookFile({
    sheets: [{ name: 'Report' }, { name: 'Hidden notes' }, { name: 'Rates' }],
  });
  file.sheets[1].hidden = true;
  await page.evaluate(async (json) => {
    const app = window.opensheet;
    await app.loadJSON(JSON.parse(json));
    const [report, , rates] = app.getWorkbook().getSheets();
    await rates.range('A1').setValues([[17]]);
    await report.range('B2').setFormulas([['Rates!A1*2']]);
    await app.getGrid()!.ready();
  }, JSON.stringify(file));
});

test('hides the active sheet and restores a selected hidden sheet by keyboard', async ({
  page,
}) => {
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const report = tabs.getByRole('tab', { name: 'Report', exact: true });
  const rates = tabs.getByRole('tab', { name: 'Rates', exact: true });
  const reportOptions = tabs.getByRole('button', { name: 'Options for Report' });
  const hide = page.getByRole('menuitem', { name: 'Hide sheet', exact: true });
  const show = page.getByRole('menuitem', { name: 'Show hidden sheet', exact: true });
  await expect(tabs.getByRole('tab')).toHaveText(['Report', 'Rates']);
  await rates.click();
  await tabs.getByRole('button', { name: 'Options for Rates' }).press('Enter');
  await hide.press('Enter');
  await expect(tabs.getByRole('tab')).toHaveText(['Report']);
  await expect(report).toHaveAttribute('aria-selected', 'true');
  await expect(report).toBeFocused();
  const formula = () =>
    page.evaluate(() =>
      window.opensheet.getWorkbook().getSheetByName('Report')!.range('B2').getValues(),
    );
  expect(await formula()).toEqual([[34]]);

  await reportOptions.press('Enter');
  await expect(hide).toBeDisabled();
  await expect(show).toBeEnabled();
  await page.keyboard.press('Escape');
  await page.getByLabel('Read only', { exact: true }).check();
  await reportOptions.press('Enter');
  await expect(show).toBeDisabled();
  await page.keyboard.press('Escape');
  await page.getByLabel('Read only', { exact: true }).uncheck();

  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(rates).toBeVisible();
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await app.open(book.id);
  });
  await expect(tabs.getByRole('tab')).toHaveText(['Report']);
  await reportOptions.press('Enter');
  await show.press('ArrowRight');
  await expect(
    page.getByRole('menuitem', { name: 'Show Hidden notes', exact: true }),
  ).toBeFocused();
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheetByName('Report')!
      .range('A1')
      .setValues([['changed']]),
  );
  await page.getByRole('menuitem', { name: 'Show Rates', exact: true }).click();
  await expect(page.locator('#notice')).toContainText('Selection or workbook changed');
  await expect(rates).toHaveCount(0);

  await reportOptions.press('Enter');
  await show.press('ArrowRight');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await expect(tabs.getByRole('tab')).toHaveText(['Report', 'Rates']);
  await expect(report).toHaveAttribute('aria-selected', 'true');
  await expect(reportOptions).toBeFocused();
  expect(await formula()).toEqual([[34]]);
});

for (const editor of ['Edit cell', 'Formula bar']) {
  test(`recovers the ${editor} draft when another API caller hides the sheet`, async ({ page }) => {
    await page.getByRole('tab', { name: 'Rates', exact: true }).click();
    if (editor === 'Edit cell') await page.getByRole('grid').press('F2');
    const draft = page.getByRole(editor === 'Formula bar' ? 'combobox' : 'textbox', {
      name: editor,
      exact: true,
    });
    await draft.fill('=9*9');
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheetByName('Rates')!.setHidden(true),
    );
    await expect(page.getByRole('tab', { name: 'Report', exact: true })).toHaveAttribute(
      'aria-selected',
      'true',
    );
    await expect(
      page.getByRole('textbox', { name: 'Unconfirmed draft from Rates!A1' }),
    ).toHaveValue('=9*9');
    await expect(page.getByRole('grid')).toBeFocused();
    const value = await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheetByName('Rates')!.range('A1').getValues(),
    );
    expect(value).toEqual([[17]]);
  });
}
