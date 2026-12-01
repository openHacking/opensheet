import { expect, test } from '@playwright/test';

test('worksheet tabs support keyboard navigation, skip hidden sheets and retain focus on rebuild', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const hidden = await book.addSheet('Hidden sheet');
    const last = await book.addSheet('Last sheet');
    const file = await book.toJSON();
    file.sheets.find((sheet) => sheet.id === hidden.id)!.hidden = true;
    await app.loadJSON(file);
    return {
      revision: book.revision,
      first: book.getSheets()[0].id,
      last: last.id,
    };
  });
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const first = tabs.getByRole('tab', { name: 'Launch budget', exact: true });
  const notes = tabs.getByRole('tab', { name: 'Notes', exact: true });
  const last = tabs.getByRole('tab', { name: 'Last sheet', exact: true });
  await expect(tabs.getByRole('tab')).toHaveCount(3);
  await expect(first).toHaveAttribute('tabindex', '0');
  await expect(notes).toHaveAttribute('tabindex', '-1');
  await first.focus();
  await page.keyboard.press('ArrowLeft');
  await expect(last).toBeFocused();
  await expect(last).toHaveAttribute('aria-selected', 'true');
  await expect(first).toHaveAttribute('tabindex', '-1');
  await page.keyboard.press('ArrowRight');
  await expect(first).toBeFocused();
  await page.keyboard.press('ArrowRight');
  await expect(notes).toBeFocused();
  await page.keyboard.press('ArrowRight');
  await expect(last).toBeFocused();
  await page.keyboard.press('Home');
  await expect(first).toBeFocused();
  await page.keyboard.press('End');
  await expect(last).toBeFocused();
  await page.keyboard.press('Alt+ArrowLeft');
  await expect(last).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(fixture.revision);
  expect(await page.evaluate(() => window.opensheet.selection.get()?.sheetId)).toBe(fixture.last);

  const menu = tabs.getByRole('button', { name: 'Options for Last sheet', exact: true });
  await page.keyboard.press('Tab');
  await expect(menu).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menuitem', { name: 'Rename sheet…' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(menu).toBeFocused();
  await page.keyboard.press('Tab');
  const add = tabs.getByRole('button', { name: 'Add sheet', exact: true });
  await expect(add).toBeFocused();

  await last.focus();
  await page.evaluate(async (id) => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheetById(id)!
      .range('B2')
      .setValues([['Updated']]);
  }, fixture.first);
  await expect(last).toBeFocused();
  await last.dispatchEvent('keydown', { key: 'ArrowRight', isComposing: true });
  await expect(last).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.selection.get()?.sheetId)).toBe(fixture.last);
  await add.focus();
  await page.keyboard.press('Enter');
  await expect(tabs.getByRole('tab', { name: 'Sheet1', exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await expect(add).toBeFocused();
});

test('worksheet menu focus survives a commit, rename and deletion', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const budget = tabs.getByRole('tab', { name: 'Launch budget', exact: true });
  const notes = tabs.getByRole('tab', { name: 'Notes', exact: true });
  const options = (name: string) =>
    tabs.getByRole('button', { name: `Options for ${name}`, exact: true });
  const menu = page.getByRole('menu', { name: 'Sheet tab actions' });
  const rename = menu.getByRole('menuitem', { name: 'Rename sheet…' });
  await budget.focus();
  await page.keyboard.press('ArrowRight');
  await expect(notes).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(options('Notes')).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(rename).toBeFocused();
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([['Edited']]);
  });
  await expect(options('Notes')).toHaveAttribute('aria-expanded', 'true');
  await page.keyboard.press('Escape');
  await expect(options('Notes')).toBeFocused();
  await expect(options('Notes')).toHaveAttribute('aria-expanded', 'false');

  await page.keyboard.press('Enter');
  await expect(rename).toBeFocused();
  page.once('dialog', (dialog) => dialog.accept('Renamed notes'));
  await page.keyboard.press('Enter');
  await expect(options('Renamed notes')).toBeFocused();

  await page.keyboard.press('Enter');
  await expect(rename).toBeFocused();
  await page.keyboard.press('End');
  await expect(menu.getByRole('menuitem', { name: 'Delete sheet…' })).toBeFocused();
  page.once('dialog', (dialog) => dialog.accept());
  await page.keyboard.press('Enter');
  await expect(options('Renamed notes')).toHaveCount(0);
  await expect(budget).toBeFocused();
  await expect(budget).toHaveAttribute('aria-selected', 'true');

  const temporary = await page.evaluate(async () => {
    const sheet = await window.opensheet.getWorkbook().addSheet('Temporary sheet');
    return sheet.id;
  });
  await options('Temporary sheet').click();
  await expect(rename).toBeFocused();
  await page.evaluate((id) => window.opensheet.getWorkbook().removeSheet(id), temporary);
  await expect(menu).toBeHidden();
  await expect(budget).toBeFocused();
});
