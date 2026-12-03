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

test('moves tabs across hidden sheets while preserving focus, formulas and history', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    const file = createWorkbookFile({
      sheets: [{ name: 'Report' }, { name: 'Hidden' }, { name: 'Rates' }, { name: 'Notes' }],
    });
    file.sheets[1].hidden = true;
    await app.loadJSON(file);
    const [report, , rates] = app.getWorkbook().getSheets();
    await rates.range('A1').setValues([[17]]);
    await report.range('C3').setFormulas([['Rates!A1*2']]);
    app.selection.set({ ...report.range('C3').bounds, sheetId: report.id });
    return { id: app.getWorkbook().id, selected: app.selection.get() };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const labels = tabs.getByRole('tab');
  const options = tabs.getByRole('button', { name: 'Options for Rates', exact: true });
  const left = page.getByRole('menuitem', { name: 'Move sheet left' });
  const right = page.getByRole('menuitem', { name: 'Move sheet right' });
  await expect(labels).toHaveText(['Report', 'Rates', 'Notes']);
  await options.click();
  await page.keyboard.press('ArrowDown');
  await expect(left).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(labels).toHaveText(['Rates', 'Report', 'Notes']);
  await expect(options).toBeFocused();
  const state = () =>
    page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const report = book.getSheetByName('Report')!;
      return {
        order: book.getSheets().map(({ name }) => name),
        value: await report.range('C3').getValues(),
        selected: app.selection.get(),
      };
    });
  expect(await state()).toEqual({
    order: ['Rates', 'Report', 'Hidden', 'Notes'],
    value: [[34]],
    selected: fixture.selected,
  });

  await options.press('Enter');
  await expect(left).toBeDisabled();
  await right.click();
  await expect(labels).toHaveText(['Report', 'Rates', 'Notes']);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(labels).toHaveText(['Rates', 'Report', 'Notes']);
  await page.evaluate(() => window.opensheet.getWorkbook().redo());
  await expect(labels).toHaveText(['Report', 'Rates', 'Notes']);
  await page.evaluate(async (id) => {
    const app = window.opensheet;
    await app.open(id);
  }, fixture.id);
  await expect(labels).toHaveText(['Report', 'Rates', 'Notes']);
  expect(await state()).toMatchObject({
    order: ['Report', 'Rates', 'Hidden', 'Notes'],
    value: [[34]],
  });

  await options.click();
  await expect(right).toBeEnabled();
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    return book.moveSheet(book.getSheetByName('Notes')!.id, 0);
  });
  await expect(labels).toHaveText(['Notes', 'Report', 'Rates']);
  await right.click();
  await expect(page.locator('#notice')).toContainText('Selection or workbook changed');
  expect((await state()).order).toEqual(['Notes', 'Report', 'Rates', 'Hidden']);
});
