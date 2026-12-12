import { expect, test } from '@playwright/test';

test('switches directly to an offscreen worksheet from the keyboard in a narrow read-only editor', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 580 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const { names, last, revision } = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const names = Array.from({ length: 20 }, (_, index) => `Quarter ${index + 1} planning`);
    const file = createWorkbookFile({ sheets: names.map((name) => ({ name })) });
    file.sheets[1].hidden = true;
    const app = window.opensheet;
    await app.loadJSON(file);
    const book = app.getWorkbook();
    const last = book.getSheets().at(-1)!;
    await last.range('A1').setValues([['Approved']]);
    app.getGrid()!.setZoom(2);
    app.setMode('read');
    return { names, last: last.id, revision: book.revision };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);

  const trigger = page.getByRole('button', { name: 'Switch sheet', exact: true });
  const menu = page.getByRole('menu', { name: 'Switch sheet', exact: true });
  const items = menu.getByRole('menuitemradio');
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  const first = tabs.getByRole('tab', { name: names[0], exact: true });
  const target = tabs.getByRole('tab', { name: names.at(-1), exact: true });
  const isInside = () =>
    target.evaluate((tab) => {
      const bounds = tab.getBoundingClientRect();
      const strip = tab.closest('[role="tablist"]')!.getBoundingClientRect();
      return bounds.left >= strip.left - 1 && bounds.right <= strip.right + 1;
    });
  expect(await isInside()).toBe(false);
  await first.focus();
  await page.keyboard.press('Shift+Tab');
  await expect(trigger).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(items).toHaveText(names.filter((_, index) => index !== 1));
  await expect(items.first()).toBeFocused();
  await expect(items.first()).toHaveAttribute('aria-checked', 'true');
  await page.keyboard.press('End');
  await expect(items.last()).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(menu).toBeHidden();
  await expect(trigger).toBeFocused();
  await expect(target).toHaveAttribute('aria-selected', 'true');
  await expect.poll(isInside).toBe(true);
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      await app.getGrid()!.ready();
      const book = app.getWorkbook();
      const { sheetId, startRow, startColumn } = app.selection.get()!;
      return {
        sheetId,
        value: book.peekDisplay(sheetId, startRow, startColumn),
        revision: book.revision,
      };
    }),
  ).toEqual({ sheetId: last, value: 'Approved', revision });
  await trigger.press('Space');
  await expect(items.last()).toBeFocused();
  await expect(items.last()).toHaveAttribute('aria-checked', 'true');
  expect(
    await items.last().evaluate((item) => {
      const rect = item.getBoundingClientRect();
      const parent = item.parentElement!.getBoundingClientRect();
      return rect.top >= parent.top && rect.bottom <= parent.bottom + 1;
    }),
  ).toBe(true);
  await page.keyboard.press('Escape');
  await expect(trigger).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(target).toBeFocused();
  await trigger.click();
  await items.first().click();
  await expect(first).toHaveAttribute('aria-selected', 'true');
});

test('keeps the sheet switcher stable during edits and closes it when choices change', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const trigger = page.getByRole('button', { name: 'Switch sheet', exact: true });
  const menu = page.getByRole('menu', { name: 'Switch sheet', exact: true });
  const notes = menu.getByRole('menuitemradio', { name: 'Notes', exact: true });
  await trigger.click();
  await page.keyboard.press('ArrowDown');
  await expect(notes).toBeFocused();
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['Update']]),
  );
  await expect(notes).toBeFocused();
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    return book.renameSheet(book.getSheetByName('Notes')!.id, 'Updated notes');
  });
  await expect(menu).toBeHidden();
  await expect(trigger).toBeFocused();
  await trigger.press('Enter');
  await expect(menu.getByRole('menuitemradio', { name: 'Updated notes' })).toBeVisible();
  await page.evaluate(() =>
    window.opensheet.getWorkbook().getSheetByName('Updated notes')!.setHidden(true),
  );
  await expect(menu).toBeHidden();
  await expect(trigger).toBeHidden();
  await expect(page.getByRole('tab', { name: 'Launch budget', exact: true })).toBeFocused();
});

test('the sheet switcher leaves an active formula draft in place', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const formula = page.locator('.os-formula-input');
  const trigger = page.getByRole('button', { name: 'Switch sheet', exact: true });
  const menu = page.getByRole('menu', { name: 'Switch sheet', exact: true });
  const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
  await formula.fill('=1+');
  await trigger.click();
  await expect(menu).toBeHidden();
  await expect(formula).toBeFocused();
  await expect(formula).toHaveValue('=1+');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  await formula.press('Escape');
  await trigger.click();
  await expect(menu).toBeVisible();
});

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
