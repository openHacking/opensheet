import { expect, test } from '@playwright/test';

test('keyboard Find selects the query and returns focus to the current cell', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const revision = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('D3:D4')
      .setValues([['keyboard match'], ['keyboard match']]);
    return book.revision;
  });
  const grid = page.getByRole('grid', { exact: true });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const address = page.getByRole('textbox', { name: 'Cell address', exact: true });
  await find.fill('keyboard match');
  await page.getByLabel('Read only', { exact: true }).check();
  await grid.focus();
  await page.keyboard.press('Control+f');
  await expect(find).toBeFocused();
  await expect(find).toBeInViewport();
  expect(
    await find.evaluate((input: HTMLInputElement) => [input.selectionStart, input.selectionEnd]),
  ).toEqual([0, 14]);
  expect(
    await find.evaluate((input) =>
      input.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'Enter',
          ctrlKey: true,
          bubbles: true,
          cancelable: true,
        }),
      ),
    ),
  ).toBe(true);
  await find.press('Enter');
  await expect(address).toHaveValue('D3');
  await find.press('Enter');
  await expect(address).toHaveValue('D4');
  await find.press('Shift+Enter');
  await expect(address).toHaveValue('D3');
  await find.press('Escape');
  await expect(grid).toBeFocused();
  await expect(address).toHaveValue('D3');
  await page.keyboard.press('Meta+f');
  await expect(find).toBeFocused();
  await expect(find).toHaveValue('keyboard match');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
});

test('keyboard Find leaves modified and composing keys with the workbook editors', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(() => {
    const app = window.opensheet;
    return { selection: app.selection.get(), revision: app.getWorkbook().revision };
  });
  const grid = page.getByRole('grid', { exact: true });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  const editor = page.getByRole('textbox', { name: 'Edit cell', exact: true });
  await grid.focus();
  const preventDefault = await grid.evaluate((element) =>
    [
      { key: 'F', ctrlKey: true, shiftKey: true },
      { key: 'f', ctrlKey: true, altKey: true },
      { key: 'f', ctrlKey: true, metaKey: true },
      { key: 'f', ctrlKey: true, isComposing: true },
    ].map((key) => {
      const event = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...key });
      element.dispatchEvent(event);
      return event.defaultPrevented;
    }),
  );
  expect(preventDefault).toEqual([false, false, false, false]);
  await expect(grid).toBeFocused();
  await page.keyboard.press('F2');
  await expect(editor).toBeFocused();
  await editor.fill('cell draft');
  await editor.press('Control+f');
  await expect(editor).toBeFocused();
  await expect(editor).toHaveValue('cell draft');
  await editor.press('Escape');

  const originalFormula = await formula.inputValue();
  await formula.fill('=SUM(');
  await formula.press('Alt+ArrowDown');
  const referenceDraft = await formula.inputValue();
  expect(referenceDraft).not.toBe('=SUM(');
  await formula.press('Control+f');
  await expect(formula).toBeFocused();
  await expect(formula).toHaveValue(referenceDraft);
  await formula.press('Escape');
  await expect(formula).toHaveValue(originalFormula);

  await grid.focus();
  await page.keyboard.press('Control+f');
  await expect(find).toBeFocused();
  await find.dispatchEvent('compositionstart');
  await find.press('Escape');
  await expect(find).toBeFocused();
  await find.dispatchEvent('compositionend');
  await find.press('Escape');
  await expect(grid).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(before.selection);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before.revision);
});
