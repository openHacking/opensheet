import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile, type ValidationEntry } from '@opensheetjs/core';
import { readForPoll } from './read-for-poll.js';

const a1 = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
const list = (
  id: string,
  values: Array<string | number | boolean>,
  range = a1,
): ValidationEntry => ({
  id,
  range,
  rule: { kind: 'list', values, allowBlank: true, policy: 'reject' },
});

async function setup(page: Page, rules: ValidationEntry[]) {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    async ({ file, rules }) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      await app.getWorkbook().getSheets()[0].setValidationRules(rules);
    },
    { file: JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Data' }] })), rules },
  );
}

test('dropdown keeps distinct scalar types and intersects overlapping list restrictions', async ({
  page,
}) => {
  await setup(page, [list('first', ['1', 1, false, 'FALSE']), list('second', ['1', 1, false])]);
  const control = page.getByRole('combobox', { name: 'Choose a value for A1' });
  await expect(control.getByRole('option')).toHaveText([
    'Choose value',
    '1 (string)',
    '1 (number)',
    'FALSE',
  ]);
  await control.selectOption({ label: '1 (string)' });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([['1']]);
  await expect(control).toHaveValue('0');
  await control.selectOption({ label: '1 (number)' });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[1]]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(control).toHaveValue('0');
  await page.evaluate(async () => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    await sheet.insertRows(0);
    app.selection.set({ ...sheet.range('A2').bounds, sheetId: sheet.id });
  });
  await expect(control).toBeHidden();
  const moved = page.getByRole('combobox', { name: 'Choose a value for A2' });
  await expect(moved).toHaveValue('0');
  await page.evaluate(() => window.opensheet.getWorkbook().setReadOnly(true));
  await expect(moved).toBeHidden();
});

test('boolean lists expose a keyboard-reachable checkbox and retain ordinary cell editing', async ({
  page,
}) => {
  await setup(page, [list('flags', [true, false])]);
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  const checkbox = page.getByRole('checkbox', { name: 'Toggle A1', exact: true });
  await expect(checkbox).toBeVisible();
  expect(await checkbox.evaluate((input: HTMLInputElement) => input.indeterminate)).toBe(true);
  await grid.press('Alt+ArrowDown');
  await expect(checkbox).toBeFocused();
  await checkbox.press('Space');
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[true]]);
  await expect(checkbox).toBeChecked();
  await expect(checkbox).toBeEnabled();
  await checkbox.press('Space');
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[false]]);
  await grid.press('Enter');
  await expect(page.getByRole('textbox', { name: 'Edit cell' })).toBeVisible();
  await expect(checkbox).toBeHidden();
  await page.getByRole('textbox', { name: 'Edit cell' }).press('Escape');
  await expect(checkbox).toBeVisible();
});

test('list selections respect other rules and wait for warning approval', async ({ page }) => {
  await setup(page, [
    list('labels', ['one', 'abcde']),
    {
      id: 'length',
      range: a1,
      rule: { kind: 'textLength', operator: 'lt', first: 4, allowBlank: true, policy: 'warn' },
    },
  ]);
  const control = page.getByRole('combobox', { name: 'Choose a value for A1' });
  const review = page.getByRole('dialog', { name: 'Review validation warnings' });
  await control.selectOption({ label: 'abcde' });
  await expect(review.getByText('Data!A1 · length')).toBeVisible();
  expect(await readForPoll(page, 'A1')).toEqual([[null]]);
  await review.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(control).toHaveValue('');
  await expect(control).toBeEnabled();
  await control.selectOption({ label: 'abcde' });
  await review.getByRole('button', { name: 'Save anyway' }).click();
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([['abcde']]);
});

test('a revision change cannot retarget a focused list choice', async ({ page }) => {
  await setup(page, [list('choices', ['Original', 'Other'])]);
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  const control = page.getByRole('combobox', { name: 'Choose a value for A1' });
  await expect(control).toBeVisible();
  await grid.press('Alt+ArrowDown');
  await expect(control).toBeFocused();
  await page.evaluate(
    (rules) => window.opensheet.getWorkbook().getSheets()[0].setValidationRules(rules),
    [list('choices', ['Replacement'])],
  );
  await expect(control.getByRole('option')).toHaveText(['Choose value', 'Replacement']);
  await control.selectOption({ label: 'Replacement' });
  await expect(page.locator('#notice')).toContainText('Selection or workbook changed');
  expect(await readForPoll(page, 'A1')).toEqual([[null]]);
  await grid.press('Alt+ArrowDown');
  await control.selectOption({ label: 'Replacement' });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([['Replacement']]);
});
