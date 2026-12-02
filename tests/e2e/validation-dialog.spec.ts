import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { toolbarTool } from './workbook-tools.js';

const file = (name: string) => JSON.stringify(createWorkbookFile({ sheets: [{ name }] }));

async function setup(page: Page) {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async (source) => {
    const app = window.opensheet;
    await app.load(JSON.parse(source));
    const sheet = app.getWorkbook().getSheets()[0];
    app.selection.set({ ...sheet.range('A1:A3').bounds, sheetId: sheet.id });
  }, file('Data'));
}

async function validation(page: Page) {
  await (await toolbarTool(page, 'Cell actions')).click();
  await page.getByRole('menuitem', { name: 'Data validation…', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Data validation' });
  await expect(dialog.getByLabel('Applies to')).toBeEnabled();
  return dialog;
}

const rules = (page: Page) =>
  page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].getValidationRules());

test('creates, edits and deletes a rule without replacing its identity or other rules', async ({
  page,
}) => {
  await setup(page);
  let dialog = await validation(page);
  await expect(dialog.getByLabel('Applies to')).toHaveValue('A1:A3');
  await expect(dialog.getByRole('spinbutton', { name: 'Upper bound' })).toBeHidden();
  await dialog.getByLabel('Applies to').fill('A2:A4');
  await dialog.getByLabel('Value', { exact: true }).fill('5');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  const [created] = await rules(page);
  expect(created).toMatchObject({
    range: { startRow: 1, endRow: 4, startColumn: 0, endColumn: 1 },
    rule: { kind: 'number', operator: 'gte', first: 5, policy: 'reject', allowBlank: true },
  });

  dialog = await validation(page);
  await expect(dialog.getByRole('combobox', { name: 'Rule', exact: true })).toHaveValue(created.id);
  await dialog.getByLabel('Value', { exact: true }).fill('2');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  expect(await rules(page)).toEqual([{ ...created, rule: { ...created.rule, first: 2 } }]);

  dialog = await validation(page);
  await dialog.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('');
  await dialog.getByLabel('Rule type').selectOption('textLength');
  await dialog.getByLabel('Applies to').fill('B1:B2');
  await dialog.getByLabel('Condition').selectOption('between');
  await dialog.getByLabel('Lower bound').fill('2');
  await dialog.getByLabel('Upper bound').fill('1');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog.getByRole('alert')).toHaveText(
    'Lower bound must not exceed the upper bound.',
  );
  await dialog.getByLabel('Upper bound').fill('4');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  const beforeDelete = await rules(page);
  expect(beforeDelete[1]).toMatchObject({
    rule: { kind: 'textLength', operator: 'between', first: 2, second: 4 },
  });
  dialog = await validation(page);
  await dialog.getByRole('button', { name: 'Delete rule' }).click();
  await expect(dialog).toBeHidden();
  expect(await rules(page)).toEqual([beforeDelete[1]]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect(await rules(page)).toEqual(beforeDelete);
  const id = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.evaluate(
    (replacement) => window.opensheet.load(JSON.parse(replacement)),
    file('Other'),
  );
  await page.evaluate((id) => window.opensheet.open(id), id);
  expect(await rules(page)).toEqual(beforeDelete);
  const result = await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    try {
      await sheet.range('A2').setValues([[1]]);
      return 'saved';
    } catch (error) {
      return (error as { code: string }).code;
    }
  });
  expect(result).toBe('VALIDATION_REJECTED');
});

test('edits mixed-type lists, date serials and custom formulas', async ({ page }) => {
  await setup(page);
  let dialog = await validation(page);
  await dialog.getByLabel('Rule type').selectOption('list');
  await dialog.getByLabel('List text').fill('1');
  await dialog.getByRole('button', { name: 'Add value' }).click();
  await dialog.getByLabel('List value type').nth(1).selectOption('number');
  await dialog.getByRole('spinbutton', { name: 'List number' }).fill('1');
  await dialog.getByRole('button', { name: 'Add value' }).click();
  await dialog.getByLabel('List value type').nth(2).selectOption('boolean');
  await dialog.getByRole('combobox', { name: 'List boolean' }).selectOption('false');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  expect((await rules(page))[0].rule).toMatchObject({ kind: 'list', values: ['1', 1, false] });
  dialog = await validation(page);
  await expect(dialog.getByRole('spinbutton', { name: 'List number' })).toHaveValue('1');
  await expect(dialog.getByRole('combobox', { name: 'List boolean' })).toHaveValue('false');
  await dialog.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('');
  await dialog.getByLabel('Rule type').selectOption('date');
  await dialog.getByLabel('Applies to').fill('B1');
  await dialog.getByLabel('Value', { exact: true }).fill('60');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  dialog = await validation(page);
  await dialog.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('');
  await dialog.getByLabel('Rule type').selectOption('formula');
  await dialog.getByLabel('Applies to').fill('C1:C2');
  await dialog.getByLabel('Formula', { exact: true }).fill('=C1>0');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  expect((await rules(page)).map(({ rule }) => rule)).toMatchObject([
    { kind: 'list', values: ['1', 1, false] },
    { kind: 'date', first: 60 },
    { kind: 'formula', expression: 'C1>0' },
  ]);
});

test('warned rule changes retain form input on cancel and reject stale revisions', async ({
  page,
}) => {
  await setup(page);
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([[-1]]),
  );
  const dialog = await validation(page);
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog.getByRole('alert')).toHaveText('Data!A1 fails data validation.');
  expect(await rules(page)).toEqual([]);
  await dialog.getByLabel('On invalid input').selectOption('warn');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  const review = page.getByRole('dialog', { name: 'Review validation warnings' });
  await expect(review).toBeVisible();
  expect(await rules(page)).toEqual([]);
  await review.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(dialog.getByRole('alert')).toHaveText('Save cancelled.');
  await expect(dialog.getByLabel('On invalid input')).toHaveValue('warn');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await review.getByRole('button', { name: 'Save anyway' }).click();
  await expect(dialog).toBeHidden();
  const before = await rules(page);
  expect(before[0].rule.policy).toBe('warn');
  await validation(page);
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('B1')
      .setValues([[7]]),
  );
  await dialog.getByLabel('Value', { exact: true }).fill('2');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog.getByRole('alert')).toHaveText(
    'Workbook changed. Open Data validation again.',
  );
  expect(await rules(page)).toEqual(before);
});

test('moving a rule preserves the original list text and formula source', async ({ page }) => {
  await setup(page);
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.setValidationRules([
      {
        id: 'list',
        range: sheet.range('A1').bounds,
        rule: {
          kind: 'list',
          values: ['line one\r\nline two'],
          allowBlank: true,
          policy: 'reject',
        },
      },
      {
        id: 'formula',
        range: sheet.range('B1').bounds,
        rule: { kind: 'formula', expression: ' B1 > 0\r\n', allowBlank: true, policy: 'reject' },
      },
    ]);
  });
  const before = await rules(page);
  let dialog = await validation(page);
  await dialog.getByLabel('Applies to').fill('A1:A2');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  dialog = await validation(page);
  await dialog.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('formula');
  await dialog.getByLabel('Applies to').fill('B1:B2');
  await dialog.getByRole('button', { name: 'Save rule' }).click();
  await expect(dialog).toBeHidden();
  expect(await rules(page)).toEqual(
    before.map((entry) => ({
      ...entry,
      range: { ...entry.range, endRow: 2 },
    })),
  );
});
