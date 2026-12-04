import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import { toolbarTool } from './workbook-tools.js';

const fixture = readFileSync(
  new URL('../../apps/playground/src/budget-fixture.ts', import.meta.url),
);

function readNamedBudget(page: Page) {
  return page.evaluate(async () => {
    const [budget, notes] = window.opensheet.getWorkbook().getSheets();
    try {
      return {
        quantity: await budget.range('D2').getValues(),
        line: await budget.range('F2').getValues(),
        total: await budget.range('F11').getValues(),
        notes: await notes.range('D2:G2').getValues(),
      };
    } catch (error) {
      if ((error as { code?: string }).code === 'REVISION_CONFLICT') return 'retry';
      throw error;
    }
  });
}

const originalNamedBudget = {
  quantity: [[1]],
  line: [[2400]],
  total: [[13097]],
  notes: [[2400, 2401, 1, { error: '#DIV/0!' }]],
};
const editedNamedBudget = {
  quantity: [[3]],
  line: [[7200]],
  total: [[17897]],
  notes: [[7200, 2403, 3, 0.5]],
};

test('the budget controls connect mixed references and a workbook name across history and reload', async ({
  page,
}, info) => {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const total = page.locator('.metric strong').first();
  await expect(total).toHaveText('$13,097');
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  const address = page.getByRole('textbox', { name: 'Cell address' });
  const bar = page.getByRole('combobox', { name: 'Formula bar', exact: true });
  const notes = page.getByRole('tab', { name: 'Notes', exact: true });
  const budget = page.getByRole('tab', { name: 'Launch budget', exact: true });
  const go = async (target: string) => {
    await address.fill(target);
    await address.press('Enter');
    await expect(grid).toBeFocused();
  };
  const enter = async (expression: string) => {
    await bar.fill(expression);
    await bar.press('Enter');
    await expect(grid).toBeFocused();
  };
  const names = page.getByRole('dialog', { name: 'Named ranges', exact: true });
  const name = names.getByRole('textbox', { name: 'Name', exact: true });
  const openNames = async () => {
    await (await toolbarTool(page, 'Named ranges')).click();
    await expect(names.getByRole('combobox', { name: 'Named range', exact: true })).toBeVisible();
  };
  const model = () => readNamedBudget(page);
  await go('D2');
  await openNames();
  await expect(names.getByLabel('Target range')).toHaveText('Launch budget!D2');
  await name.fill('BudgetQuantity');
  await names.getByRole('button', { name: 'Create name' }).click();
  await expect(names).toBeHidden();

  await notes.click();
  await go('D2');
  await enter("='Launch budget'!$D2*'Launch budget'!E$2");
  await go('E2');
  await enter("='Launch budget'!$D$2+'Launch budget'!E$2");
  await go('F2');
  const suggestions = page.getByRole('listbox', { name: 'Formula suggestions' });
  await bar.fill('=BudgetQuant');
  await expect(suggestions.getByRole('option', { name: 'BudgetQuantity' })).toBeVisible();
  await bar.press('Enter');
  await expect(bar).toHaveValue('=BudgetQuantity');
  await bar.press('Enter');
  await expect(grid).toBeFocused();
  await go('G2');
  await enter('=1/(BudgetQuantity-1)');
  const initial = originalNamedBudget;
  await expect.poll(model).toEqual(initial);
  const explanation = page.getByRole('button', { name: 'Explain formula error #DIV/0!' });
  await explanation.press('Enter');
  await expect(explanation).toHaveAttribute('aria-expanded', 'true');
  await explanation.press('Escape');

  await go('BudgetQuantity');
  await expect(budget).toHaveAttribute('aria-selected', 'true');
  await expect(address).toHaveValue('D2');
  await enter('3');
  const changed = editedNamedBudget;
  await expect.poll(model).toEqual(changed);
  await expect(total).toHaveText('$17,897');
  await (await toolbarTool(page, 'Undo')).click();
  await expect.poll(model).toEqual(initial);
  await expect(total).toHaveText('$13,097');
  await (await toolbarTool(page, 'Redo')).click();
  await expect.poll(model).toEqual(changed);
  await expect(total).toHaveText('$17,897');

  await openNames();
  await names
    .getByRole('combobox', { name: 'Named range', exact: true })
    .selectOption({ label: 'BudgetQuantity · Workbook' });
  await name.fill('LaunchQuantity');
  await names.getByRole('button', { name: 'Rename', exact: true }).click();
  await expect(names).toBeHidden();
  await expect(page.locator('#save-state')).toHaveText('Saved locally');
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await expect(total).toHaveText('$17,897');
  await notes.click();
  await go('F2');
  await expect(bar).toHaveValue('=LaunchQuantity');
  await expect.poll(model).toEqual(changed);
  await go('LaunchQuantity');
  await expect(budget).toHaveAttribute('aria-selected', 'true');
  await expect(address).toHaveValue('D2');

  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Formula result requires recalculation');
  await expect(review).toContainText('Named ranges exported');
  const downloading = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = info.outputPath('budget-named.xlsx');
  await (await downloading).saveAs(path);
  await page.locator('#file').setInputFiles(path);
  await expect(review).toContainText('Named ranges imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
  await expect.poll(model).toEqual(changed);
  await notes.click();
  await go('F2');
  await expect(bar).toHaveValue('=LaunchQuantity');
  await go('LaunchQuantity');
  await expect(budget).toHaveAttribute('aria-selected', 'true');
  await expect(address).toHaveValue('D2');
});

for (const [name, initial, next] of [
  ['calc-initial.xlsx', editedNamedBudget, originalNamedBudget],
  ['calc-edited.xlsx', originalNamedBudget, editedNamedBudget],
] as const) {
  test(`the budget reopens a Calc save with the workbook name from ${name}`, async ({ page }) => {
    const directory = new URL('../../benchmarks/budget-named-reader-2026-12-05/', import.meta.url);
    const evidence = JSON.parse(readFileSync(new URL('report.json', directory), 'utf8'));
    const buffer = readFileSync(new URL(name, directory));
    expect(createHash('sha256').update(buffer).digest('hex')).toBe(evidence.artifacts[name].sha256);
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page
      .locator('#file')
      .setInputFiles({ name, mimeType: 'application/octet-stream', buffer });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(review).toContainText('Named ranges imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
    await expect.poll(() => readNamedBudget(page)).toEqual(initial);

    const address = page.getByRole('textbox', { name: 'Cell address' });
    const formula = page.getByRole('combobox', { name: 'Formula bar' });
    await page.getByRole('tab', { name: 'Notes', exact: true }).click();
    await address.fill('LaunchQuantity');
    await address.press('Enter');
    await expect(page.getByRole('tab', { name: 'Launch budget', exact: true })).toHaveAttribute(
      'aria-selected',
      'true',
    );
    await expect(address).toHaveValue('D2');
    await formula.fill(String(next.quantity[0][0]));
    await formula.press('Enter');
    await expect.poll(() => readNamedBudget(page)).toEqual(next);
    await page.reload();
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await expect.poll(() => readNamedBudget(page)).toEqual(next);
  });
}

test('budget workload recalculates cross-sheet mixed references through history and cold reopen', async ({
  page,
}) => {
  expect(createHash('sha256').update(fixture).digest('hex')).toBe(
    'ffe1528cd788ae9c55e3e566a8fccf3e034445ce73c0f358851c362b28be52dd',
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const existing = window.opensheet.getWorkbook();
    const Constructor = existing.constructor as new (
      snapshot: any,
      options: object,
      id?: string,
    ) => typeof existing;
    const snapshot = await existing.toJSON();
    snapshot.workbookId = `budget-workload-${crypto.randomUUID()}`;
    const options = { database: `budget-workload-${crypto.randomUUID()}`, cacheBytes: 0 };
    let book = await new Constructor(snapshot, options).ready();
    try {
      let [budget, notes] = book.getSheets();
      await notes
        .range('D2:E2')
        .setFormulas([
          ["'Launch budget'!$D2*'Launch budget'!E$2", "'Launch budget'!$D$2+'Launch budget'!E$2"],
        ]);
      const read = async () => ({
        budget: await budget.range('D2:F2').getValues(),
        total: await budget.range('F11').getValues(),
        references: await notes.range('D2:E2').getValues(),
        formulas: await notes.range('D2:E2').getFormulas(),
      });
      const initial = await read();
      await budget.range('D2').setValues([[3]]);
      const edited = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      const redone = await read();
      const id = book.id;
      const revision = book.revision;
      await book.close();
      book = await new Constructor(undefined, options, id).ready();
      [budget, notes] = book.getSheets();
      const reopened = await read();
      const cacheBytes = (await book.storageStats()).cacheBytes;
      return {
        initial,
        edited,
        undone,
        redone,
        reopened,
        revision,
        reopenedRevision: book.revision,
        cacheBytes,
      };
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
  const formulas = [
    ["'Launch budget'!$D2*'Launch budget'!E$2", "'Launch budget'!$D$2+'Launch budget'!E$2"],
  ];
  const initial = {
    budget: [[1, 2400, 2400]],
    total: [[13097]],
    references: [[2400, 2401]],
    formulas,
  };
  const edited = {
    budget: [[3, 2400, 7200]],
    total: [[17897]],
    references: [[7200, 2403]],
    formulas,
  };
  expect(result.initial).toEqual(initial);
  expect(result.edited).toEqual(edited);
  expect(result.undone).toEqual(initial);
  expect(result.redone).toEqual(edited);
  expect(result.reopened).toEqual(edited);
  expect(result.reopenedRevision).toBe(result.revision);
  expect(result.cacheBytes).toBe(0);
});

test('budget calculations survive verified Worker page-cache eviction and reopen', async ({
  page,
}) => {
  test.setTimeout(60_000);
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let budgetReadWatch = false, budgetPageReads = [];
addEventListener('message', ({data}) => {
  if (data.budgetReadStart) { budgetReadWatch = true; budgetPageReads = []; }
  if (data.budgetReadStop) { budgetReadWatch = false; postMessage({budgetPageReads}); }
});
const budgetOriginalGet = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function(...args) {
  if (budgetReadWatch && this.name === 'records') budgetPageReads.push(String(args[0]));
  return budgetOriginalGet.apply(this, args);
};`,
    });
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const existing = window.opensheet.getWorkbook();
    const Constructor = existing.constructor as new (
      snapshot: any,
      options: object,
      id?: string,
    ) => typeof existing;
    const snapshot = await existing.toJSON();
    snapshot.workbookId = `budget-eviction-${crypto.randomUUID()}`;
    const options = { database: `budget-eviction-${crypto.randomUUID()}`, cacheBytes: 64 * 1024 };
    let book = await new Constructor(snapshot, options).ready();
    try {
      let [budget, notes] = book.getSheets();
      await notes.range('D2').setFormulas([["'Launch budget'!$D2*'Launch budget'!E$2"]]);
      const filler = await book.addSheet('Cache filler', { rows: 1024, columns: 1 });
      await filler
        .range('A1:A1024')
        .setValues(Array.from({ length: 1024 }, (_, i) => [`${i}:` + 'x'.repeat(512)]));
      const id = book.id;
      await book.close();
      book = await new Constructor(undefined, options, id).ready();
      [budget, notes] = book.getSheets();
      const read = async () => ({
        budget: await budget.range('D2:F2').getValues(),
        reference: await notes.range('D2').getValues(),
      });
      const measure = async (operation: () => Promise<unknown>) => {
        const worker = (book as any).worker as Worker;
        worker.postMessage({ budgetReadStart: true });
        const value = await operation();
        const reads = await new Promise<string[]>((resolve) => {
          worker.addEventListener('message', function receive({ data }) {
            if (data.budgetPageReads) {
              worker.removeEventListener('message', receive);
              resolve(data.budgetPageReads);
            }
          });
          worker.postMessage({ budgetReadStop: true });
        });
        return { value, reads };
      };
      const initial = await measure(read);
      const warm = await measure(read);
      const revision = book.revision;
      const values = await book.getSheets()[2].range('A1:A1024').getValues();
      const fillerCorrect = values.every((row, i) => row[0] === `${i}:` + 'x'.repeat(512));
      const afterEviction = await measure(read);
      const afterReadRevision = book.revision;
      await budget.range('D2').setValues([[3]]);
      const edited = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      const redone = await read();
      await book.close();
      book = await new Constructor(undefined, options, id).ready();
      [budget, notes] = book.getSheets();
      const reopened = await read();
      return {
        initial,
        warm,
        afterEviction,
        revision,
        afterReadRevision,
        fillerCorrect,
        edited,
        undone,
        redone,
        reopened,
      };
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
  const initial = { budget: [[1, 2400, 2400]], reference: [[2400]] };
  const edited = { budget: [[3, 2400, 7200]], reference: [[7200]] };
  expect(result.initial.value).toEqual(initial);
  expect(result.warm.value).toEqual(initial);
  expect(result.afterEviction.value).toEqual(initial);
  expect(result.initial.reads.length).toBeGreaterThan(0);
  expect(result.warm.reads).toEqual([]);
  expect(result.afterEviction.reads.some((id) => result.initial.reads.includes(id))).toBe(true);
  expect(result.fillerCorrect).toBe(true);
  expect(result.afterReadRevision).toBe(result.revision);
  expect(result.edited).toEqual(edited);
  expect(result.undone).toEqual(initial);
  expect(result.redone).toEqual(edited);
  expect(result.reopened).toEqual(edited);
});
