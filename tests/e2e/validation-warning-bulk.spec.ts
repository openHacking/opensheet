import { expect, test, type Locator, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { toolbarTool, workbookTool } from './workbook-tools.js';

async function capture(target: Locator, text: string) {
  await target.evaluate((element, text) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', text);
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  }, text);
}

async function setup(page: Page, fill = false) {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  return page.evaluate(
    async ({ file, fill }) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      if (fill) await sheet.range('A1').setValues([[-4]]);
      const target = sheet.range('A1:A3').bounds;
      await sheet.setValidationRules([
        {
          id: 'nonnegative',
          range: { ...target, startRow: fill ? 1 : 0 },
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: true, policy: 'warn' },
        },
      ]);
      app.selection.set({
        sheetId: sheet.id,
        ...target,
        endRow: fill ? target.endRow : 1,
      });
      return book.revision;
    },
    { file: JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Data' }] })), fill },
  );
}

function read(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return {
      revision: book.revision,
      values: await book.getSheets()[0].range('A1:A3').getValues(),
    };
  });
}

function review(page: Page) {
  return page.getByRole('dialog', { name: 'Review validation warnings' });
}

async function waitForRevision(page: Page, revision: number) {
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision);
}

test('row insertion reviews blanks introduced inside a validated range', async ({ page }) => {
  await setup(page);
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A2').setValues([[1], [2]]);
    await sheet.setValidationRules([
      {
        id: 'required',
        range: sheet.range('A1:A2').bounds,
        rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: false, policy: 'warn' },
      },
    ]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A2').bounds });
    return book.revision;
  });
  const snapshot = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      return {
        revision: book.revision,
        order: book.getAxes(sheet.id, 'row', 0, 3).ids,
        values: await sheet.range('A1:A3').getValues(),
        rules: await sheet.getValidationRules(),
      };
    });
  const original = await snapshot();
  const insert = () => workbookTool(page, 'insert-row', false, false);
  await insert();
  const prompt = review(page);
  await expect(prompt).toContainText('Data!A2 · required');
  await prompt.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(prompt).toBeHidden();
  expect(await snapshot()).toEqual(original);
  await insert();
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await waitForRevision(page, revision + 1);
  const inserted = await snapshot();
  expect(inserted.values).toEqual([[1], [null], [2]]);
  expect(inserted.order).toEqual([original.order[0], expect.any(Number), original.order[1]]);
  expect(inserted.order[1]).not.toBe(original.order[1]);
  expect(inserted.rules[0].range.endRow).toBe(3);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  const undone = await snapshot();
  expect({ ...undone, revision }).toEqual(original);
});

test('deleting a sheet reviews warnings in formulas on the surviving sheet', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const revision = await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const book = app.getWorkbook();
      const [data, source] = book.getSheets();
      await data.range('A1').setValues([[42]]);
      await source.range('A1').setValues([[2]]);
      await data.setValidationRules([
        {
          id: 'source-present',
          range: data.range('A1').bounds,
          rule: { kind: 'formula', expression: 'Source!A1>0', allowBlank: true, policy: 'warn' },
        },
      ]);
      return book.revision;
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Data' }, { name: 'Source' }] })),
  );
  const prompt = review(page);
  const sourceTab = page.getByRole('tab', { name: 'Source', exact: true });
  const remove = async () => {
    await page.getByRole('button', { name: 'Options for Source' }).click();
    page.once('dialog', (dialog) => dialog.accept());
    await page.getByRole('menuitem', { name: 'Delete sheet…' }).click();
    await expect(prompt).toContainText('Data!A1 · source-present');
  };
  await remove();
  await prompt.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(prompt).toBeHidden();
  await expect(sourceTab).toBeVisible();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  await remove();
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await waitForRevision(page, revision + 1);
  await expect(sourceTab).toHaveCount(0);
  const surviving = await page.evaluate(async () => {
    const [data] = window.opensheet.getWorkbook().getSheets();
    return {
      value: await data.range('A1').getValues(),
      rule: (await data.getValidationRules())[0].rule,
    };
  });
  expect(surviving.value).toEqual([[42]]);
  expect(surviving.rule).toMatchObject({ kind: 'formula', expression: '(#REF!>0)' });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(sourceTab).toBeVisible();
});

for (const custom of [false, true]) {
  test(`reviews ${custom ? 'custom' : 'quick'} sort before publishing sorted rows`, async ({
    page,
  }) => {
    await setup(page);
    const revision = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.setValidationRules([]);
      await sheet.range('A1:B2').setValues([
        [10, 'first'],
        [-5, 'second'],
      ]);
      await sheet.setValidationRules([
        {
          id: 'sortable-positive',
          range: sheet.range('A1').bounds,
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: false, policy: 'warn' },
        },
      ]);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:B2').bounds });
      return book.revision;
    });
    const before = {
      revision,
      values: [
        [10, 'first'],
        [-5, 'second'],
      ],
    };
    const readRows = () =>
      page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        return {
          revision: book.revision,
          values: await book.getSheets()[0].range('A1:B2').getValues(),
        };
      });
    const dialog = page.getByRole('dialog', { name: 'Custom sort' });
    const apply = dialog.getByRole('button', { name: 'Apply sort' });
    if (custom) {
      await workbookTool(page, 'sort-custom');
      await apply.click();
    } else await workbookTool(page, 'sort-asc', false, false);
    const prompt = review(page);
    await expect(prompt).toContainText('Data!A1 · sortable-positive');
    expect(await readRows()).toEqual(before);
    await prompt.getByRole('button', { name: 'Cancel', exact: true }).click();
    await expect(prompt).toBeHidden();
    expect(await readRows()).toEqual(before);
    if (custom) {
      await expect(dialog.getByRole('alert')).toHaveText('Sort cancelled.');
      await apply.click();
    } else await workbookTool(page, 'sort-asc', false, false);
    await prompt.getByRole('button', { name: 'Save anyway' }).click();
    await waitForRevision(page, revision + 1);
    expect(await readRows()).toEqual({
      revision: revision + 1,
      values: [
        [-5, 'second'],
        [10, 'first'],
      ],
    });
    await expect(dialog).toBeHidden();
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect((await readRows()).values).toEqual(before.values);
  });
}

for (const action of ['Delete key', 'Clear contents', 'Cut'] as const) {
  test(`${action} keeps the range intact until the validation warning is approved`, async ({
    page,
  }) => {
    await setup(page);
    const revision = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1:A2').setValues([[4], [5]]);
      await sheet.setValidationRules([
        {
          id: 'required',
          range: sheet.range('A1').bounds,
          rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: false, policy: 'warn' },
        },
      ]);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:A2').bounds });
      const grid = app.getGrid()!.element;
      grid.dataset.clipboardWrites = '[]';
      Object.defineProperty(navigator, 'clipboard', {
        configurable: true,
        value: {
          writeText: async (text: string) => {
            grid.dataset.clipboardWrites = JSON.stringify([
              ...JSON.parse(grid.dataset.clipboardWrites!),
              text,
            ]);
          },
        },
      });
      return book.revision;
    });
    const grid = page.getByRole('grid', { name: 'Spreadsheet' });
    const run = async () => {
      if (action === 'Delete key') await grid.press('Delete');
      else if (action === 'Cut')
        await grid.dispatchEvent('cut', { bubbles: true, cancelable: true });
      else {
        await (await toolbarTool(page, 'Cell actions')).click();
        await page.getByRole('menuitem', { name: 'Clear contents', exact: true }).click();
      }
    };
    const before = { revision, values: [[4], [5], [null]] };
    await run();
    const prompt = review(page);
    await expect(prompt).toContainText('Data!A1 · required');
    expect(await read(page)).toEqual(before);
    await prompt.getByRole('button', { name: 'Cancel', exact: true }).click();
    await expect(prompt).toBeHidden();
    expect(await read(page)).toEqual(before);
    await run();
    await prompt.getByRole('button', { name: 'Save anyway' }).click();
    await waitForRevision(page, revision + 1);
    expect(await read(page)).toEqual({ revision: revision + 1, values: [[null], [null], [null]] });
    await expect(grid).toHaveAttribute(
      'data-clipboard-writes',
      action === 'Cut' ? JSON.stringify(['4\n5', '4\n5']) : '[]',
    );
  });
}

test('grid paste waits for approval and a stale review cannot write to the workbook', async ({
  page,
}) => {
  const revision = await setup(page);
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  await capture(grid, '-3\n9');
  const prompt = review(page);
  await expect(prompt.getByText('Data!A1 · nonnegative')).toBeVisible();
  expect(await read(page)).toEqual({ revision, values: [[null], [null], [null]] });
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('B1')
      .setValues([[15]]),
  );
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await expect(prompt).toBeHidden();
  await expect(page.locator('#notice')).toContainText('Workbook changed');
  expect(await read(page)).toEqual({ revision: revision + 1, values: [[null], [null], [null]] });
  await capture(grid, '-7\n12');
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await expect(page.getByRole('textbox', { name: 'Cell address' })).toHaveValue('A1:A2');
  expect(await read(page)).toEqual({ revision: revision + 2, values: [[-7], [12], [null]] });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await read(page)).values).toEqual([[null], [null], [null]]);
});

test('Paste special keeps its captured data and options when review is cancelled', async ({
  page,
}) => {
  const revision = await setup(page);
  await workbookTool(page, 'paste-special');
  const paste = page.getByRole('dialog', { name: 'Paste special' });
  const field = paste.getByLabel('Paste clipboard here');
  await capture(field, '-3\n=1+1');
  await paste.getByLabel('Paste mode').selectOption('values');
  await paste.getByRole('button', { name: 'Apply paste' }).click();
  const prompt = review(page);
  await expect(prompt).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(prompt).toBeHidden();
  await expect(paste.getByRole('alert')).toHaveText('Paste cancelled.');
  await expect(field).toHaveValue('-3\n=1+1');
  expect(await read(page)).toEqual({ revision, values: [[null], [null], [null]] });
  await paste.getByRole('button', { name: 'Apply paste' }).click();
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await expect(paste).toBeHidden();
  expect(await read(page)).toEqual({ revision: revision + 1, values: [[-3], ['=1+1'], [null]] });
});

test('replacing the workbook dismisses the pending grid review', async ({ page }) => {
  const revision = await setup(page);
  const id = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await capture(page.getByRole('grid', { name: 'Spreadsheet' }), '-3\n9');
  const prompt = review(page);
  await expect(prompt).toBeVisible();
  await page.evaluate(
    (file) => window.opensheet.load(JSON.parse(file)),
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Replacement' }] })),
  );
  await expect(prompt).toBeHidden();
  expect((await read(page)).values).toEqual([[null], [null], [null]]);
  await page.evaluate((id) => window.opensheet.open(id), id);
  expect(await read(page)).toEqual({ revision, values: [[null], [null], [null]] });
});

test('menu paste reuses the original clipboard read after approval', async ({ page }) => {
  const revision = await setup(page);
  await page.evaluate(() => {
    let reads = 0;
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        read: async () => [
          {
            types: ['text/plain'],
            getType: async () => new Blob([++reads === 1 ? '-8\n11' : '-99\n99']),
          },
        ],
      },
    });
  });
  await (await toolbarTool(page, 'Cell actions')).click();
  await page.getByRole('menuitem', { name: 'Paste special', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Paste all', exact: true }).click();
  const prompt = review(page);
  await expect(prompt.getByText('Data!A1 · nonnegative')).toBeVisible();
  expect(await read(page)).toEqual({ revision, values: [[null], [null], [null]] });
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await expect(page.getByRole('textbox', { name: 'Cell address' })).toHaveValue('A1:A2');
  expect(await read(page)).toEqual({ revision: revision + 1, values: [[-8], [11], [null]] });
});

test('keyboard and toolbar fill use one review for the whole selection', async ({ page }) => {
  const revision = await setup(page, true);
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  await grid.focus();
  await grid.press('Control+d');
  const prompt = review(page);
  await expect(prompt.getByText('2 validation warnings')).toBeVisible();
  await prompt.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(prompt).toBeHidden();
  expect(await read(page)).toEqual({ revision, values: [[-4], [null], [null]] });
  await (await toolbarTool(page, 'Fill down')).click();
  await prompt.getByRole('button', { name: 'Save anyway' }).press('Enter');
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision + 1);
  expect(await read(page)).toEqual({ revision: revision + 1, values: [[-4], [-4], [-4]] });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await read(page)).values).toEqual([[-4], [null], [null]]);
});

test('date-series review publishes values and formatting together', async ({ page }) => {
  await setup(page);
  const before = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const range = sheet.range('A1:A3').bounds;
    await sheet.setValidationRules([
      {
        id: 'first-day',
        range,
        rule: { kind: 'date', operator: 'eq', first: 1, allowBlank: true, policy: 'warn' },
      },
    ]);
    app.selection.set({ ...range, sheetId: sheet.id });
    return book.revision;
  });
  await workbookTool(page, 'fill-series');
  const series = page.getByRole('dialog', { name: 'Fill series' });
  await series.getByLabel('Series type').selectOption('day');
  await series.getByRole('button', { name: 'Fill series', exact: true }).click();
  const prompt = review(page);
  await expect(prompt.getByText('2 validation warnings')).toBeVisible();
  expect(await read(page)).toEqual({ revision: before, values: [[null], [null], [null]] });
  await prompt.getByRole('button', { name: 'Save anyway' }).click();
  await expect(series).toBeHidden();
  expect(await read(page)).toEqual({ revision: before + 1, values: [[1], [2], [3]] });
  const display = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const first = book.getSheets()[0].range('A1');
    const saved = await first.getDisplayValues();
    await book.undo();
    return { saved, undone: await first.getDisplayValues() };
  });
  expect(display).toEqual({ saved: [['1900-01-01']], undone: [['']] });
});
