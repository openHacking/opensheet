import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { workbookTool } from './workbook-tools.js';

test('Replace carries the visible Find selection into its preview and commit', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const addresses = ['A1', 'A2', 'A3', 'B1', 'B4', 'A65', 'A66', 'A6'];
  const file = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Data', rows: 66, columns: 4 }] }),
  );
  const revision = await page.evaluate(
    async ({ addresses, file }) => {
      const app = window.opensheet;
      await app.loadJSON(file);
      const book = app.getWorkbook();
      await book.transaction({}, async (tx) => {
        const [sheet] = tx.getSheets();
        for (const address of addresses.slice(0, -1)) {
          await sheet.range(address).setValues([['Alpha']]);
        }
        await sheet.range('A6').setFormulas([['"Alpha"']]);
        await sheet.range('B4:C4').merge();
        await sheet.setRowHidden(1, true);
        await sheet.setColumnHidden(1, true);
        await sheet.range('D1:D6').setValues([[1], [1], [0], [1], [1], [1]]);
        await sheet.range('D65:D66').setValues([[1], [1]]);
        await sheet.setFilter({
          mode: 'all',
          headerRows: 0,
          criteria: [{ column: 3, operator: 'eq', value: 1 }],
        });
      });
      const [sheet] = book.getSheets();
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:D65').bounds });
      return book.revision;
    },
    { addresses, file },
  );
  await page.getByRole('button', { name: 'Find within selection' }).click();
  const find = page.getByRole('textbox', { name: 'Find in sheet' });
  await find.fill('alpha');
  await find.press('Enter');
  await expect(page.locator('#notice')).toHaveText('4 matching cells');
  const findHidden = page.getByRole('button', { name: 'Include hidden cells', exact: true });
  await findHidden.click();
  await workbookTool(page, 'replace');
  const dialog = page.getByRole('dialog', { name: 'Replace text' });
  const includeHidden = dialog.getByRole('checkbox', { name: 'Include hidden cells' });
  await expect(includeHidden).toBeChecked();
  await page.locator('#dialog-close').click();
  await findHidden.click();
  await workbookTool(page, 'replace');
  await expect(includeHidden).not.toBeChecked();
  await expect(dialog.getByRole('checkbox', { name: 'Within selection (A1:D65)' })).toBeChecked();
  await dialog.getByLabel('Replace with').fill('Beta');
  const preview = dialog.getByRole('button', { name: 'Preview', exact: true });
  const status = dialog.getByRole('alert');
  await preview.click();
  await expect(status).toHaveText('3 cells will change.');
  await includeHidden.check();
  await expect(status).toBeEmpty();
  await preview.click();
  await expect(status).toHaveText('6 cells will change.');
  await includeHidden.uncheck();
  await expect(status).toBeEmpty();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  await dialog.getByRole('button', { name: 'Replace in selection' }).click();
  await expect(dialog).toBeHidden();

  const history = await page.evaluate(async (addresses) => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const read = async () => {
      const [sheet] = book.getSheets();
      return Promise.all(
        addresses.map(async (address) => (await sheet.range(address).getValues())[0][0]),
      );
    };
    const revision = book.revision;
    const replaced = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    const reopened = await read();
    const [sheet] = book.getSheets();
    const formula = await sheet.range('A6').getFormulas();
    return { revision, replaced, undone, reopened, formula };
  }, addresses);
  const visible = ['Beta', 'Alpha', 'Alpha', 'Alpha', 'Beta', 'Beta', 'Alpha', 'Alpha'];
  expect(history).toEqual({
    revision: revision + 1,
    replaced: visible,
    undone: Array(addresses.length).fill('Alpha'),
    reopened: visible,
    formula: [['"Alpha"']],
  });
});

test('visible replacement within a transaction uses staged filter dependencies', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const file = JSON.stringify(
    createWorkbookFile({
      sheets: [
        { name: 'Filter', rows: 2, columns: 2 },
        { name: 'Control', rows: 1, columns: 1 },
      ],
    }),
  );
  const result = await page.evaluate(async (file) => {
    const app = window.opensheet;
    await app.loadJSON(file);
    const book = app.getWorkbook();
    const [sheet, control] = book.getSheets();
    await control.range('A1').setValues([[1]]);
    await sheet.range('A1:A2').setValues([['Alpha'], ['Alpha']]);
    await sheet.range('B1:B2').setFormulas([['Control!A1'], ['1-Control!A1']]);
    await sheet.setFilter({
      mode: 'all',
      headerRows: 0,
      criteria: [{ column: 1, operator: 'eq', value: 1 }],
    });
    const visible = { visibleOnly: true };
    const preview = await book.previewReplaceText(sheet.id, 'Alpha', 'Beta', visible);
    const before = book.filteredRows(sheet.id);
    await book.transaction({}, async (tx) => {
      await tx
        .getSheets()[1]
        .range('A1')
        .setValues([[0]]);
      await tx.replaceText(sheet.id, 'Alpha', 'Beta', undefined, visible);
    });
    const after = book.filteredRows(sheet.id);
    const values = await sheet.range('A1:A2').getValues();
    await book.undo();
    return {
      preview: preview.cells,
      before,
      after,
      values,
      undone: await sheet.range('A1:A2').getValues(),
      undoneFilter: book.filteredRows(sheet.id),
    };
  }, file);
  expect(result).toEqual({
    preview: 1,
    before: [1],
    after: [0],
    values: [['Alpha'], ['Beta']],
    undone: [['Alpha'], ['Alpha']],
    undoneFilter: [1],
  });
});
