import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { readForPoll } from './read-for-poll.js';
import { toolbarTool, workbookTool } from './workbook-tools.js';

test('order workload preserves native data and reviews XLSX losses before downloading', async ({
  page,
}, testInfo) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      let book = app.getWorkbook();
      let [orders, summary] = book.getSheets();
      const ids = [orders.id, summary.id];
      await orders.range('A1:D4').setValues([
        ['ID', 'Quantity', 'Price', 'Active'],
        ['0001', 3, 12.5, true],
        ['0002', 2, 7.25, false],
        ['0003', 1, 100, true],
      ]);
      await orders.range('E1').setValues([['Total']]);
      await orders.range('E2:E4').setFormulas([['B2*C2'], ['B3*C3'], ['B4*C4']]);
      await summary.range('A1').setFormulas([['SUM(Orders!E2:E4)']]);
      const before = await summary.range('A1').getValues();
      await orders.range('B2').setValues([[4]]);
      const edited = await summary.range('A1').getValues();
      await book.undo();
      const undone = await summary.range('A1').getValues();
      await book.redo();
      const redone = await summary.range('A1').getValues();
      await orders.setFilter({
        mode: 'all',
        headerRows: 1,
        criteria: [{ column: 3, operator: 'eq', value: true }],
      });
      const hidden = book.filteredRows(orders.id);
      await orders.setFilter(null);
      await orders.sort('A2:E4', 0, 'desc');
      await orders.range('C2:C4').setStyle({ numberFormat: '0.00' });
      await orders.range('G1').setValues([['Orders']]);
      await orders.range('G1:H1').merge();
      const inspect = async () => ({
        ids: book.getSheets().map((sheet) => sheet.id),
        values: await orders.range('A2:E4').getValues(),
        formulas: await orders.range('E2:E4').getFormulas(),
        total: await summary.range('A1').getValues(),
        summaryFormula: await summary.range('A1').getFormulas(),
        styles: await Promise.all(
          [1, 2, 3].map(async (row) =>
            book.getStyle((await book.getCell(orders.id, row, 2))?.styleId),
          ),
        ),
        merges: book.sheetData(orders.id).merges,
        title: await orders.range('G1').getValues(),
      });
      const original = await inspect();
      const json = await book.toJSON();
      const chunks: BlobPart[] = [];
      for await (const chunk of book.streamBinary()) chunks.push(Uint8Array.from(chunk));
      const binary = new Blob(chunks);
      await book.importJSON(json);
      [orders, summary] = book.getSheets();
      const afterJSON = await inspect();
      await book.importBinary(binary);
      [orders, summary] = book.getSheets();
      await app.open(book.id);
      book = app.getWorkbook();
      [orders, summary] = book.getSheets();
      return {
        ids,
        before,
        edited,
        undone,
        redone,
        hidden,
        original,
        afterJSON,
        afterBinary: await inspect(),
      };
    },
    JSON.stringify(
      createWorkbookFile({
        sheets: [
          { name: 'Orders', rows: 10, columns: 8 },
          { name: 'Summary', rows: 10, columns: 8 },
        ],
      }),
    ),
  );

  expect(result.before).toEqual([[152]]);
  expect(result.edited).toEqual([[164.5]]);
  expect(result.undone).toEqual([[152]]);
  expect(result.redone).toEqual([[164.5]]);
  expect(result.hidden).toEqual([2, 4, 5, 6, 7, 8, 9]);
  expect(result.original.ids).toEqual(result.ids);
  expect(result.original.values).toEqual([
    ['0003', 1, 100, true, 100],
    ['0002', 2, 7.25, false, 14.5],
    ['0001', 4, 12.5, true, 50],
  ]);
  expect(result.original.total).toEqual([[164.5]]);
  expect(result.original.formulas.flat().every((formula) => typeof formula === 'string')).toBe(
    true,
  );
  expect(result.original.summaryFormula).toEqual([['SUM(Orders!E2:E4)']]);
  expect(result.original.title).toEqual([['Orders']]);
  expect(result.original.merges).toEqual([
    { startRow: 0, startColumn: 6, endRow: 1, endColumn: 8 },
  ]);
  expect(result.original.styles).toEqual(
    Array.from({ length: 3 }, () => ({ numberFormat: '0.00' })),
  );
  expect(result.afterJSON).toEqual(result.original);
  expect(result.afterBinary).toEqual(result.original);

  const downloads: string[] = [];
  page.on('download', (download) => downloads.push(download.suggestedFilename()));
  await page.locator('#export-xlsx').click();
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(report).toContainText('Formula result requires recalculation');
  await expect(report).toContainText(
    'LibreOffice may save literal booleans as TRUE() or FALSE() formulas',
  );
  expect(downloads).toEqual([]);
  const downloading = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const download = await downloading;
  await download.saveAs(testInfo.outputPath('orders.xlsx'));
});

test('enters, validates and restores the order workload through the editor controls', async ({
  page,
}, testInfo) => {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const empty = createWorkbookFile({
    sheets: [
      { name: 'Orders', rows: 10, columns: 8 },
      { name: 'Summary', rows: 10, columns: 8 },
    ],
  });
  const input = page.locator('#file');
  await input.setInputFiles({
    name: 'Orders.opensheet.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(empty)),
  });
  const orders = page.getByRole('tab', { name: 'Orders', exact: true });
  const summary = page.getByRole('tab', { name: 'Summary', exact: true });
  await expect(orders).toBeVisible();
  const importButton = page.getByRole('button', { name: 'Import file', exact: true });
  await expect(importButton).toBeEnabled();
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  const address = page.getByRole('textbox', { name: 'Cell address' });
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  const select = async (range: string) => {
    await address.fill(range);
    await address.press('Enter');
    await expect(grid).toBeFocused();
  };
  const enter = async (value: string) => {
    await formula.fill(value);
    await formula.press('Enter');
  };
  const total = () =>
    page.evaluate(async () => {
      try {
        return await window.opensheet.getWorkbook().getSheets()[1].range('A1').getValues();
      } catch (error) {
        if ((error as { code?: string }).code === 'REVISION_CONFLICT') return 'retry';
        throw error;
      }
    });
  await orders.click();
  await select('A1');
  await grid.evaluate((element) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData(
      'text/plain',
      [
        'ID\tQuantity\tPrice\tActive\tTotal',
        '0001\t3\t12.5\tTRUE\t=B2*C2',
        '0002\t2\t7.25\tFALSE\t=B3*C3',
        '0003\t1\t100\tTRUE\t=B4*C4',
      ].join('\n'),
    );
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  });
  await expect.poll(() => readForPoll(page, 'A2:E2')).toEqual([['0001', 3, 12.5, true, 37.5]]);
  await summary.click();
  await select('A1');
  await enter('=SUM(Orders!E2:E4)');
  await expect.poll(total).toEqual([[152]]);

  await orders.click();
  await select('B2:B4');
  await (await toolbarTool(page, 'Cell actions')).click();
  await page.getByRole('menuitem', { name: 'Data validation…', exact: true }).click();
  const validation = page.getByRole('dialog', { name: 'Data validation' });
  await expect(validation.getByLabel('Applies to')).toHaveValue('B2:B4');
  await validation.getByLabel('Value', { exact: true }).fill('1');
  await validation.getByRole('button', { name: 'Save rule' }).click();
  await expect(validation).toBeHidden();
  await select('B2');
  await expect(formula).toHaveValue('3');
  const revision = () => page.evaluate(() => window.opensheet.getWorkbook().revision);
  const before = await revision();
  await enter('-1');
  await expect(page.locator('.os-toast')).toContainText('Orders!B2 fails data validation');
  expect(await revision()).toBe(before);
  expect(await total()).toEqual([[152]]);
  await expect(page.getByRole('textbox', { name: 'Unconfirmed draft from Orders!B2' })).toHaveValue(
    '-1',
  );
  await page.getByRole('button', { name: 'Dismiss draft from Orders!B2' }).click();
  await page.locator('#save-dismiss').click();
  await select('B2');
  await enter('4');
  await expect.poll(total).toEqual([[164.5]]);
  await (await toolbarTool(page, 'Undo')).click();
  await expect.poll(total).toEqual([[152]]);
  await (await toolbarTool(page, 'Redo')).click();
  await expect.poll(total).toEqual([[164.5]]);

  await select('D1');
  await workbookTool(page, 'filter-custom');
  const filter = page.getByRole('dialog', { name: 'Custom filter' });
  await filter.getByLabel('Filter range').fill('A1:E4');
  await filter.getByLabel('Header rows').fill('1');
  await filter.getByLabel('Condition 1 column').selectOption('3');
  await filter.getByLabel('Condition 1 operator').selectOption('eq');
  await filter.getByLabel('Condition 1 value type').selectOption('boolean');
  await filter.getByLabel('Condition 1 boolean').selectOption('true');
  await filter.getByRole('button', { name: 'Apply filter' }).click();
  await expect(filter).toBeHidden();
  const hidden = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return book.filteredRows(book.getSheets()[0].id);
    });
  await expect.poll(hidden).toEqual([2]);
  await workbookTool(page, 'clear-filter');
  await expect.poll(hidden).toEqual([]);
  await select('A2:E4');
  await workbookTool(page, 'sort-custom');
  const sort = page.getByRole('dialog', { name: 'Custom sort' });
  await sort.getByLabel('Level 1 column').selectOption('0');
  await sort.getByLabel('Level 1 order').selectOption('desc');
  await sort.getByRole('button', { name: 'Apply sort' }).click();
  await expect(sort).toBeHidden();
  await expect.poll(() => readForPoll(page, 'A2:A4')).toEqual([['0003'], ['0002'], ['0001']]);
  await select('C2:C4');
  await page.getByRole('combobox', { name: 'Number format' }).selectOption('0.00');
  await select('G1');
  await enter('Orders');
  await expect.poll(() => readForPoll(page, 'G1')).toEqual([['Orders']]);
  await select('G1:H1');
  await (await toolbarTool(page, 'Merge')).click();

  const snapshot = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [orders, summary] = book.getSheets();
      return {
        ids: book.getSheets().map((sheet) => sheet.id),
        values: await orders.range('A1:E4').getValues(),
        formulas: await orders.range('E2:E4').getFormulas(),
        summaryFormula: await summary.range('A1').getFormulas(),
        total: await summary.range('A1').getValues(),
        prices: await orders.range('C2:C4').getDisplayValues(),
        title: await orders.range('G1').getValues(),
        merges: book.sheetData(orders.id).merges,
        validation: await orders.getValidationRules(),
      };
    });
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
  const saved = await snapshot();
  expect(saved.values).toEqual([
    ['ID', 'Quantity', 'Price', 'Active', 'Total'],
    ['0003', 1, 100, true, 100],
    ['0002', 2, 7.25, false, 14.5],
    ['0001', 4, 12.5, true, 50],
  ]);
  expect(saved.total).toEqual([[164.5]]);
  expect(saved.prices).toEqual([['100.00'], ['7.25'], ['12.50']]);
  expect(saved.summaryFormula).toEqual([['SUM(Orders!E2:E4)']]);
  expect(saved.merges).toEqual([{ startRow: 0, endRow: 1, startColumn: 6, endColumn: 8 }]);
  expect(saved.validation).toHaveLength(1);
  const backups = [];
  for (const [label, extension] of [
    ['Export JSON', '.opensheet.json'],
    ['Save', '.opensheet'],
  ]) {
    const downloading = page.waitForEvent('download');
    await page.getByRole('button', { name: label, exact: true }).click();
    const download = await downloading;
    expect(download.suggestedFilename().endsWith(extension)).toBe(true);
    const path = testInfo.outputPath(`orders${extension}`);
    await download.saveAs(path);
    backups.push(path);
  }
  for (const path of backups) {
    await orders.click();
    await select('B4');
    await enter('6');
    await expect.poll(total).toEqual([[189.5]]);
    await input.setInputFiles(path);
    await expect.poll(total).toEqual([[164.5]]);
    await expect(importButton).toBeEnabled();
    expect(await snapshot()).toEqual(saved);
    await page.reload();
    await expect(orders).toBeVisible();
    expect(await snapshot()).toEqual(saved);
  }
});
