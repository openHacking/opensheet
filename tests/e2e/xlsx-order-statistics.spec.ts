import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('median and kth values recalculate through edits, reopen and XLSX', async ({ page }) => {
  const formulas = [
    'MEDIAN(Inputs!A63:B67)',
    'LARGE(Scores,Inputs!D65)',
    'SMALL(Inputs!B67:A63,4)',
    'MEDIAN("7",Inputs!A65,1)',
    'LARGE(Inputs!A63:B67,100)',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100, columns: 4 },
      { name: 'Summary', columns: 5 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'order-statistics-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('order-statistics-inputs');

  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, summary] = book.getSheets();
    const scores = inputs.range('A63:B67');
    await scores.setValues([
      [5, 8],
      [5, '5'],
      [10, true],
      [0, null],
      [-2, 8],
    ]);
    await inputs.range('D65').setValues([[2]]);
    await book.setNamedRanges([
      {
        id: 'scores',
        name: 'Scores',
        scopeSheetId: null,
        target: { sheetId: inputs.id, range: scores.bounds },
      },
    ]);
    const output = summary.range('A1:E1');
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await inputs.range('A64').setValues([[20]]);
    const edited = await output.getValues();
    await book.undo();
    const undone = await output.getValues();
    await book.redo();
    await app.open(book.id);
    return {
      initial,
      edited,
      undone,
      reopened: await app.getWorkbook().getSheets()[1].range('A1:E1').getValues(),
    };
  }, formulas);
  const missing = { error: '#NUM!' };
  const initial = [[5, 8, 5, 7, missing]];
  const edited = [[8, 10, 8, 7, missing]];
  expect(history).toEqual({ initial, edited, undone: initial, reopened: edited });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Summary: D1: Spreadsheet applications may handle text/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const saved = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Summary;
  expect(['A1', 'B1', 'C1', 'D1', 'E1'].map((address) => saved[address].f)).toEqual(formulas);
  await page.locator('#file').setInputFiles({
    name: 'order-statistics.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('order-statistics');
  const roundTrip = await page.evaluate(async () => {
    const [inputs, summary] = window.opensheet.getWorkbook().getSheets();
    const output = summary.range('A1:E1');
    const imported = await output.getValues();
    await inputs.range('A65').setValues([[6]]);
    return { imported, changed: await output.getValues() };
  });
  expect(roundTrip).toEqual({ imported: edited, changed: [[6, 8, 6, 6, missing]] });
});
