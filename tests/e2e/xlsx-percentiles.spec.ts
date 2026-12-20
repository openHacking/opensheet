import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('percentiles and quartiles recalculate through history, reopen and XLSX', async ({ page }) => {
  const formulas = [
    'PERCENTILE.INC(Inputs!A63:B65,0.25)',
    'PERCENTILE.EXC(Scores,0.25)',
    'PERCENTILE(Inputs!B65:A63,0.75)',
    'QUARTILE.INC(Scores,3)',
    'QUARTILE.EXC(Scores,3)',
    'QUARTILE(Scores,2)',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100, columns: 2 },
      { name: 'Summary', columns: 6 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'percentile-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('percentile-inputs');

  const initial = [[6, 2, 18, 18, 22, 12]];
  const edited = [[8, 4, 24, 24, 28, 16]];
  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, summary] = book.getSheets();
    const scores = inputs.range('A63:B65');
    await scores.setValues([
      [0, 8],
      [16, 24],
      [true, '32'],
    ]);
    await book.setNamedRanges([
      {
        id: 'scores',
        name: 'Scores',
        scopeSheetId: null,
        target: { sheetId: inputs.id, range: scores.bounds },
      },
    ]);
    const output = summary.range('A1:F1');
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await inputs.range('A65').setValues([[32]]);
    const edited = await output.getValues();
    await book.undo();
    const undone = await output.getValues();
    await book.redo();
    await app.open(book.id);
    return {
      initial,
      edited,
      undone,
      reopened: await app.getWorkbook().getSheets()[1].range('A1:F1').getValues(),
    };
  }, formulas);
  expect(history).toEqual({ initial, edited, undone: initial, reopened: edited });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Summary: B1: Spreadsheet applications may handle exclusive/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const saved = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Summary;
  expect(Array.from('ABCDEF', (column) => saved[`${column}1`].f)).toEqual(
    formulas.map((formula, index) => (index === 2 || index === 5 ? '' : '_xlfn.') + formula),
  );

  await page.locator('#file').setInputFiles({
    name: 'percentiles.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('percentiles');
  const imported = await page.evaluate(async () => {
    const [inputs, summary] = window.opensheet.getWorkbook().getSheets();
    const output = summary.range('A1:F1');
    const before = await output.getValues();
    await inputs.range('A65').setValues([['32']]);
    return { before, after: await output.getValues(), formulas: await output.getFormulas() };
  });
  expect(imported).toEqual({ before: edited, after: initial, formulas: [formulas] });
});
