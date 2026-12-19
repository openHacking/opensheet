import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('ranking recalculates tied scores through history, reopen and XLSX', async ({ page }) => {
  const formulas = [
    'RANK(Inputs!D65,Inputs!A63:B67)',
    'RANK.EQ(Inputs!D65,Inputs!A63:B67,-1)',
    'RANK.AVG(Inputs!D65,Scores,)',
    'RANK.AVG(Inputs!D65,Inputs!A63:B67,1)',
    'RANK(1,TRUE)',
    'RANK(4,Inputs!A63:B67)',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100, columns: 4 },
      { name: 'Ranks', columns: 6 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'rank-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('rank-inputs');
  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, ranks] = book.getSheets();
    const scores = inputs.range('A63:B67');
    await scores.setValues([
      [5, 8],
      [5, '5'],
      [10, true],
      [0, null],
      [-2, 8],
    ]);
    await inputs.range('D65').setValues([[5]]);
    await book.setNamedRanges([
      {
        id: 'scores',
        name: 'Scores',
        scopeSheetId: null,
        target: { sheetId: inputs.id, range: scores.bounds },
      },
    ]);
    const output = ranks.range('A1:F1');
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await inputs.range('A65').setValues([[5]]);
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
  const missing = { error: '#N/A' };
  const initial = [[4, 3, 4.5, 3.5, missing, missing]];
  const edited = [[3, 3, 4, 4, missing, missing]];
  expect(history).toEqual({ initial, edited, undone: initial, reopened: edited });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Ranks: E1: Spreadsheet applications may rank logical values/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const saved = XLSX.read(bytes, { xlfn: true }).Sheets.Ranks;
  expect(['A1', 'B1', 'C1', 'D1', 'E1', 'F1'].map((address) => saved[address].f)).toEqual(
    formulas.map((formula) => (formula.startsWith('RANK.') ? `_xlfn.${formula}` : formula)),
  );
  await page.locator('#file').setInputFiles({
    name: 'ranked.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('ranked');
  const roundTrip = await page.evaluate(async () => {
    const [inputs, ranks] = window.opensheet.getWorkbook().getSheets();
    const output = ranks.range('A1:F1');
    const imported = await output.getValues();
    await inputs.range('A66').setValues([[4]]);
    return { imported, changed: await output.getValues() };
  });
  expect(roundTrip).toEqual({ imported: edited, changed: [[3, 3, 4, 4, missing, 6]] });
});
