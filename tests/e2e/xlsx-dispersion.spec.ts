import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('variance and standard deviation follow cross-sheet edits through history and XLSX', async ({
  page,
}) => {
  const data = 'Inputs!A63:A67';
  const formulas = [
    `VAR.P(${data})`,
    'VAR.S(Scores)',
    'STDEV.P(Inputs!A67:A63)',
    'STDEV.S(Scores)',
    `VARP(${data})`,
    'VAR(Scores)',
    `STDEVP(${data})`,
    'STDEV(Scores)',
    'VAR.P("4",2)',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100, columns: 1 },
      { name: 'Summary', columns: 9 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'dispersion-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('dispersion-inputs');

  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, summary] = book.getSheets();
    const scores = inputs.range('A63:A67');
    await scores.setValues([[2], [null], [true], ['8'], [8]]);
    await book.setNamedRanges([
      {
        id: 'scores',
        name: 'Scores',
        scopeSheetId: null,
        target: { sheetId: inputs.id, range: scores.bounds },
      },
    ]);
    const output = summary.range('A1:I1');
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await inputs.range('A67').setValues([[6]]);
    const edited = await output.getValues();
    await book.undo();
    const undone = await output.getValues();
    await book.redo();
    await app.open(book.id);
    return {
      initial,
      edited,
      undone,
      reopened: await app.getWorkbook().getSheets()[1].range('A1:I1').getValues(),
    };
  }, formulas);
  const initial = [[9, 18, 3, Math.sqrt(18), 9, 18, 3, Math.sqrt(18), 1]];
  const edited = [[4, 8, 2, Math.sqrt(8), 4, 8, 2, Math.sqrt(8), 1]];
  expect(history).toEqual({ initial, edited, undone: initial, reopened: edited });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Summary: I1: Spreadsheet applications may handle text/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const saved = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Summary;
  const spellings = formulas.map(
    (formula, index) => (index < 4 || index === 8 ? '_xlfn.' : '') + formula,
  );
  expect(Array.from('ABCDEFGHI', (column) => saved[`${column}1`].f)).toEqual(spellings);

  await page.locator('#file').setInputFiles({
    name: 'dispersion.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('dispersion');
  const roundTrip = await page.evaluate(async () => {
    const [inputs, summary] = window.opensheet.getWorkbook().getSheets();
    const output = summary.range('A1:I1');
    const imported = await output.getValues();
    await inputs.range('A63').setValues([[0]]);
    return { imported, changed: await output.getValues(), formulas: await output.getFormulas() };
  });
  expect(roundTrip).toEqual({ imported: edited, changed: initial, formulas: [formulas] });
});
