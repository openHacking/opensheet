import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('scalar math recalculates through edits, history, reopen and XLSX round trips', async ({
  page,
}) => {
  const formulas = [
    "SQRT('Inputs'!A1)",
    "SIGN('Inputs'!A1)",
    "EXP('Inputs'!C1)",
    "LN(EXP('Inputs'!C1))",
    'LOG10(0.01)',
    "LOG('Inputs'!A1,'Inputs'!B1)",
    "IFERROR(EXP('Inputs'!C1),42)",
    'LOG(1000,)',
    'LOG(1000)',
  ];
  const numberError = { error: '#NUM!' };
  const initial = [[4], [1], [1], [0], [-2], [4], [1], [numberError], [3]];
  const invalid = [
    [numberError],
    [-1],
    [numberError],
    [numberError],
    [-2],
    [numberError],
    [42],
    [numberError],
    [3],
  ];
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Inputs' }, { name: 'Math' }] }),
  );

  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ snapshot, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [inputs, math] = book.getSheets();
      const source = inputs.range('A1:C1');
      const results = math.range('A1:A9');
      await source.setValues([[16, 2, 0]]);
      await results.setFormulas(formulas.map((formula) => [formula]));
      const initial = await results.getValues();
      await source.setValues([[-4, 1, 710]]);
      const edited = await results.getValues();
      const undo = await book.undo();
      const undone = await results.getValues();
      const redo = await book.redo();
      await app.open(book.id);
      const reopened = app.getWorkbook().getSheets()[1].range('A1:A9');
      return {
        initial,
        edited,
        undo,
        undone,
        redo,
        reopened: await reopened.getValues(),
        formulas: await reopened.getFormulas(),
        sourceWorkbook: book.id,
      };
    },
    { snapshot, formulas },
  );

  expect(history).toEqual({
    initial,
    edited: invalid,
    undo: true,
    undone: initial,
    redo: true,
    reopened: invalid,
    formulas: formulas.map((formula) => [formula]),
    sourceWorkbook: expect.any(String),
  });
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const output = readFileSync(await (await download).path());
  const parsed = XLSX.read(output, { xlfn: true, sheetStubs: true }).Sheets.Math;
  expect(formulas.map((_, index) => parsed[`A${index + 1}`]?.f)).toEqual(formulas);

  await page.locator('#file').setInputFiles({
    name: 'scalar-math.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: output,
  });
  await page.waitForFunction(
    (id) => window.opensheet.getWorkbook().id !== id,
    history.sourceWorkbook,
  );
  await expect(report).toContainText('0 approximations · 0 omitted features · 0 blocked features');
  await report.getByRole('button', { name: 'Close dialog' }).click();
  const reimported = await page.evaluate(async () => {
    const [inputs, math] = window.opensheet.getWorkbook().getSheets();
    const results = math.range('A1:A9');
    const preserved = await results.getValues();
    await inputs.range('A1:C1').setValues([[0.25, 0.5, 0]]);
    return { preserved, changed: await results.getValues(), formulas: await results.getFormulas() };
  });
  expect(reimported).toEqual({
    preserved: invalid,
    changed: [[0.5], [1], [1], [0], [-2], [2], [1], [numberError], [3]],
    formulas: formulas.map((formula) => [formula]),
  });
});
