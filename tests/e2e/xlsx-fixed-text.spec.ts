import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('fixed decimal and currency text recalculate through history, reopen and XLSX', async ({
  page,
}) => {
  const formulas = [
    'FIXED(Inputs!A65)',
    'FIXED(Inputs!A65,,TRUE)',
    'DOLLAR(Inputs!A65)',
    'DOLLAR(Inputs!A65,-2)',
  ];
  const file = createWorkbookFile({
    sheets: [
      { name: 'Inputs', rows: 100 },
      { name: 'Amounts', columns: 4 },
    ],
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbookName = page.getByRole('textbox', { name: 'Workbook name' });
  await page.locator('#file').setInputFiles({
    name: 'amount-inputs.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(file)),
  });
  await expect(workbookName).toHaveValue('amount-inputs');
  const history = await page.evaluate(async (formulas) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [inputs, amounts] = book.getSheets();
    const source = inputs.range('A65');
    const output = amounts.range('A1:D1');
    await source.setValues([[999.995]]);
    await output.setFormulas([formulas]);
    const initial = await output.getValues();
    await source.setValues([[-1450.125]]);
    const edited = await output.getValues();
    await book.undo();
    const undone = await output.getValues();
    await book.redo();
    await app.open(book.id);
    const [reopenedInputs, reopenedAmounts] = app.getWorkbook().getSheets();
    return {
      initial,
      edited,
      undone,
      reopened: await reopenedAmounts.range('A1:D1').getValues(),
      input: await reopenedInputs.range('A65').getValues(),
    };
  }, formulas);
  const initial = [['1,000.00', '1000', '$1,000.00', '$1,000']];
  const edited = [['-1,450.13', '-1450', '($1,450.13)', '($1,500)']];
  expect(history).toEqual({
    initial,
    edited,
    undone: initial,
    reopened: edited,
    input: [[-1450.125]],
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Amounts: A1: FIXED and DOLLAR produce US-formatted text/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const saved = XLSX.read(bytes, { xlfn: true }).Sheets;
  expect(['A1', 'B1', 'C1', 'D1'].map((address) => saved.Amounts[address].f)).toEqual(formulas);
  expect(saved.Inputs.A65.v).toBe(-1450.125);
  await page.locator('#file').setInputFiles({
    name: 'formatted-amounts.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(workbookName).toHaveValue('formatted-amounts');
  const roundTrip = await page.evaluate(async () => {
    const [inputs, amounts] = window.opensheet.getWorkbook().getSheets();
    const output = amounts.range('A1:D1');
    const imported = await output.getValues();
    await inputs.range('A65').setValues([[-0.004]]);
    return { imported, changed: await output.getValues() };
  });
  expect(roundTrip).toEqual({ imported: edited, changed: [['0.00', '0', '$0.00', '$0']] });
});
