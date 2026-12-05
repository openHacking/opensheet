import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { createWorkbookFile } from '@opensheetjs/core';

test('overflow formula survives copy, row insertion, history and reopen', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    let sheet = await book.addSheet('Overflow', { rows: 5, columns: 2 });
    await sheet.range('A1:A2').setValues([[5], [9]]);
    await sheet.range('B1').setFormulas([['IFERROR(1e309,A1)']]);
    const initial = await sheet.range('B1').getValues();
    await sheet.range('B1').copyTo('B2');
    const copied = await sheet.range('B2').getValues();
    const copiedFormula = await sheet.range('B2').getFormulas();
    await sheet.insertRows(0);
    const inserted = await sheet.range('B3').getValues();
    await book.undo();
    const undone = await sheet.range('B2').getValues();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheetByName('Overflow')!;
    return {
      initial,
      copied,
      copiedFormula,
      inserted,
      undone,
      reopened: await sheet.range('B3').getValues(),
      formula: await sheet.range('B3').getFormulas(),
    };
  });
  expect(result.initial).toEqual([[5]]);
  for (const phase of [result.copied, result.inserted, result.undone, result.reopened])
    expect(phase).toEqual([[9]]);
  expect(result.copiedFormula[0][0]).toContain('#NUM!');
  expect(result.formula[0][0]).toContain('#NUM!');
});

test('XLSX export retains numeric errors, fallback values and lazy branches', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const file = createWorkbookFile({ sheets: [{ name: 'Overflow', rows: 5, columns: 2 }] });
  await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const [sheet] = app.getWorkbook().getSheets();
    await sheet.range('A1').setValues([[5]]);
    await sheet
      .range('B1:B3')
      .setFormulas([['MAX(-1e309,2)'], ['IFERROR(1e309,A1)'], ['IF(A1>0,A1,1e309)']]);
  }, JSON.stringify(file));

  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const downloading = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const output = readFileSync(await (await downloading).path());
  const parsed = XLSX.read(output, { sheetStubs: true }).Sheets.Overflow;
  expect([parsed.B1.f, parsed.B2.f, parsed.B3.f]).toEqual([
    'MAX(-#NUM!,2)',
    'IFERROR(#NUM!,A1)',
    'IF(A1>0,A1,#NUM!)',
  ]);
  const previous = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [[formula]] = await book.getSheets()[0].range('B2').getFormulas();
    return { id: book.id, formula };
  });
  expect(previous.formula).toContain('1e309');
  await page.locator('#file').setInputFiles({
    name: 'overflow.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: output,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, previous.id);
  await expect(review).toContainText('0 approximations · 0 omitted features · 0 blocked features');
  await review.getByRole('button', { name: 'Close dialog' }).click();

  const phases = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const results = sheet.range('B1:B3');
    const initial = await results.getValues();
    await sheet.range('A1').setValues([[-1]]);
    const edited = await results.getValues();
    await book.undo();
    const undone = await results.getValues();
    await book.redo();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return { initial, edited, undone, reopened: await reopened.range('B1:B3').getValues() };
  });
  const num = { error: '#NUM!' };
  expect(phases).toEqual({
    initial: [[num], [5], [5]],
    edited: [[num], [-1], [num]],
    undone: [[num], [5], [5]],
    reopened: [[num], [-1], [num]],
  });
});
