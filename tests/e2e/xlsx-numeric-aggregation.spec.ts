import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('SUMPRODUCT totals aligned cross-sheet ranges and a named range through history and XLSX', async ({
  page,
}) => {
  const file = JSON.stringify(
    createWorkbookFile({
      sheets: [
        { name: 'Inputs', rows: 100, columns: 2 },
        { name: 'Totals', rows: 2, columns: 1 },
      ],
    }),
  );
  const formulas = [
    'SUMPRODUCT(Inputs!A63:A66,Inputs!B63:B66)',
    'SUMPRODUCT(Quantity,Inputs!B63:B66)',
  ];
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ file, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(file);
      const book = app.getWorkbook();
      const [inputs, totals] = book.getSheets();
      await inputs.range('A63:B66').setValues([
        [3, 8],
        [2, 4],
        ['7', 9],
        [-2, 5],
      ]);
      await book.setNamedRanges([
        {
          id: 'quantity',
          name: 'Quantity',
          scopeSheetId: null,
          target: { sheetId: inputs.id, range: inputs.range('A63:A66').bounds },
        },
      ]);
      const results = totals.range('A1:A2');
      const read = async () => (await results.getValues()).flat();
      await results.setFormulas(formulas.map((formula) => [formula]));
      const initial = await read();
      await inputs.range('A65').setValues([[4]]);
      const quantity = await read();
      await inputs.range('B66').setValues([[3]]);
      const price = await read();
      await book.undo();
      const undonePrice = await read();
      await book.undo();
      const undoneQuantity = await read();
      await book.redo();
      await book.redo();
      await app.open(book.id);
      const reopened = await app.getWorkbook().getSheets()[1].range('A1:A2').getValues();
      return { id: book.id, initial, quantity, price, undonePrice, undoneQuantity, reopened };
    },
    { file, formulas },
  );
  expect(history).toEqual({
    id: expect.any(String),
    initial: [22, 22],
    quantity: [58, 58],
    price: [62, 62],
    undonePrice: [58, 58],
    undoneQuantity: [22, 22],
    reopened: [[62], [62]],
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const downloaded = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await downloaded).path());
  const xlsx = XLSX.read(bytes, { xlfn: true, sheetStubs: true });
  expect([xlsx.Sheets.Totals.A1.f, xlsx.Sheets.Totals.A2.f]).toEqual(formulas);
  expect(xlsx.Workbook?.Names?.some(({ Name }) => Name === 'Quantity')).toBe(true);

  await page.locator('#file').setInputFiles({
    name: 'sumproduct.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.id);
  const roundTrip = await page.evaluate(async () => {
    const [inputs, totals] = window.opensheet.getWorkbook().getSheets();
    const totalsRange = totals.range('A1:A2');
    const imported = await totalsRange.getValues();
    await inputs.range('B63').setValues([[10]]);
    return { imported, recalculated: await totalsRange.getValues() };
  });
  expect(roundTrip).toEqual({ imported: [[62], [62]], recalculated: [[68], [68]] });
});

test('PRODUCT and SUMSQ recalculate across sheets, history and XLSX', async ({ page }) => {
  const formulas = ['PRODUCT(Inputs!A63:A66,2)', 'SUMSQ(Inputs!A63:A66)'];
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Inputs', rows: 100 }, { name: 'Totals' }] }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ snapshot, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [inputs, totals] = book.getSheets();
      const results = totals.range('A1:A2');
      const read = async () => (await results.getValues()).flat();
      await inputs.range('A63:A66').setValues([[3], ['7'], [-2], [true]]);
      await results.setFormulas(formulas.map((formula) => [formula]));
      const initial = await read();
      await inputs.range('A65').setValues([[4]]);
      const edited = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      await app.open(book.id);
      const reopened = app.getWorkbook().getSheets()[1].range('A1:A2');
      return {
        initial,
        edited,
        undone,
        reopened: (await reopened.getValues()).flat(),
        id: book.id,
      };
    },
    { snapshot, formulas },
  );
  expect(history).toEqual({
    initial: [-12, 13],
    edited: [24, 25],
    undone: [-12, 13],
    reopened: [24, 25],
    id: expect.any(String),
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const totals = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Totals;
  expect([totals.A1.f, totals.A2.f]).toEqual(formulas);

  await page.locator('#file').setInputFiles({
    name: 'numeric-aggregation.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.id);
  await report.getByRole('button', { name: 'Close dialog' }).click();
  const roundTrip = await page.evaluate(async () => {
    const [inputs, totals] = window.opensheet.getWorkbook().getSheets();
    const results = totals.range('A1:A2');
    const imported = (await results.getValues()).flat();
    await inputs.range('A63').setValues([[5]]);
    return { imported, changed: (await results.getValues()).flat() };
  });
  expect(roundTrip).toEqual({ imported: [24, 25], changed: [40, 41] });
});

test('integer formulas follow cross-sheet edits, history and XLSX reimport', async ({ page }) => {
  const formulas = [
    'GCD(Inputs!A63:A66)',
    'LCM(Inputs!A63:A66)',
    'QUOTIENT(Inputs!A64,Inputs!A63)',
  ];
  const file = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Inputs', rows: 100 }, { name: 'Totals' }] }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ file, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(file);
      const book = app.getWorkbook();
      const [inputs, totals] = book.getSheets();
      const results = totals.range('A1:A3');
      const read = async () => (await results.getValues()).flat();
      await inputs.range('A63:A66').setValues([[24], [36], ['7'], [null]]);
      await results.setFormulas(formulas.map((formula) => [formula]));
      const initial = await read();
      await inputs.range('A63').setValues([[18]]);
      const edited = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      await app.open(book.id);
      return {
        id: book.id,
        initial,
        edited,
        undone,
        reopened: (await app.getWorkbook().getSheets()[1].range('A1:A3').getValues()).flat(),
      };
    },
    { file, formulas },
  );
  expect(history).toEqual({
    id: expect.any(String),
    initial: [12, 72, 1],
    edited: [18, 36, 2],
    undone: [12, 72, 1],
    reopened: [18, 36, 2],
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const totals = XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Totals;
  expect([totals.A1.f, totals.A2.f, totals.A3.f]).toEqual(formulas);
  await page.locator('#file').setInputFiles({
    name: 'integer-arithmetic.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.id);
  await expect(report).toContainText('0 approximations · 0 omitted features · 0 blocked features');
  await report.getByRole('button', { name: 'Close dialog' }).click();
  const roundTrip = await page.evaluate(async () => {
    const [inputs, totals] = window.opensheet.getWorkbook().getSheets();
    const results = totals.range('A1:A3');
    const imported = (await results.getValues()).flat();
    await inputs.range('A63').setValues([[0]]);
    return { imported, changed: (await results.getValues()).flat() };
  });
  expect(roundTrip).toEqual({
    imported: [18, 36, 2],
    changed: [36, 0, { error: '#DIV/0!' }],
  });
});

test('factorials and combinations recalculate after edits, reopen and XLSX conversion', async ({
  page,
}) => {
  const formulas = [
    'FACT(Inputs!A63)',
    'FACTDOUBLE(Inputs!A63)',
    'COMBIN(Inputs!A63,3)',
    'COMBINA(2,Inputs!A63)',
  ];
  const file = JSON.stringify(
    createWorkbookFile({
      sheets: [
        { name: 'Inputs', rows: 100 },
        { name: 'Totals', rows: formulas.length, columns: 1 },
      ],
    }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ file, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(file);
      const book = app.getWorkbook();
      const [inputs, totals] = book.getSheets();
      const results = totals.range('A1:A4');
      await inputs.range('A63').setValues([[5.5]]);
      await results.setFormulas(formulas.map((formula) => [formula]));
      const initial = (await results.getValues()).flat();
      await inputs.range('A63').setValues([[7]]);
      const edited = (await results.getValues()).flat();
      await book.undo();
      const undone = (await results.getValues()).flat();
      await book.redo();
      await app.open(book.id);
      return {
        id: book.id,
        initial,
        edited,
        undone,
        reopened: (await app.getWorkbook().getSheets()[1].range('A1:A4').getValues()).flat(),
      };
    },
    { file, formulas },
  );
  expect(history).toEqual({
    id: expect.any(String),
    initial: [120, 15, 10, 6],
    edited: [5040, 105, 35, 8],
    undone: [120, 15, 10, 6],
    reopened: [5040, 105, 35, 8],
  });

  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.getByText(/Totals: A4: Some spreadsheet applications calculate COMBINA/);
  await page.locator('#export-xlsx').click();
  await expect(warning).toBeVisible();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const bytes = readFileSync(await (await download).path());
  const totals = XLSX.read(bytes, { xlfn: true }).Sheets.Totals;
  expect([totals.A1.f, totals.A2.f, totals.A3.f, totals.A4.f]).toEqual([
    ...formulas.slice(0, 3),
    '_xlfn.COMBINA(2,Inputs!A63)',
  ]);

  await page.locator('#file').setInputFiles({
    name: 'combinatorics.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(warning).toBeVisible();
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.id);
  const roundTrip = await page.evaluate(async () => {
    const [inputs, totals] = window.opensheet.getWorkbook().getSheets();
    const results = totals.range('A1:A4');
    const imported = (await results.getValues()).flat();
    await inputs.range('A63').setValues([[2]]);
    return { imported, changed: (await results.getValues()).flat() };
  });
  expect(roundTrip).toEqual({
    imported: [5040, 105, 35, 8],
    changed: [2, 2, { error: '#NUM!' }, 3],
  });
});
