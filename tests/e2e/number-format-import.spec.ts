import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';

test('imports exponential formats and applies the scientific preset to a formula', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles({
    name: 'exponential.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync('benchmarks/numeric-format-exponential-2026-12-03.1900.xlsx'),
  });
  await expect(page.getByRole('tab', { name: 'Numbers', exact: true })).toBeVisible();
  const picker = page.getByRole('combobox', { name: 'Number format' });
  await expect(picker).toHaveValue('0.00E+00');
  const imported = await page.evaluate(async () => {
    const app = window.opensheet;
    const sheet = app.getWorkbook().getSheets()[0];
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A13').bounds });
    return await sheet.range('A13').getDisplayValues();
  });
  await expect(picker).toHaveValue('0.00E+00');
  expect(imported).toEqual([['1.20e+03']]);
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('B1').setFormulas([['A1/2']]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('B1').bounds });
    return book.revision;
  });
  await expect(picker).toHaveValue('General');
  await picker.selectOption({ label: 'Scientific' });
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBeGreaterThan(revision);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const formula = book.getSheets()[0].range('B1');
    const { text } = await app.getGrid()!.copyClipboard();
    await book.undo();
    const undone = await formula.getDisplayValues();
    await book.redo();
    await app.open(book.id);
    const reopened = app.getWorkbook().getSheets()[0].range('B1');
    return {
      text,
      undone,
      display: await reopened.getDisplayValues(),
      value: await reopened.getValues(),
    };
  });
  expect(result).toEqual({
    text: '6.10E+06',
    undone: [['6100000']],
    display: [['6.10E+06']],
    value: [[6100000]],
  });
});

test('imports durations and applies the duration preset to a total above 24 hours', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles({
    name: 'durations.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync('benchmarks/datetime-format-elapsed-2026-12-03.1904.xlsx'),
  });
  await expect(page.getByRole('tab', { name: 'Durations', exact: true })).toBeVisible();
  const picker = page.getByRole('combobox', { name: 'Number format' });
  await expect(picker).toHaveValue('[h]:mm:ss');
  const baseline = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const total = sheet.range('C1');
    await sheet.range('B1:B2').setValues([[1.25], [0.5]]);
    await total.setFormulas([['SUM(B1:B2)']]);
    app.selection.set({ sheetId: sheet.id, ...total.bounds });
    return {
      imported: await sheet.range('A1:A2').getDisplayValues(),
      revision: book.revision,
    };
  });
  expect(baseline.imported).toEqual([['30:00:00'], ['42:00:00']]);
  await expect(picker).toHaveValue('General');
  await picker.selectOption({ label: 'Duration' });
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBeGreaterThan(baseline.revision);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const total = book.getSheets()[0].range('C1');
    const value = await total.getValues();
    const display = await total.getDisplayValues();
    const { text } = await app.getGrid()!.copyClipboard();
    await book.undo();
    const undone = await total.getDisplayValues();
    await book.redo();
    await app.open(book.id);
    const reopened = app.getWorkbook().getSheets()[0].range('C1');
    return { value, display, text, undone, reopened: await reopened.getDisplayValues() };
  });
  expect(result).toEqual({
    value: [[1.75]],
    display: [['42:00:00']],
    text: '42:00:00',
    undone: [['1.75']],
    reopened: [['42:00:00']],
  });
});

test('imports and applies sectional currency formats without changing numeric inputs', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles({
    name: 'sectional-currency.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync('benchmarks/numeric-format-sections-2026-12-03.1900.xlsx'),
  });
  await expect(page.getByRole('tab', { name: 'Numbers', exact: true })).toBeVisible();
  const picker = page.getByRole('combobox', { name: 'Number format' });
  await expect(picker).toHaveValue('$#,##0.00;($#,##0.00);"—"');
  const baseline = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('C1:C3').setValues([[-12.5], [25], [0]]);
    await sheet.range('D1').setFormulas([['SUM(C1:C3)']]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('C1:C3').bounds });
    return { imported: await sheet.range('A1:A3').getDisplayValues(), revision: book.revision };
  });
  expect(baseline.imported).toEqual([['($1,234.56)'], ['$1,234.56'], ['—']]);
  await picker.selectOption({ label: 'Currency (parentheses)' });
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBeGreaterThan(baseline.revision);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const display = await sheet.range('C1:C3').getDisplayValues();
    const sum = await sheet.range('D1').getValues();
    const { text } = await app.getGrid()!.copyClipboard();
    await book.undo();
    const undone = await sheet.range('C1:C3').getDisplayValues();
    await book.redo();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return {
      display,
      sum,
      lines: text.split(/\r?\n/),
      undone,
      reopened: await reopened.range('C1:C3').getDisplayValues(),
    };
  });
  expect(result.display).toEqual([['($12.50)'], ['$25.00'], ['—']]);
  expect(result.lines).toEqual(['($12.50)', '$25.00', '—']);
  expect(result.sum).toEqual([[12.5]]);
  expect(result.undone).toEqual([['-12.5'], ['25'], ['0']]);
  expect(result.reopened).toEqual(result.display);
});

test('warns about unsupported numeric display and retains the XLSX format code', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbook = {
    SheetNames: ['Data'],
    Sheets: { Data: { A1: { t: 'n', v: 1234, z: '0.##E+00' }, '!ref': 'A1' } },
  };
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  const upload = () =>
    page.locator('#file').setInputFiles({
      name: 'format.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: bytes,
    });
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Number format is retained but may display approximately');
  await expect(page.getByRole('tab', { name: 'Data', exact: true })).toHaveCount(0);
  await dialog.getByRole('button', { name: 'Close dialog' }).click();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await upload();
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Data', exact: true })).toBeVisible();
  const picker = page.getByRole('combobox', { name: 'Number format' });
  await expect(picker).toHaveValue('custom');
  await expect(picker).toHaveAttribute('title', '0.##E+00');
  const detail = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook(),
      sheet = book.getSheets()[0];
    const cell = await book.getCell(sheet.id, 0, 0);
    return { value: await sheet.range('A1').getValues(), format: cell?.numberFormat };
  });
  expect(detail).toEqual({ value: [[1234]], format: '0.##E+00' });

  const revision = () => page.evaluate(() => window.opensheet.getWorkbook().revision);
  const before = await revision();
  const open = async () => {
    await picker.selectOption({ label: 'Custom format…' });
    return page.getByRole('dialog', { name: 'Custom number format — A1' });
  };
  const unchanged = await open();
  await expect(unchanged.getByLabel('Format code')).toHaveValue(detail.format!);
  await unchanged.getByRole('button', { name: 'Apply' }).click();
  await expect(unchanged).toBeHidden();
  expect(await revision()).toBe(before);

  const edit = await open();
  await edit.getByLabel('Format code').fill('0.000E+00');
  await expect(edit.getByLabel('Format preview')).toHaveText('Preview: 1.234E+03');
  await edit.getByRole('button', { name: 'Apply' }).click();
  await expect(edit).toBeHidden();
  expect(await revision()).toBe(before + 1);
  expect(
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const cell = await book.getCell(sheet.id, 0, 0);
      return {
        legacyFormat: cell?.numberFormat,
        styleFormat: book.getStyle(cell?.styleId).numberFormat,
        display: await sheet.range('A1').getDisplayValues(),
      };
    }),
  ).toEqual({ styleFormat: '0.000E+00', display: [['1.234E+03']] });
});

test('imports common slash date-time formats without losing the displayed time', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbook = {
    SheetNames: ['Dates'],
    Sheets: { Dates: { A1: { t: 'n', v: 45293.5, z: 'm/d/yy h:mm' }, '!ref': 'A1' } },
  };
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  await page.locator('#file').setInputFiles({
    name: 'dates.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(page.getByRole('tab', { name: 'Dates', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook(),
      sheet = book.getSheets()[0];
    const before = await sheet.range('A1').getDisplayValues();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return {
      before,
      after: await sheet.range('A1').getDisplayValues(),
      values: await sheet.range('A1').getValues(),
    };
  });
  expect(result).toEqual({
    before: [['1/2/24 12:00']],
    after: [['1/2/24 12:00']],
    values: [[45293.5]],
  });
});

test('imports and reopens negative currency with its sign before the currency symbol', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const workbook = {
    SheetNames: ['Currency'],
    Sheets: {
      Currency: {
        A1: { t: 'n', v: -1234.56, z: '$#,##0.00' },
        A2: { t: 'n', v: 1234.56, z: '$#,##0.00' },
        '!ref': 'A1:A2',
      },
    },
  };
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  await page.locator('#file').setInputFiles({
    name: 'currency.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  await expect(page.getByRole('tab', { name: 'Currency', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    const before = await sheet.range('A1:A2').getDisplayValues();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return {
      before,
      after: await sheet.range('A1:A2').getDisplayValues(),
      values: await sheet.range('A1:A2').getValues(),
      format: (await book.getCell(sheet.id, 0, 0))?.numberFormat,
    };
  });
  expect(result).toEqual({
    before: [['-$1,234.56'], ['$1,234.56']],
    after: [['-$1,234.56'], ['$1,234.56']],
    values: [[-1234.56], [1234.56]],
    format: '$#,##0.00',
  });
});
