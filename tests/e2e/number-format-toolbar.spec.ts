import { expect, test, type Page } from '@playwright/test';
import { writeFileSync } from 'node:fs';
import { fromSheetJSWithRules, writeXlsx } from '@opensheetjs/adapter-sheetjs';
import { FileReader } from '@opensheetjs/core';
import { exportPrint } from '@opensheetjs/formats';
import * as XLSX from 'xlsx';

const picker = (page: Page) => page.getByRole('combobox', { name: 'Number format' });
const select = (page: Page, ref: string) =>
  page.evaluate((address) => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range(address).bounds });
  }, ref);

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.loadJSON(createWorkbookFile({ sheets: [{ name: 'Formats', rows: 80, columns: 4 }] }));
    const [sheet] = app.getWorkbook().getSheets();
    await sheet.range('A1:B1').setValues([[45293.5, 0.25]]);
    await sheet.range('A1').setStyle({ numberFormat: '0.00', bold: true });
    await sheet.range('B1').setStyle({ numberFormat: '0.0%' });
    await sheet.range('A66').setStyle({ numberFormat: '$#,##0.00' });
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
    await app.getGrid()!.ready();
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
});

test('shows the selected format and applies time presets with history and read-only support', async ({
  page,
}) => {
  const format = picker(page);
  await expect(format).toHaveValue('0.00');
  await select(page, 'B1');
  await expect(format).toHaveValue('0.0%');
  await select(page, 'A1:B1');
  await expect(format).toHaveValue('');
  await format.focus();
  const revision = () => page.evaluate(() => window.opensheet.getWorkbook().revision);
  const before = await revision();
  await format.selectOption({ label: 'Time' });
  await expect.poll(revision).toBeGreaterThan(before);
  await expect(format).toBeFocused();
  await select(page, 'A1');
  await expect(format).toHaveValue('hh:mm:ss');
  const display = () =>
    page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:B1').getDisplayValues(),
    );
  expect(await display()).toEqual([['12:00:00', '06:00:00']]);

  await format.selectOption({ label: 'Date and time' });
  await expect(format).toHaveValue('yyyy-mm-dd hh:mm:ss');
  expect(await display()).toEqual([['2024-01-02 12:00:00', '06:00:00']]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(format).toHaveValue('hh:mm:ss');
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await app.open(book.id);
    app.setMode('read');
  });
  await expect(format).toBeDisabled();
  await expect(format).toHaveValue('yyyy-mm-dd hh:mm:ss');
  await select(page, 'B1');
  await expect(format).toHaveValue('hh:mm:ss');
  const style = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    return book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId);
  });
  expect(style).toMatchObject({ bold: true, numberFormat: 'yyyy-mm-dd hh:mm:ss' });
});

test('ignores an old format response after selecting a different cell', async ({ page }) => {
  const format = picker(page);
  await expect(format).toHaveValue('0.00');
  await page.evaluate(() => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const read = book.readCells.bind(book);
    let release!: () => void;
    const wait = new Promise<void>((resolve) => {
      release = resolve;
    });
    Object.assign(window, { releaseNumberFormat: release });
    book.readCells = async (...args) => {
      const result = await read(...args);
      if (args[1].startRow === 65 && args[2]?.fields?.[0] === 'numberFormat') {
        document.body.dataset.formatHeld = 'true';
        await wait;
        document.body.dataset.formatReleased = 'true';
      }
      return result;
    };
  });
  await select(page, 'A66');
  await expect(page.locator('body')).toHaveAttribute('data-format-held', 'true');
  await expect(format).toHaveValue('');
  await select(page, 'B1');
  await expect(format).toHaveValue('0.0%');
  await page.evaluate(() =>
    (window as unknown as { releaseNumberFormat(): void }).releaseNumberFormat(),
  );
  await expect(page.locator('body')).toHaveAttribute('data-format-released', 'true');
  await expect(format).toHaveValue('0.0%');
  await select(page, 'A66');
  await expect(format).toHaveValue('$#,##0.00');
});

test('round-trips mixed fractions and keeps the values used by formulas', async ({ page }) => {
  const values = [[-1.33, 0.25, 1.33]];
  await page.evaluate(async (values) => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1:C1').setValues(values);
    await sheet.range('D1').setFormulas([['A1+B1+C1']]);
  }, values);

  await picker(page).selectOption({ label: 'Fraction' });
  await expect(picker(page)).toHaveValue('# ?/?');
  for (const [address, code, preview] of [
    ['B1', '# ?/16', '4/16'],
    ['C1', '# ??/??', '1 32/97'],
  ]) {
    await select(page, address);
    await picker(page).selectOption({ label: 'Custom format…' });
    const dialog = page.getByRole('dialog', { name: `Custom number format — ${address}` });
    await dialog.getByLabel('Format code').fill(code);
    await expect(dialog.getByLabel('Format preview')).toContainText(preview);
    await dialog.getByRole('button', { name: 'Apply' }).click();
    await expect(dialog).toBeHidden();
  }

  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.undo();
    const undone = await book.getSheets()[0].range('C1').getDisplayValues();
    await book.redo();
    await app.open(book.id);
    const reopened = app.getWorkbook();
    const [sheet] = reopened.getSheets();
    const display = await sheet.range('A1:C1').getDisplayValues();
    const value = await sheet.range('D1').getValues();
    await sheet.range('D1').setValues([[null]]);
    return { undone, display, value, snapshot: await reopened.toNativeJSON() };
  });
  const display = [['-1 1/3', ' 4/16', '1 32/97']];
  expect(result.undone).toEqual([['1.33']]);
  expect(result.display).toEqual(display);
  expect(result.value).toEqual([[0.25]]);

  const { bytes } = writeXlsx(result.snapshot, XLSX, { unsupported: 'strict' });
  const parsed = XLSX.read(bytes, { bookFiles: true, cellNF: true, sheetStubs: true });
  const exported = parsed.Sheets.Formats;
  expect([exported.A1.z, exported.B1.z, exported.C1.z]).toEqual(['# ?/?', '# ?/16', '# ??/??']);
  expect([exported.A1.v, exported.B1.v, exported.C1.v]).toEqual(values[0]);
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reader = new FileReader(file);
  try {
    const sheet = reader.getSheetById(file.sheets[0].id)!;
    expect(sheet.range('A1:C1').getDisplayValues()).toEqual(display);
    expect(sheet.range('A1:C1').getValues()).toEqual(values);
  } finally {
    reader.dispose();
  }
});

test('previews and applies a custom number format without changing values or other styles', async ({
  page,
}) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1:C1').setValues([[-1234.56, 0, 1000]]);
  });
  const read = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const { cells } = await book.readCells(sheet.id, sheet.range('A1:C1').bounds, {
        fields: ['numberFormat', 'value', 'display', 'style'],
      });
      return { revision: book.revision, cells };
    });
  const open = async (address: string) => {
    await select(page, address);
    await picker(page).selectOption({ label: 'Custom format…' });
    return page.getByRole('dialog', { name: `Custom number format — ${address}` });
  };
  const format = '#,##0.00;(#,##0.00);"—"';
  const initial = await read();
  const single = await open('A1');
  await expect(single.getByLabel('Format code')).toHaveValue('0.00');
  await expect(single.getByLabel('Format preview')).toHaveText('Preview: -1234.56');
  await single.getByLabel('Format code').fill(format);
  await expect(single.getByLabel('Format preview')).toHaveText('Preview: (1,234.56)');
  await page.keyboard.press('Escape');
  expect(await read()).toEqual(initial);

  const multiple = await open('A1:B1');
  const input = multiple.getByLabel('Format code');
  await expect(input).toHaveValue('');
  await input.fill('[Red]0.00');
  await multiple.getByRole('button', { name: 'Apply' }).click();
  await expect(multiple.getByRole('alert')).toContainText('Enter a supported number format');
  expect(await read()).toEqual(initial);
  await input.fill(format);
  await expect(multiple.getByLabel('Format preview')).toHaveText('Preview: 1,234.56');
  await input.press('Enter');
  await expect(multiple).toBeHidden();
  const updated = await read();
  expect(updated).toEqual({
    revision: initial.revision + 1,
    cells: initial.cells.map((cell, index) =>
      index === 2
        ? cell
        : {
            ...cell,
            display: index === 0 ? '(1,234.56)' : '—',
            numberFormat: format,
            style: { ...cell.style, numberFormat: format },
          },
    ),
  });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await read()).cells).toEqual(initial.cells);
  const snapshot = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await app.open(book.id);
    return app.getWorkbook().toNativeJSON();
  });
  expect((await read()).cells).toEqual(updated.cells);
  const { bytes } = writeXlsx(snapshot, XLSX, { unsupported: 'strict' });
  const parsed = XLSX.read(bytes, { bookFiles: true, sheetStubs: true, cellNF: true });
  const exported = parsed.Sheets.Formats;
  expect([exported.A1.z, exported.B1.z, exported.C1.z]).toEqual([format, format, 'General']);
  expect([exported.A1.v, exported.B1.v, exported.C1.v]).toEqual([-1234.56, 0, 1000]);
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reimported = new FileReader(file);
  try {
    const cells = reimported.getSheetById(file.sheets[0].id)!.range('A1:C1');
    expect(cells.getDisplayValues()).toEqual([['(1,234.56)', '—', '1000']]);
    expect(cells.getValues()).toEqual([[-1234.56, 0, 1000]]);
  } finally {
    reimported.dispose();
  }

  const reopened = await open('B1');
  await expect(reopened.getByLabel('Format code')).toHaveValue(format);
  const prior = await read();
  await reopened.getByRole('button', { name: 'Apply' }).click();
  await expect(reopened).toBeHidden();
  expect(await read()).toEqual(prior);
});

test('quoted units and optional decimals survive preview, native reopen and strict XLSX', async ({
  page,
}) => {
  const values = [[-1234.56, 0, 1000]];
  await page.evaluate(async (values) => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1:C1').setValues(values);
    await sheet.range('D1').setFormulas([['SUM(A1:C1)']]);
  }, values);
  await select(page, 'A1:C1');
  await picker(page).selectOption({ label: 'Custom format…' });
  const dialog = page.getByRole('dialog', { name: 'Custom number format — A1:C1' });
  const format = '"Mass; "#,##0.0##" kg";("Mass; "#,##0.0##" kg");"—"';
  await dialog.getByLabel('Format code').fill(format);
  await expect(dialog.getByLabel('Format preview')).toHaveText('Preview: Mass; 1,234.56 kg');
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeHidden();
  const observed = await page.evaluate(async () => {
    const app = window.opensheet;
    const id = app.getWorkbook().id;
    await app.getWorkbook().undo();
    const undo = await app.getWorkbook().getSheets()[0].range('A1:C1').getDisplayValues();
    await app.getWorkbook().redo();
    await app.open(id);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const total = (await sheet.range('D1').getValues())[0][0];
    // Strict XLSX rejects the recalculation warning for formulas. Export the format fixture alone.
    await sheet.range('D1').setValues([[null]]);
    return {
      undo,
      display: await sheet.range('A1:C1').getDisplayValues(),
      values: await sheet.range('A1:C1').getValues(),
      total,
      snapshot: await book.toNativeJSON(),
    };
  });
  const display = [['(Mass; 1,234.56 kg)', '—', 'Mass; 1,000.0 kg']];
  expect(observed.undo).toEqual([['-1234.56', '0.0%', '1000']]);
  expect(observed.display).toEqual(display);
  expect(observed.values).toEqual(values);
  expect(observed.total).toBeCloseTo(-234.56);

  const { bytes } = writeXlsx(observed.snapshot, XLSX, { unsupported: 'strict' });
  const parsed = XLSX.read(bytes, { bookFiles: true, sheetStubs: true, cellNF: true });
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reimported = new FileReader(file);
  try {
    const sheet = reimported.getSheetById(file.sheets[0].id)!;
    expect(sheet.range('A1:C1').getDisplayValues()).toEqual(display);
    expect(sheet.range('A1:C1').getValues()).toEqual(values);
  } finally {
    reimported.dispose();
  }
});

test('previews and round-trips a custom text section without changing the values', async ({
  page,
}) => {
  const values = [['0042', -12.5, 0, 12.5]];
  const format = '0.00;(0.0);"None; yet";"Ref; "@" status"';
  await page.evaluate(async (values) => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1:D1').setValues(values);
    await sheet.range('A1:D1').clearFormats();
    await sheet.range('A2:B2').setFormulas([['A1&"!"', 'SUM(B1:D1)']]);
  }, values);
  await select(page, 'A1:D1');
  await picker(page).selectOption({ label: 'Custom format…' });
  const dialog = page.getByRole('dialog', { name: 'Custom number format — A1:D1' });
  await dialog.getByLabel('Format code').fill(format);
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeHidden();

  await select(page, 'A1');
  await picker(page).selectOption({ label: 'Custom format…' });
  const single = page.getByRole('dialog', { name: 'Custom number format — A1' });
  await expect(single.getByLabel('Format preview')).toHaveText('Preview: Ref; 0042 status');
  await page.keyboard.press('Escape');
  await expect(single).toBeHidden();

  const observed = await page.evaluate(async (format) => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    await book.undo();
    const undo = await book.getSheets()[0].range('A1:D1').getDisplayValues();
    await book.redo();
    await book.getSheets()[0].range('A2').setStyle({ numberFormat: format });
    await app.open(book.id);
    book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const formulas = await sheet.range('A2:B2').getValues();
    const textFormulaDisplay = await sheet.range('A2').getDisplayValues();
    await sheet.range('A2:B2').clear({ all: true });
    return {
      undo,
      formulas,
      textFormulaDisplay,
      display: await sheet.range('A1:D1').getDisplayValues(),
      values: await sheet.range('A1:D1').getValues(),
      snapshot: await book.toNativeJSON(),
    };
  }, format);
  const display = [['Ref; 0042 status', '(12.5)', 'None; yet', '12.50']];
  expect(observed.undo).toEqual([['0042', '-12.5', '0', '12.5']]);
  expect(observed.formulas).toEqual([['0042!', 0]]);
  expect(observed.textFormulaDisplay).toEqual([['Ref; 0042! status']]);
  expect(observed.display).toEqual(display);
  expect(observed.values).toEqual(values);

  const { bytes } = writeXlsx(observed.snapshot, XLSX, { unsupported: 'strict' });
  const parsed = XLSX.read(bytes, { bookFiles: true, sheetStubs: true, cellNF: true });
  expect(parsed.Sheets.Formats.A1).toMatchObject({ t: 's', v: '0042', z: format });
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reader = new FileReader(file);
  try {
    const range = reader.getSheetById(file.sheets[0].id)!.range('A1:D1');
    expect(range.getDisplayValues()).toEqual(display);
    expect(range.getValues()).toEqual(values);
  } finally {
    reader.dispose();
  }
});

test('keeps padded numeric order IDs distinct from text through formatting and XLSX', async ({
  page,
}, info) => {
  const values = [
    [42, 12],
    ['0042', -42],
    [1234567, 0],
  ];
  await page.evaluate(async (values) => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1:B3').setValues(values);
    await sheet.range('A1:B3').clearFormats();
    await sheet.range('D1').setFormulas([['A1+1']]);
  }, values);
  for (const [range, code, example] of [
    ['A1:A3', '000000', '001235'],
    ['B1:B3', '000,000.##;(000);"-"', '001,234.56'],
  ]) {
    await select(page, range);
    await picker(page).selectOption({ label: 'Custom format…' });
    const dialog = page.getByRole('dialog', { name: `Custom number format — ${range}` });
    await dialog.getByLabel('Format code').fill(code);
    await expect(dialog.getByLabel('Format preview')).toHaveText(`Preview: ${example}`);
    await dialog.getByRole('button', { name: 'Apply' }).click();
    await expect(dialog).toBeHidden();
  }
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    await book.undo();
    const undo = await book.getSheets()[0].range('B1:B3').getDisplayValues();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const sum = await sheet.range('D1').getValues();
    await sheet.range('D1').setValues([[null]]);
    return {
      undo,
      sum,
      values: await sheet.range('A1:B3').getValues(),
      display: await sheet.range('A1:B3').getDisplayValues(),
      snapshot: await book.toNativeJSON(),
    };
  });
  const display = [
    ['000042', '000,012'],
    ['0042', '(042)'],
    ['1234567', '-'],
  ];
  expect(result.undo).toEqual([['12'], ['-42'], ['0']]);
  expect(result.sum).toEqual([[43]]);
  expect(result.values).toEqual(values);
  expect(result.display).toEqual(display);

  const { bytes } = writeXlsx(result.snapshot, XLSX, { unsupported: 'strict' });
  writeFileSync(info.outputPath('padded-order-ids.xlsx'), bytes);
  const parsed = XLSX.read(bytes, { bookFiles: true, cellNF: true });
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reimported = new FileReader(file);
  try {
    const range = reimported.getSheetById(file.sheets[0].id)!.range('A1:B3');
    expect(range.getValues()).toEqual(values);
    expect(range.getDisplayValues()).toEqual(display);
  } finally {
    reimported.dispose();
  }
});

test('prints budget values in thousands and millions without changing stored numeric inputs', async ({
  page,
}, info) => {
  const values = [
    [1_234_500, 12_200_000],
    [-540_000, 1_000_499.9999999999],
    [0, 1_000_500],
    [500, 'already M'],
  ];
  await page.evaluate(async (values) => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1:B4').setValues(values);
    await sheet.range('A1:B4').clearFormats();
    await sheet.range('D1').setFormulas([['SUM(A1:A4)']]);
  }, values);
  for (const [range, code, preview] of [
    ['A1:A4', '$#,##0.0," K";($#,##0.0," K");"—"', '$1.2 K'],
    ['B1:B4', '0.000,,"M"', '0.001M'],
  ]) {
    await select(page, range);
    await picker(page).selectOption({ label: 'Custom format…' });
    const dialog = page.getByRole('dialog', { name: `Custom number format — ${range}` });
    await dialog.getByLabel('Format code').fill(code);
    await expect(dialog.getByLabel('Format preview')).toHaveText(`Preview: ${preview}`);
    await dialog.getByRole('button', { name: 'Apply' }).click();
    await expect(dialog).toBeHidden();
  }
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    await book.undo();
    const undo = await book.getSheets()[0].range('B1').getDisplayValues();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const total = await sheet.range('D1').getValues();
    const workerDisplay = await sheet.range('A1:B4').getDisplayValues();
    await sheet.range('D1').setValues([[null]]);
    return { undo, total, workerDisplay, sheetId: sheet.id, snapshot: await book.toJSON() };
  });
  const display = [
    ['$1,234.5 K', '12.200M'],
    ['($540.0 K)', '1.000M'],
    ['—', '1.001M'],
    ['$0.5 K', 'already M'],
  ];
  expect(result.undo).toEqual([['12200000']]);
  expect(result.total).toEqual([[695000]]);
  expect(result.workerDisplay).toEqual(display);
  const print = exportPrint(result.snapshot, { range: 'A1:B4', sheetId: result.sheetId });
  await page.setContent(print.text);
  await expect(page.locator('.cell')).toHaveCount(8);
  for (const [i, text] of display.flat().entries())
    await expect(page.locator('.cell').nth(i)).toHaveText(text);
  const { bytes } = writeXlsx(result.snapshot, XLSX, { unsupported: 'strict' });
  writeFileSync(info.outputPath('scaled-budget.xlsx'), bytes);
  const parsed = XLSX.read(bytes, { bookFiles: true, cellNF: true });
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reimported = new FileReader(file);
  try {
    const range = reimported.getSheetById(file.sheets[0].id)!.range('A1:B4');
    expect(range.getValues()).toEqual(values);
    expect(range.getDisplayValues()).toEqual(display);
  } finally {
    reimported.dispose();
  }
});

test('applies conditional number formats across pages without changing calculated values', async ({
  page,
}) => {
  const input = [[999.99], [1000], [999999.99], [1000000], [12345678], ['0042']];
  const code = '[>=1000000]0.0,," M";[>=1000]0.0," K";0.00;"ID "@';
  const display = [['999.99'], ['1.0 K'], ['1000.0 K'], ['1.0 M'], ['12.3 M'], ['ID 0042']];
  await page.evaluate(async (input) => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A64:A69').setValues(input);
    await sheet.range('A64:A69').clearFormats();
    await sheet.range('B64').setFormulas([['SUM(A64:A69)']]);
  }, input);
  await select(page, 'A64:A69');
  await picker(page).selectOption({ label: 'Custom format…' });
  const dialog = page.getByRole('dialog', { name: 'Custom number format — A64:A69' });
  await dialog.getByLabel('Format code').fill('[>=1000][Red]0.0," K";0');
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog.getByRole('alert')).toContainText('Enter a supported number format');
  await dialog.getByLabel('Format code').fill(code);
  await expect(dialog.getByLabel('Format preview')).toHaveText('Preview: 1.2 K');
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeHidden();

  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const initial = await sheet.range('A64:A69').getDisplayValues();
    await book.undo();
    const undone = await sheet.range('A64:A69').getDisplayValues();
    await book.redo();
    const changedCell = sheet.range('A67');
    await changedCell.setValues([[999]]);
    const changed = await changedCell.getDisplayValues();
    await book.undo();
    await app.open(book.id);
    const resumed = app.getWorkbook();
    const [data] = resumed.getSheets();
    return {
      initial,
      undone,
      changed,
      reopened: await data.range('A64:A69').getDisplayValues(),
      total: await data.range('B64').getValues(),
      formula: await data.range('B64').getFormulas(),
      id: data.id,
      snapshot: await resumed.toNativeJSON(),
    };
  });
  expect(result.initial).toEqual(display);
  expect(result.reopened).toEqual(display);
  expect(result.undone).toEqual(input.map(([value]) => [String(value)]));
  expect(result.changed).toEqual([['999.00']]);
  expect(result.total[0][0]).toBeCloseTo(14_347_677.98, 6);
  expect(result.formula).toEqual([['SUM(A64:A69)']]);
  await page.setContent(
    exportPrint(result.snapshot, { sheetId: result.id, range: 'A64:A69' }).text,
  );
  await expect(page.locator('.cell')).toHaveText(display.flat());

  const { bytes, report } = writeXlsx(result.snapshot, XLSX);
  expect(report.issues.filter(({ severity }) => severity !== 'info')).toEqual([
    expect.objectContaining({ code: 'RECALC_REQUIRED', address: 'B64' }),
  ]);
  const parsed = XLSX.read(bytes, { bookFiles: true, cellNF: true, sheetStubs: true });
  expect(parsed.Sheets.Formats.A64.z).toBe(code);
  expect(parsed.Sheets.Formats.A69.z).toBe(code);
  expect(parsed.Sheets.Formats.B64.f).toBe('SUM(A64:A69)');
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const reader = new FileReader(file);
  try {
    const sheet = reader.getSheetById(file.sheets[0].id)!;
    expect(sheet.range('A64:A69').getValues()).toEqual(input);
    expect(sheet.range('A64:A69').getDisplayValues()).toEqual(display);
    expect(sheet.range('B64').getValues()[0][0]).toBeCloseTo(14_347_677.98, 6);
  } finally {
    reader.dispose();
  }
});

test('a late custom-format read and a stale submission cannot edit a newer selection', async ({
  page,
}) => {
  const original = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const read = book.readCells.bind(book);
    let release!: () => void;
    const gate = new Promise<void>((resolve) => {
      release = resolve;
    });
    Object.assign(window, { releaseFormatDialog: release });
    book.readCells = async (...args) => {
      const result = await read(...args);
      if (args[2]?.fields?.includes('numberFormat') && args[2].fields.includes('value')) {
        book.readCells = read;
        document.body.dataset.formatDialogHeld = 'true';
        await gate;
      }
      return result;
    };
    return book.revision;
  });
  await picker(page).selectOption({ label: 'Custom format…' });
  const dialog = page.getByRole('dialog', { name: 'Custom number format — A1' });
  await expect(page.locator('body')).toHaveAttribute('data-format-dialog-held', 'true');
  await select(page, 'B1');
  await page.evaluate(() =>
    (window as unknown as { releaseFormatDialog(): void }).releaseFormatDialog(),
  );
  await expect(dialog.getByRole('alert')).toContainText('Workbook changed');
  await expect(dialog.getByRole('button', { name: 'Apply' })).toBeDisabled();
  await dialog.getByRole('button', { name: 'Close dialog' }).click();
  await picker(page).selectOption({ label: 'Custom format…' });
  const next = page.getByRole('dialog', { name: 'Custom number format — B1' });
  await next.getByLabel('Format code').fill('0.000%');
  await select(page, 'A1');
  await next.getByRole('button', { name: 'Apply' }).click();
  await expect(next.getByRole('alert')).toContainText('Workbook changed');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(original);
});
