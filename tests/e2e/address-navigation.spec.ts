import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

declare global {
  interface Window {
    addressLookup: { pending: Promise<void>; release: () => void };
    addressNameReads: { method: string; bytes: number }[];
  }
}

test('navigates qualified ranges and rejects invalid targets before switching sheets', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const ids = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const original = book.getSheets()[0].id;
    const target = await book.addSheet("O'Brien ! Q1", { rows: 10, columns: 10 });
    return { original, target: target.id };
  });
  const box = page.getByRole('textbox', { name: 'Cell address' });
  const initial = await page.evaluate(() => window.opensheet.selection.get());
  await box.fill("'O''Brien ! Q1'!A100");
  await box.press('Enter');
  await expect(page.locator('.os-toast')).toContainText('Range exceeds sheet dimensions');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(initial);
  await box.fill("'O''Brien ! Q1'!$B$2:$D$4");
  await box.press('Enter');
  await expect
    .poll(() => page.evaluate(() => window.opensheet.selection.get()))
    .toEqual({ sheetId: ids.target, startRow: 1, endRow: 4, startColumn: 1, endColumn: 4 });
  await expect(box).toHaveValue('B2:D4');
  await box.fill('unfinished');
  await box.press('Escape');
  await expect(box).toHaveValue('B2:D4');
  await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
});

test('keeps an address draft during data refresh and ignores composing Enter', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const box = page.getByRole('textbox', { name: 'Cell address' });
  await box.fill('C10');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['refresh']]);
    const input = document.querySelector<HTMLInputElement>('.os-namebox')!;
    input.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Enter', isComposing: true, bubbles: true }),
    );
  });
  await expect(box).toHaveValue('C10');
  expect(await page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(0);
  await box.press('Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(9);
});

test('address navigation waits for an active composition to finish', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const target = await page.evaluate(async () => {
    const sheet = await window.opensheet.getWorkbook().addSheet('预算表', { rows: 10, columns: 8 });
    return sheet.id;
  });
  const initial = await page.evaluate(() => window.opensheet.selection.get());
  const box = page.getByRole('textbox', { name: 'Cell address' });
  const address = "'预算表'!C3";
  await box.fill(address);
  await box.dispatchEvent('compositionstart');
  await box.press('Enter');
  await box.press('Escape');
  await expect(box).toBeFocused();
  await expect(box).toHaveValue(address);
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(initial);

  await box.dispatchEvent('compositionend');
  await box.press('Enter');
  await expect(box).toHaveValue('C3');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: target,
    startRow: 2,
    endRow: 3,
    startColumn: 2,
    endColumn: 3,
  });

  await box.fill('D4');
  await box.dispatchEvent('compositionstart');
  await page.getByRole('combobox', { name: 'Formula bar' }).focus();
  await expect(box).toHaveValue('C3');
  await box.fill('D4');
  await box.press('Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(3);
});

test('the address box selects whole rows and columns within the target sheet', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(async () => {
    const { opensheet: app } = window;
    const book = app.getWorkbook();
    const target = await book.addSheet("O'Brien ! Q1", { rows: 12, columns: 8 });
    return { id: target.id, revision: book.revision, selection: app.selection.get() };
  });
  const box = page.getByRole('textbox', { name: 'Cell address' });
  for (const address of ["'O''Brien ! Q1'!1:13", "'O''Brien ! Q1'!H:I", "'O''Brien ! Q1'!B:3"]) {
    await box.fill(address);
    await box.press('Enter');
    await expect(page.locator('.os-toast')).toBeVisible();
    expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(before.selection);
    await expect(box).toHaveValue(address);
  }

  await box.fill("'O''Brien ! Q1'!$5 : $3");
  await box.press('Enter');
  await expect(box).toHaveValue('A3:H5');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: before.id,
    startRow: 2,
    endRow: 5,
    startColumn: 0,
    endColumn: 8,
  });
  await expect(page.getByRole('tab', { name: "O'Brien ! Q1", exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await box.fill('$d : $b');
  await box.press('Enter');
  await expect(box).toHaveValue('B1:D12');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: before.id,
    startRow: 0,
    endRow: 12,
    startColumn: 1,
    endColumn: 4,
  });
  await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before.revision);
});

test('navigates workbook and sheet names from the address box without a write', async ({
  page,
}, testInfo) => {
  const source = createWorkbookFile({
    sheets: [{ name: 'Orders' }, { name: "O'Brien ! Q1" }, { name: 'Hidden' }],
  });
  source.sheets[2].hidden = true;
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const state = await page.evaluate(async (file) => {
    const app = window.opensheet;
    await app.load(JSON.parse(file));
    const book = app.getWorkbook();
    const [orders, rates, hidden] = book.getSheets();
    const bounds = (sheet: typeof orders, address: string) => ({
      sheetId: sheet.id,
      range: sheet.range(address).bounds,
    });
    await book.setNamedRanges([
      { id: 'global', name: 'Units', scopeSheetId: null, target: bounds(rates, 'C3:D4') },
      { id: 'local', name: 'Units', scopeSheetId: orders.id, target: bounds(orders, 'B2:B3') },
      { id: 'rate', name: 'Rate', scopeSheetId: rates.id, target: bounds(orders, 'E5') },
      { id: 'broken', name: 'Rate', scopeSheetId: orders.id, target: null },
      { id: 'default-rate', name: 'Rate', scopeSheetId: null, target: bounds(orders, 'F6') },
      { id: 'hidden', name: 'Archived', scopeSheetId: null, target: bounds(hidden, 'A1') },
      ...Array.from({ length: 8192 - 6 }, (_, index) => ({
        id: `unused-${index}`,
        name: `Unused_${index}`,
        scopeSheetId: null,
        target: null,
      })),
    ]);
    const rpc = book['rpc'].bind(book);
    window.addressNameReads = [];
    book['rpc'] = async (method, ...args) => {
      const result = await rpc(method, ...args);
      if (method === 'namedRanges' || method === 'resolveNamedRange')
        window.addressNameReads.push({
          method,
          bytes: result === undefined ? 0 : new TextEncoder().encode(JSON.stringify(result)).length,
        });
      return result;
    };
    const definitions = await book.getNamedRanges();
    const bulk = window.addressNameReads.pop();
    const selection = (sheet: typeof orders, address: string) => ({
      sheetId: sheet.id,
      ...sheet.range(address).bounds,
    });
    return {
      revision: book.revision,
      count: definitions.length,
      bulk,
      local: selection(orders, 'B2:B3'),
      workbook: selection(rates, 'C3:D4'),
      scoped: selection(orders, 'E5'),
    };
  }, JSON.stringify(source));
  const box = page.getByRole('textbox', { name: 'Cell address' });
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const selection = () => page.evaluate(() => window.opensheet.selection.get());
  const navigate = async (input: string, address: string, expected: typeof state.local) => {
    await box.fill(input);
    await box.press('Enter');
    await expect(box).toHaveValue(address);
    await expect(grid).toBeFocused();
    expect(await selection()).toEqual(expected);
  };
  await navigate('uNiTs', 'B2:B3', state.local);
  for (const [input, error] of [
    ['Rate', 'Named range has a broken reference'],
    ['Archived', 'Named range points to a hidden or missing worksheet'],
    ["'O''Brien ! Q1'!Units", 'Unknown named range'],
    ['R', 'Unknown named range'],
  ]) {
    await box.fill(input);
    await box.press('Enter');
    await expect(page.locator('.os-toast')).toHaveText(error);
    await expect(box).toBeFocused();
    await expect(box).toHaveValue(input);
    expect(await selection()).toEqual(state.local);
  }
  await navigate("'O''BRIEN ! Q1'!rate", 'E5', state.scoped);
  await page.evaluate(() => window.opensheet.setMode('read'));
  await box.fill("'O''Brien ! Q1'!A1");
  await box.press('Enter');
  await expect(box).toHaveValue('A1');
  await navigate('units', 'C3:D4', state.workbook);
  await expect(page.getByRole('tab', { name: "O'Brien ! Q1" })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(state.revision);
  expect(state.count).toBe(8192);
  expect(state.bulk?.bytes).toBeGreaterThan(600_000);
  const reads = await page.evaluate(() => window.addressNameReads);
  expect(reads.map(({ method }) => method)).toEqual(Array(7).fill('resolveNamedRange'));
  expect(reads.map(({ bytes }) => bytes === 0)).toEqual([
    false,
    false,
    false,
    true,
    true,
    false,
    false,
  ]);
  expect(Math.max(...reads.map(({ bytes }) => bytes))).toBeLessThan(256);
  await testInfo.attach('named-range-result-sizes', {
    contentType: 'application/json',
    body: JSON.stringify({ bulk: state.bulk, addressReads: reads }),
  });
});

test('stale lookups cannot navigate or report a failure over the current address draft', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    await book.setNamedRanges([
      {
        id: 'units',
        name: 'Units',
        scopeSheetId: null,
        target: { sheetId: sheet.id, range: sheet.range('C3').bounds },
      },
    ]);
  });
  const box = page.getByRole('textbox', { name: 'Cell address' });
  const editor = page.locator('.opensheet');
  for (const change of ['draft', 'selection', 'revision', 'reattach', 'newer address', 'escape']) {
    const initial = await page.evaluate((change) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const sheet = book.getSheets()[0];
      app.selection.set({ ...sheet.range('A1').bounds, sheetId: sheet.id });
      const original = book.resolveNamedRange.bind(book);
      let started!: () => void;
      let release!: () => void;
      const pending = new Promise<void>((resolve) => (started = resolve));
      const gate = new Promise<void>((resolve) => (release = resolve));
      book.resolveNamedRange = async (...args) => {
        book.resolveNamedRange = original;
        const name = await original(...args);
        started();
        await gate;
        if (change === 'draft') throw new Error('Stale lookup failure');
        return name;
      };
      window.addressLookup = { pending, release };
      return app.selection.get();
    }, change);
    await box.fill('Units');
    await box.press('Enter');
    await page.evaluate(() => window.addressLookup.pending);
    if (change === 'draft') await box.fill('unfinished');
    if (change === 'newer address') {
      await box.fill('D4');
      await box.press('Enter');
      await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
    }
    if (change === 'escape') await box.press('Escape');
    await page.evaluate(async (change) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const sheet = book.getSheets()[0];
      if (change === 'selection')
        app.selection.set({ ...sheet.range('B2').bounds, sheetId: sheet.id });
      if (change === 'revision') await sheet.range('A2').setValues([[10]]);
      if (change === 'reattach') await app.attachWorkbook(book);
      window.addressLookup.release();
    }, change);
    await expect(editor).toHaveAttribute('aria-busy', 'false');
    const selected = await page.evaluate(() => window.opensheet.selection.get());
    if (change === 'selection') expect(selected?.startRow).toBe(1);
    else if (change === 'newer address') expect(selected?.startRow).toBe(3);
    else expect(selected).toEqual(initial);
    if (change === 'draft') {
      await expect(box).toHaveValue('unfinished');
      await expect(box).toBeFocused();
    }
  }
  await box.fill('Units');
  await box.press('Enter');
  await expect(box).toHaveValue('C3');
  await expect(page.locator('.os-toast')).not.toContainText('Stale lookup failure');
});
