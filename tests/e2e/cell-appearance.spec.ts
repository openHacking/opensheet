import { expect, test, type Page } from '@playwright/test';
import { fromSheetJSWithRules, writeXlsx } from '@opensheetjs/adapter-sheetjs';
import { createWorkbookFile, FileReader } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

async function setup(page: Page) {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(
    async (seed: string) => {
      const app = window.opensheet;
      await app.load(JSON.parse(seed));
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1:B1').setValues([['First', 7.5]]);
      await sheet.range('A1').setStyle({ bold: true, background: '#eeee77' });
      await sheet
        .range('B1')
        .setStyle({ italic: true, background: '#aaccee', numberFormat: '0.00' });
      app.selection.set({ ...sheet.range('A1:B1').bounds, sheetId: sheet.id });
      await app.ready();
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Appearance', rows: 32, columns: 8 }] })),
  );
}

async function openAppearance(page: Page) {
  const toolbar = page.getByRole('toolbar', { name: 'Spreadsheet tools' });
  const appearance = toolbar.getByRole('button', { name: 'Cell appearance', exact: true });
  if (!(await appearance.isVisible()))
    await toolbar.getByRole('button', { name: 'More tools' }).click();
  await appearance.click();
  return page.getByRole('dialog', { name: /^Cell appearance/ });
}

async function read(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const range = sheet.range('A1:B1');
    const { cells } = await book.readCells(sheet.id, range.bounds, { fields: ['style', 'value'] });
    return {
      revision: book.revision,
      styles: cells.map(({ style }) => style),
      values: cells.map(({ value }) => value),
    };
  });
}

test('applies only entered appearance fields in one edit and keeps them through XLSX export', async ({
  page,
}) => {
  await setup(page);
  const before = await read(page);
  const dialog = await openAppearance(page);
  await expect(dialog).toHaveAccessibleName('Cell appearance — A1:B1');
  await expect(dialog.getByLabel('Background')).toHaveValue('');
  await dialog.getByLabel('Font size (px)').fill('24');
  await dialog.getByLabel('Text color').fill('#102030');
  expect(await read(page)).toEqual(before);
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeHidden();
  const changed = await read(page);
  expect(changed).toEqual({
    ...before,
    revision: before.revision + 1,
    styles: before.styles.map((style) => ({ ...style, fontSize: 24, color: '#102030' })),
  });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await read(page)).styles).toEqual(before.styles);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await app.open(book.id);
  });
  expect((await read(page)).styles).toEqual(changed.styles);
  const snapshot = await page.evaluate(async () =>
    JSON.stringify(await window.opensheet.getWorkbook().toNativeJSON()),
  );
  const bytes = writeXlsx(JSON.parse(snapshot), XLSX, { unsupported: 'strict' }).bytes;
  const { file } = fromSheetJSWithRules(
    XLSX.read(bytes, { bookFiles: true, sheetStubs: true, cellNF: true }),
    {
      unsupported: 'strict',
    },
  );
  const reader = new FileReader(file);
  try {
    const styles = [0, 1].map((column) => {
      const cell = reader.getCell(file.sheets[0].id, 0, column);
      const style = reader.getStyle(cell?.styleId);
      return { ...style, ...(cell?.numberFormat ? { numberFormat: cell.numberFormat } : {}) };
    });
    expect(styles).toEqual(
      changed.styles.map((style) => ({ ...style, numberFormat: style?.numberFormat ?? 'General' })),
    );
  } finally {
    reader.dispose();
  }
});

test('shows single-cell styles and rejects invalid or stale appearance edits', async ({ page }) => {
  await setup(page);
  const select = async (column: number) =>
    page.evaluate((index) => {
      const app = window.opensheet;
      app.selection.set({
        sheetId: app.getWorkbook().getSheets()[0].id,
        startRow: 0,
        endRow: 1,
        startColumn: index,
        endColumn: index + 1,
      });
    }, column);
  await select(0);
  const before = await read(page);
  const dialog = await openAppearance(page);
  await expect(dialog.getByLabel('Background')).toHaveValue('#eeee77');
  await dialog.getByLabel('Font size (px)').fill('73');
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeVisible();
  expect(await read(page)).toEqual(before);
  await dialog.getByLabel('Font size (px)').fill('20');
  await dialog.getByLabel('Text color').fill('#xyz');
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeVisible();
  expect(await read(page)).toEqual(before);
  await dialog.getByLabel('Text color').fill('#123456');
  await select(1);
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog.getByRole('alert')).toContainText('Workbook changed');
  expect(await read(page)).toEqual(before);
  await page.keyboard.press('Escape');
  const next = await openAppearance(page);
  await expect(next.getByLabel('Background')).toHaveValue('#aaccee');
  await next.getByLabel('Background').fill('#432100');
  await next.getByRole('button', { name: 'Apply' }).click();
  await expect(next).toBeHidden();
  expect((await read(page)).styles).toEqual([
    before.styles[0],
    { ...before.styles[1], background: '#432100' },
  ]);
  await page.evaluate(() => window.opensheet.setMode('read'));
  const tool = page.getByRole('button', { name: 'Cell appearance', exact: true });
  if (!(await tool.isVisible())) await page.getByRole('button', { name: 'More tools' }).click();
  await expect(tool).toBeDisabled();
});

test('opens appearance in a narrow toolbar and keyboard menu without adding a no-op to history', async ({
  page,
}) => {
  await setup(page);
  const before = await read(page);
  await page.setViewportSize({ width: 420, height: 900 });
  await expect(page.getByRole('button', { name: 'Cell appearance', exact: true })).toBeHidden();
  const overflow = await openAppearance(page);
  await expect(overflow.getByLabel('Font size (px)')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(overflow).toBeHidden();
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  await grid.press('Shift+F10');
  const menu = page.getByRole('menu', { name: 'Cell actions' });
  await menu.getByRole('menuitem', { name: 'Cell appearance…' }).press('Enter');
  const dialog = page.getByRole('dialog', { name: 'Cell appearance — A1:B1' });
  await expect(dialog.getByLabel('Font size (px)')).toBeFocused();
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeHidden();
  expect(await read(page)).toEqual(before);
});

test('edits and removes only cell borders, including through XLSX round-trip and reopen', async ({
  page,
}) => {
  await setup(page);
  const before = await read(page);
  const dialog = await openAppearance(page);
  await dialog.getByLabel('Border color').fill('#a34520');
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toBeHidden();
  const withBorders = await read(page);
  expect(withBorders).toEqual({
    ...before,
    revision: before.revision + 1,
    styles: before.styles.map((style) => ({ ...style, border: true, borderColor: '#a34520' })),
  });
  const exportBorders = async () => {
    const snapshot = await page.evaluate(async () =>
      JSON.stringify(await window.opensheet.getWorkbook().toNativeJSON()),
    );
    const { bytes } = writeXlsx(JSON.parse(snapshot), XLSX, { unsupported: 'strict' });
    const { file } = fromSheetJSWithRules(
      XLSX.read(bytes, { bookFiles: true, sheetStubs: true, cellNF: true }),
      { unsupported: 'strict' },
    );
    const reader = new FileReader(file);
    try {
      return [0, 1].map((column) => {
        const { border, borderColor } = reader.getStyle(
          reader.getCell(file.sheets[0].id, 0, column)?.styleId,
        );
        return { border, borderColor };
      });
    } finally {
      reader.dispose();
    }
  };
  expect(await exportBorders()).toEqual(Array(2).fill({ border: true, borderColor: '#a34520' }));
  const remove = async () => {
    await page.getByRole('grid', { name: 'Spreadsheet' }).press('Shift+F10');
    const menu = page.getByRole('menu', { name: 'Cell actions' });
    await menu.getByRole('menuitem', { name: 'Remove borders', exact: true }).press('Enter');
    await expect(menu).toBeHidden();
  };
  await remove();
  await expect.poll(() => read(page)).toEqual({ ...before, revision: withBorders.revision + 1 });
  await remove();
  expect((await read(page)).revision).toBe(withBorders.revision + 1);
  expect(await exportBorders()).toEqual([{}, {}]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await read(page)).styles).toEqual(withBorders.styles);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await app.open(book.id);
  });
  expect((await read(page)).styles).toEqual(before.styles);
});
