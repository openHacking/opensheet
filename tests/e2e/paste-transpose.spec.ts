import { createWorkbookFile } from '@opensheetjs/core';
import { expect, test } from '@playwright/test';
import { workbookTool } from './workbook-tools.js';

const renderer = `/@fs${process.cwd()}/packages/renderer/src/index.ts`;

test('pastes ragged text as a transposed tile from the keyboard and preserves its history', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const snapshot = JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Transpose' }] }));
  const before = await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const target = sheet.range('A1:D3');
    const values = Array.from({ length: 3 }, () => [99, 99, 99, 99]);
    await target.setValues(values);
    await sheet.range('A1').setStyle({ italic: true });
    await sheet.range('A1').setNote('Keep destination note');
    const selection = { sheetId: sheet.id, ...target.bounds };
    app.selection.set(selection);
    return { values, selection, revision: book.revision };
  }, snapshot);
  await workbookTool(page, 'paste-special');
  const dialog = page.getByRole('dialog', { name: 'Paste special' });
  const box = dialog.getByRole('textbox', { name: 'Paste clipboard here' });
  const transpose = dialog.getByRole('checkbox', { name: 'Transpose rows and columns' });
  await expect(box).toBeFocused();
  await expect(transpose).not.toBeChecked();
  expect((await transpose.boundingBox())!.width).toBeLessThan(24);
  await box.evaluate((element, text) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', text);
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  }, `"first\tline"\t=2+2\t9\r\nTRUE\t'raw`);
  await dialog.getByRole('combobox', { name: 'Paste mode' }).selectOption('values');
  await box.focus();
  await page.keyboard.press('Shift+Tab');
  await expect(transpose).toBeFocused();
  await page.keyboard.press('Space');
  await expect(transpose).toBeChecked();
  await page.keyboard.press('Tab');
  await expect(box).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(dialog.getByRole('button', { name: 'Apply paste' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(dialog).toBeHidden();

  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const target = sheet.range('A1:D3');
    const selection = app.selection.get();
    const revision = book.revision;
    const values = await target.getValues();
    const note = await sheet.range('A1').getNotes();
    const style = book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId);
    await book.undo();
    const undone = await target.getValues();
    await book.redo();
    await app.open(book.id);
    const reopened = await app.getWorkbook().getSheets()[0].range('A1:D3').getValues();
    return { selection, revision, values, note, style, undone, reopened };
  });
  const values = [
    ['first\tline', true, 'first\tline', true],
    ['=2+2', "'raw", '=2+2', "'raw"],
    [9, null, 9, null],
  ];
  expect(result).toEqual({
    selection: before.selection,
    revision: before.revision + 1,
    values,
    note: [['Keep destination note']],
    style: { italic: true },
    undone: before.values,
    reopened: values,
  });
});

test('applies selective transposed modes and rejects a transposed range beyond the sheet', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Small', rows: 12, columns: 8 }] }),
  );
  const result = await page.evaluate(
    async ({ renderer, snapshot }) => {
      const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') =
        await import(/* @vite-ignore */ renderer);
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const selection = (ref: string) => ({ sheetId: sheet.id, ...sheet.range(ref).bounds });
      const styleAt = async (row: number, column: number) =>
        book.getStyle((await book.getCell(sheet.id, row, column))?.styleId);
      await sheet.range('A1').setValues([[7]]);
      await sheet.range('B1').setFormulas([['A1+$A$1']]);
      await sheet.range('B1').setStyle({ italic: true });
      await sheet.range('B1').setNote('Source note');
      await sheet.range('C5').setValues([[11]]);
      await sheet.range('D4:D5').setValues([[40], [50]]);
      await sheet.range('D5').setNote('Target note');
      const clipboard = await copyClipboard(sheet.range('A1:B1'));
      await pasteClipboard(book, selection('D4'), clipboard, { transpose: true, mode: 'formats' });
      const afterFormats = await sheet.range('D4:D5').getValues();
      const style = await styleAt(4, 3);
      await sheet.range('D5').setStyle({ italic: false, bold: true });
      await pasteClipboard(book, selection('D4'), clipboard, { transpose: true, mode: 'formulas' });
      const afterFormulas = await sheet.range('D4:D5').getValues();
      const formula = await sheet.range('D5').getFormulas();
      const retainedStyle = await styleAt(4, 3);
      const note = await sheet.range('D5').getNotes();
      const before = book.revision;
      const edge = selection('A12');
      const rejection = await pasteClipboard(book, edge, clipboard, { transpose: true }).then(
        () => 'pasted',
        (error) => error.code,
      );
      const unchanged = book.revision === before;
      await pasteClipboard(book, edge, clipboard, { mode: 'values' });
      const retry = await sheet.range('A12:B12').getValues();
      return {
        afterFormats,
        style,
        afterFormulas,
        formula,
        retainedStyle,
        note,
        rejection,
        unchanged,
        retry,
      };
    },
    { renderer, snapshot },
  );
  expect(result).toEqual({
    afterFormats: [[40], [50]],
    style: { italic: true },
    afterFormulas: [[7], [18]],
    formula: [['(C5+$A$1)']],
    retainedStyle: { italic: false, bold: true },
    note: [['Target note']],
    rejection: 'INVALID_RANGE',
    unchanged: true,
    retry: [[7, 14]],
  });
});

test('transposes structured merges, formulas and metadata into each tile', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const snapshot = JSON.stringify(createWorkbookFile());
  const result = await page.evaluate(
    async ({ renderer, snapshot }) => {
      const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') =
        await import(/* @vite-ignore */ renderer);
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const selection = (ref: string) => ({ sheetId: sheet.id, ...sheet.range(ref).bounds });
      const source = sheet.range('A1:C2');
      await source.setValues([
        [7, null, 20],
        [5, 6, null],
      ]);
      await sheet.range('D1').setValues([[100]]);
      await sheet.range('C2').setFormulas([['C1+$D$1']]);
      await sheet.range('B1').setStyle({ italic: true });
      await sheet.range('B1').setNote('Under the source merge');
      await sheet.range('B1').setLink({ target: 'https://example.com/covered' });
      await sheet.range('A1:B1').merge();
      const clipboard = await copyClipboard(source);
      const before = book.revision;
      const target = await pasteClipboard(book, selection('E4:H6'), clipboard, { transpose: true });
      const revision = book.revision - before;
      const values = await sheet.range('E4:H6').getValues();
      const formulas = await sheet.range('E6:H6').getFormulas();
      const notes = await sheet.range('E5:H5').getNotes();
      const links = await sheet.range('E5:H5').getLinks();
      const style = book.getStyle((await book.getCell(sheet.id, 4, 4))?.styleId);
      await book.undo();
      const mergesAfterUndo = book.sheetData(sheet.id).merges.length;
      await book.redo();

      await sheet.range('F10').setStyle({ bold: true });
      await pasteClipboard(book, selection('E8'), clipboard, { transpose: true, mode: 'values' });
      const valueOnly = await sheet.range('E8:F10').getValues();
      const valueFormula = await sheet.range('F10').getFormulas();
      const valueStyle = book.getStyle((await book.getCell(sheet.id, 9, 5))?.styleId);
      await app.open(book.id);
      const reopened = app.getWorkbook();
      const [restored] = reopened.getSheets();
      return {
        target: target.sheetId === sheet.id && [
          target.startRow,
          target.startColumn,
          target.endRow,
          target.endColumn,
        ],
        revision,
        values,
        formulas,
        notes,
        links,
        style,
        mergesAfterUndo,
        valueOnly,
        valueFormula,
        valueStyle,
        reopened: await restored.range('E4:H6').getValues(),
        preserved: await restored.range('A1:C2').getValues(),
        merges: reopened.sheetData(restored.id).merges,
      };
    },
    { renderer, snapshot },
  );
  const link = { target: 'https://example.com/covered' };
  const values = [
    [7, 5, 7, 5],
    [null, 6, null, 6],
    [20, 106, 20, 106],
  ];
  expect(result).toEqual({
    target: [3, 4, 6, 8],
    revision: 1,
    values,
    formulas: [[null, '(F5+$D$1)', null, '(H5+$D$1)']],
    notes: [['Under the source merge', null, 'Under the source merge', null]],
    links: [[link, null, link, null]],
    style: { italic: true },
    mergesAfterUndo: 1,
    valueOnly: [
      [7, 5],
      [null, 6],
      [20, 120],
    ],
    valueFormula: [[null]],
    valueStyle: { bold: true },
    reopened: values,
    preserved: [
      [7, null, 20],
      [5, 6, 120],
    ],
    merges: [
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      { startRow: 3, endRow: 5, startColumn: 4, endColumn: 5 },
      { startRow: 3, endRow: 5, startColumn: 6, endColumn: 7 },
    ],
  });
});
