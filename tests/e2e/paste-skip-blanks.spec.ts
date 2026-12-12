import { createWorkbookFile } from '@opensheetjs/core';
import { expect, test, type Page } from '@playwright/test';
import { workbookTool } from './workbook-tools.js';

const renderer = `/@fs${process.cwd()}/packages/renderer/src/index.ts`;
const fixture = JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Clipboard target' }] }));

async function loadFixture(page: Page, snapshot = fixture) {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  await page.evaluate((file) => window.opensheet.loadJSON(file), snapshot);
}

test('skips only blank slots when transposing and tiling from Paste special', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await loadFixture(page);
  const before = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const target = sheet.range('A1:F2');
    await target.setValues([
      [1, 2, 3, 4, 5, 6],
      [7, 8, 9, 10, 11, 12],
    ]);
    await sheet.range('B1').setStyle({ italic: true });
    await sheet.range('B1').setNote('Keep this note');
    await sheet.range('B1').setLink({ target: 'https://example.com/keep' });
    app.selection.set({ sheetId: sheet.id, ...target.bounds });
    return book.revision;
  });

  await workbookTool(page, 'paste-special');
  const dialog = page.getByRole('dialog', { name: 'Paste special' });
  const capture = dialog.getByRole('textbox', { name: 'Paste clipboard here' });
  await capture.evaluate((element, text) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', text);
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  }, '0\t\n\tFALSE\r\n \t=2+2');
  await dialog.getByRole('combobox', { name: 'Paste mode' }).selectOption('values');
  const transpose = dialog.getByRole('checkbox', { name: 'Transpose rows and columns' });
  const skipBlanks = dialog.getByRole('checkbox', { name: 'Skip blanks' });
  await expect(skipBlanks).not.toBeChecked();
  await capture.focus();
  await page.keyboard.press('Shift+Tab');
  await expect(transpose).toBeFocused();
  await page.keyboard.press('Space');
  await page.keyboard.press('Shift+Tab');
  await expect(skipBlanks).toBeFocused();
  await page.keyboard.press('Space');
  await expect(skipBlanks).toBeChecked();
  await dialog.getByRole('button', { name: 'Apply paste' }).press('Enter');
  await expect(dialog).toBeHidden();

  const after = await page.evaluate(async (renderer) => {
    const { pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
      /* @vite-ignore */ renderer
    );
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const target = sheet.range('A1:F2');
    const pasted = await target.getValues();
    const revision = book.revision;
    const note = await sheet.range('B1').getNotes();
    const link = await sheet.range('B1').getLinks();
    const style = book.getStyle((await book.getCell(sheet.id, 0, 1))?.styleId);
    await book.undo();
    const undone = await target.getValues();
    const beforeNoop = book.revision;
    const selection = { sheetId: sheet.id, ...target.bounds };
    await pasteClipboard(book, selection, { text: '' }, { skipBlanks: true });
    const noop = book.revision === beforeNoop;
    const stale = await pasteClipboard(
      book,
      selection,
      { text: '' },
      { skipBlanks: true, baseRevision: revision },
    ).then(
      () => 'pasted',
      (error) => error.code,
    );
    const redone = await book.redo();
    await app.open(book.id);
    const reopened = await app.getWorkbook().getSheets()[0].range('A1:F2').getValues();
    return { pasted, revision, note, link, style, undone, noop, stale, redone, reopened };
  }, renderer);
  const values = [
    [0, 2, ' ', 0, 5, ' '],
    [7, false, '=2+2', 10, false, '=2+2'],
  ];
  expect(after).toEqual({
    pasted: values,
    revision: before + 1,
    note: [['Keep this note']],
    link: [[{ target: 'https://example.com/keep' }]],
    style: { italic: true },
    undone: [
      [1, 2, 3, 4, 5, 6],
      [7, 8, 9, 10, 11, 12],
    ],
    noop: true,
    stale: 'REVISION_CONFLICT',
    redone: true,
    reopened: values,
  });
});

test('does not charge skipped source annotations to the expanded paste budget', async ({
  page,
}) => {
  const snapshot = JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Budget', rows: 1200 }] }));
  await loadFixture(page, snapshot);
  const result = await page.evaluate(async (renderer) => {
    const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
      /* @vite-ignore */ renderer
    );
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const source = sheet.range('A1');
    const destination = sheet.range('B1:B1100');
    await source.setNote('x'.repeat(32768));
    await sheet.range('B1100').setValues([[23]]);
    const clipboard = await copyClipboard(source);
    const selection = { sheetId: sheet.id, ...destination.bounds };
    const before = book.revision;
    const denseResult = await pasteClipboard(book, selection, clipboard).then(
      () => 'pasted',
      (error) => error.code,
    );
    const pasted = await pasteClipboard(book, selection, clipboard, { skipBlanks: true });
    return {
      denseResult,
      sameRevision: book.revision === before,
      sameSelection: Object.entries(selection).every(
        ([key, value]) => Reflect.get(pasted, key) === value,
      ),
      lastValue: await sheet.range('B1100').getValues(),
      lastNote: await sheet.range('B1100').getNotes(),
    };
  }, renderer);
  expect(result).toEqual({
    denseResult: 'LIMIT_EXCEEDED',
    sameRevision: true,
    sameSelection: true,
    lastValue: [[23]],
    lastNote: [[null]],
  });
});

test('keeps existing merges in skipped slots and writes transposed source merges as a unit', async ({
  page,
}) => {
  await loadFixture(page);
  const result = await page.evaluate(async (renderer) => {
    const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
      /* @vite-ignore */ renderer
    );
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const selection = (ref: string) => ({ sheetId: sheet.id, ...sheet.range(ref).bounds });
    await sheet.range('A1:D2').setValues([
      ['Heading', null, null, null],
      [0, false, null, null],
    ]);
    await sheet.range('D1').setFormulas([['IF(TRUE,"",0)']]);
    await sheet.range('B1').setNote('Source covered note');
    await sheet.range('C1').setStyle({ bold: true });
    await sheet.range('A1:B1').merge();
    const clipboard = await copyClipboard(sheet.range('A1:D2'));

    await sheet.range('E4:F7').setValues([
      [40, 41],
      [50, 51],
      [60, null],
      [70, 71],
    ]);
    await sheet.range('E6').setStyle({ italic: true });
    await sheet.range('E6:F6').merge();
    await pasteClipboard(book, selection('E4'), clipboard, { skipBlanks: true, transpose: true });
    const pasted = await sheet.range('E4:F7').getValues();
    const formula = await sheet.range('E7').getFormulas();
    const covered = await sheet.range('E5').getNotes();
    const style = book.getStyle((await book.getCell(sheet.id, 5, 4))?.styleId);
    const merges = [...book.sheetData(sheet.id).merges].sort((a, b) => a.startRow - b.startRow);
    const before = book.revision;
    const rejection = await pasteClipboard(
      book,
      selection('E6'),
      { text: '3' },
      { skipBlanks: true },
    ).then(
      () => 'pasted',
      (error) => error.code,
    );
    const unchanged = book.revision === before;

    await sheet.range('H4:I7').setValues([
      [40, 41],
      [50, 51],
      [60, 61],
      [70, 71],
    ]);
    await pasteClipboard(book, selection('H4'), clipboard, {
      skipBlanks: true,
      transpose: true,
      mode: 'values',
    });
    const valuesOnly = await sheet.range('H4:I7').getValues();
    const valuesOnlyFormula = await sheet.range('H7').getFormulas();
    return {
      pasted,
      formula,
      covered,
      style,
      merges,
      rejection,
      unchanged,
      valuesOnly,
      valuesOnlyFormula,
    };
  }, renderer);

  expect(result).toEqual({
    pasted: [
      ['Heading', 0],
      [null, false],
      [60, null],
      ['', 71],
    ],
    formula: [['IF(TRUE,"",0)']],
    covered: [['Source covered note']],
    style: { italic: true },
    merges: [
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      { startRow: 3, endRow: 5, startColumn: 4, endColumn: 5 },
      { startRow: 5, endRow: 6, startColumn: 4, endColumn: 6 },
    ],
    rejection: 'INVALID_RANGE',
    unchanged: true,
    valuesOnly: [
      ['Heading', 0],
      [50, false],
      [60, 61],
      ['', 71],
    ],
    valuesOnlyFormula: [[null]],
  });
});
