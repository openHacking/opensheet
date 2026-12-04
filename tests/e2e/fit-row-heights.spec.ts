import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';
import type { Workbook } from '@opensheetjs/core';
import { workbookTool } from './workbook-tools.js';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('fits wrapped and large text by row, preserves visibility, and writes XLSX heights', async ({
  page,
}, testInfo) => {
  await page.addInitScript(() => {
    const fill = CanvasRenderingContext2D.prototype.fillText;
    const baselines: { text: string; y: number }[] = [];
    Object.assign(window, { fittedBaselines: baselines });
    CanvasRenderingContext2D.prototype.fillText = function (...args: Parameters<typeof fill>) {
      if (args[0] === 'WWW' || args[0] === 'End') baselines.push({ text: args[0], y: args[2] });
      fill.apply(this, args);
    };
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const initial = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(createWorkbookFile({ sheets: [{ name: 'Fitting', rows: 10, columns: 6 }] }));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const context = document.createElement('canvas').getContext('2d')!;
    context.font = '600 16px Inter, -apple-system, sans-serif';
    const width = Math.ceil(20 + context.measureText('WWW').width);
    await sheet.setColumnWidth(0, width);
    await sheet.range('A1').setValues([['WWWWWW\r\nEnd']]);
    await sheet.range('A1').setStyle({ wrap: true, fontSize: 16, bold: true });
    await sheet.range('B2').setValues([['Large type']]);
    await sheet.range('B2').setStyle({ fontSize: 32 });
    await sheet.range('A3').setValues([['Single line']]);
    await sheet.range('A4').setValues([['Merged\nacross\ncolumns']]);
    await sheet.range('A4:B4').setStyle({ wrap: true });
    await sheet.range('A4:B4').merge();
    await sheet.range('C4').setValues([['Hidden column\nwith\nmany\nlines']]);
    await sheet.range('C4').setStyle({ wrap: true });
    await sheet.setColumnHidden(2, true);
    await sheet.range('D1').setValues([['Outside\nthis\nselected\nrange']]);
    await sheet.range('D1').setStyle({ wrap: true, fontSize: 35 });
    await sheet.setRowHeight(0, 38);
    await sheet.setRowHeight(1, 42);
    await sheet.setRowHidden(1, true);
    await sheet.setRowHeight(3, 37);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:C4').bounds });
    return { revision: book.revision, width };
  }, coreUrl);
  const applyFit = async () => {
    await workbookTool(page, 'fit-rows');
    const fit = page.getByRole('dialog', { name: 'Fit row heights' });
    await expect(fit).toContainText('Measure A1:C4');
    await fit.getByRole('button', { name: 'Fit heights' }).press('Enter');
    await expect(fit).toBeHidden();
  };
  await applyFit();
  await expect
    .poll(() =>
      page.evaluate(() => {
        const { fittedBaselines } = window as typeof window & {
          fittedBaselines: { text: string; y: number }[];
        };
        const last = fittedBaselines.slice(-3);
        return {
          text: last.map(({ text }) => text),
          spacing: last.slice(1).map(({ y }, index) => Math.round(y - last[index].y)),
        };
      }),
    )
    .toEqual({ text: ['WWW', 'WWW', 'End'], spacing: [22, 22] });
  await applyFit();
  const state = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const read = () => {
      const sheet = book.sheetData(book.getSheets()[0].id);
      return {
        width: sheet.columns[sheet.columnOrder[0]]?.size,
        rows: sheet.rowOrder.slice(0, 4).map((id) => sheet.rows[id] ?? null),
      };
    };
    const fitted = read();
    const revision = book.revision;
    await book.undo();
    const undone = read();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    return { fitted, undone, revision, reopened: read() };
  });
  expect(state.revision).toBe(initial.revision + 1);
  expect(state.fitted).toEqual({
    width: initial.width,
    rows: [{ size: 72 }, { size: 54, hidden: true }, null, { size: 37 }],
  });
  expect(state.undone.rows).toEqual([{ size: 38 }, { size: 42, hidden: true }, null, { size: 37 }]);
  expect(state.reopened).toEqual(state.fitted);

  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('fitted-rows.xlsx');
  await (await download).saveAs(path);
  const file = XLSX.read(readFileSync(path), { cellStyles: true });
  expect(file.Sheets.Fitting['!rows']?.[0]).toMatchObject({ hpt: 54 });
  expect(file.Sheets.Fitting['!rows']?.[1]).toMatchObject({ hpt: 40.5, hidden: true });
  await page.getByLabel('Read only', { exact: true }).check();
  await workbookTool(page, 'fit-rows', true);
});

test('rejects stale column sizing inputs and aborts an over-budget fit without writing', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const before = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(createWorkbookFile({ sheets: [{ name: 'Fitting', rows: 50, columns: 3 }] }));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A40').setValues(Array.from({ length: 40 }, () => ['i'.repeat(4096)]));
    await sheet.range('A1:A40').setStyle({ wrap: true });
    await sheet.setColumnWidth(0, 1900);
    await sheet.setRowHeight(0, 50);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:A40').bounds });
    const original = book.scanCells.bind(book);
    book.scanCells = async (...args: Parameters<Workbook['scanCells']>) => {
      book.scanCells = original;
      const response = await original(...args);
      return await new Promise((resolve) =>
        Object.assign(window, { releaseFit: () => resolve(response) }),
      );
    };
    return book.revision;
  }, coreUrl);
  await workbookTool(page, 'fit-rows');
  const dialog = page.getByRole('dialog', { name: 'Fit row heights' });
  const fit = dialog.getByRole('button', { name: 'Fit heights' });
  await fit.click();
  await page.waitForFunction(() => 'releaseFit' in window);
  await page.evaluate(async () => {
    await window.opensheet.getWorkbook().getSheets()[0].setColumnWidth(0, 2000);
    (window as typeof window & { releaseFit: () => void }).releaseFit();
  });
  await expect(dialog).toContainText('Workbook changed');
  await dialog.getByRole('button', { name: 'Close dialog' }).click();
  await workbookTool(page, 'fit-rows');
  await fit.click();
  await expect(dialog).toContainText('Select a smaller range to fit its rows');
  const result = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const data = book.sheetData(book.getSheets()[0].id);
    return {
      revision: book.revision,
      rows: data.rowOrder
        .slice(0, 40)
        .filter((id) => data.rows[id]?.size !== undefined)
        .map((id) => data.rows[id]?.size),
    };
  });
  expect(result).toEqual({ revision: before + 1, rows: [50] });
});

test('bounds dispersed resize commands and groups adjacent rows of the same height', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const before = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(createWorkbookFile({ sheets: [{ name: 'Fitting', rows: 513, columns: 2 }] }));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A513').setStyle({ fontSize: 32 });
    await sheet
      .range('A1:A513')
      .setValues(Array.from({ length: 513 }, (_, index) => [index % 2 ? null : 'Tall']));
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:A513').bounds });
    return book.revision;
  }, coreUrl);
  await workbookTool(page, 'fit-rows');
  const dialog = page.getByRole('dialog', { name: 'Fit row heights' });
  const fit = dialog.getByRole('button', { name: 'Fit heights' });
  await fit.click();
  await expect(dialog).toContainText('Select a smaller range to fit its rows');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before);
  await dialog.getByRole('button', { name: 'Close dialog' }).click();
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1:A513')
      .setValues(Array.from({ length: 513 }, () => ['Tall']));
  });
  await workbookTool(page, 'fit-rows');
  await fit.click();
  await expect(dialog).toBeHidden();
  const result = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.sheetData(book.getSheets()[0].id);
    return {
      revision: book.revision,
      heights: sheet.rowOrder.map((id) => sheet.rows[id]?.size),
    };
  });
  expect(result.revision).toBe(before + 2);
  expect(result.heights).toEqual(Array(513).fill(54));
});
