import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';
import type { Workbook } from '@opensheetjs/core';
import { workbookTool } from './workbook-tools.js';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('fits each column from its selected formatted cells and keeps the fitted widths in history', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const initial = await page.evaluate(async (coreUrl) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ coreUrl);
    const app = window.opensheet;
    await app.load(createWorkbookFile({ sheets: [{ name: 'Fitting', rows: 70, columns: 5 }] }));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('B65').setFormulas([['DATE(2024,1,2)']]);
    await sheet.range('B65').setStyle({ numberFormat: 'yyyy-mm-dd', fontSize: 18, bold: true });
    await sheet.range('C65').setValues([['A short row\nA much longer display line']]);
    await sheet.range('C65').setStyle({ wrap: true });
    await sheet.range('B67').setValues([['outside selected rows '.repeat(20)]]);
    await sheet.range('C1').setValues([['merged content '.repeat(20)]]);
    await sheet.range('C1:D1').merge();
    await sheet.setColumnWidth(1, 40);
    await sheet.setColumnWidth(2, 55);
    await sheet.setColumnHidden(2, true);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('B1:D66').bounds });
    const context = document.createElement('canvas').getContext('2d')!;
    const expectedWidth = (font: string, text: string) => {
      context.font = font;
      return Math.ceil(context.measureText(text).width + 20);
    };
    return {
      revision: book.revision,
      expected: [
        expectedWidth('600 18px Inter, -apple-system, sans-serif', '2024-01-02'),
        expectedWidth('13px Inter, -apple-system, sans-serif', 'A much longer display line'),
      ],
    };
  }, coreUrl);
  await workbookTool(page, 'fit-columns');
  const dialog = page.getByRole('dialog', { name: 'Fit column widths' });
  await expect(dialog).toContainText('Measure B1:D66');
  await dialog.getByRole('button', { name: 'Fit widths' }).press('Enter');
  await expect(dialog).toBeHidden();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const read = () => {
      const sheet = book.sheetData(book.getSheets()[0].id);
      return sheet.columnOrder.slice(1, 4).map((id) => sheet.columns[id] ?? null);
    };
    const fitted = read();
    const revision = book.revision;
    const selection = app.selection.get();
    await book.undo();
    const undone = read();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    return { fitted, revision, selection, undone, reopened: read() };
  });
  expect(result.revision).toBe(initial.revision + 1);
  expect(result.selection).toMatchObject({ startRow: 0, endRow: 66, startColumn: 1, endColumn: 4 });
  expect(result.fitted).toEqual([
    { size: initial.expected[0] },
    { size: initial.expected[1], hidden: true },
    null,
  ]);
  expect(result.undone).toEqual([{ size: 40 }, { size: 55, hidden: true }, null]);
  expect(result.reopened).toEqual(result.fitted);
  await page.getByLabel('Read only', { exact: true }).check();
  await workbookTool(page, 'fit-columns', true);
});

test('fits a date column from the local file review sample and downloads its explicit width', async ({
  page,
}, testInfo) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.locator('#file').setInputFiles({
    name: 'reviewed.xlsx',
    mimeType: 'application/octet-stream',
    buffer: readFileSync('benchmarks/local-file-review-reader-2026-12-03/reviewed.xlsx'),
  });
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Data', exact: true })).toBeVisible();
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('D1').bounds });
  });
  await workbookTool(page, 'fit-columns');
  const fit = page.getByRole('dialog', { name: 'Fit column widths' });
  await fit.getByRole('button', { name: 'Fit widths' }).click();
  await expect(fit).toBeHidden();
  const persisted = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const data = book.sheetData(sheet.id);
    return {
      size: data.columns[data.columnOrder[3]]?.size,
      value: await sheet.range('D1').getValues(),
      display: await sheet.range('D1').getDisplayValues(),
    };
  });
  expect(persisted.size).toBeGreaterThan(60);
  expect(persisted.value).toEqual([[45293]]);
  expect(persisted.display).toEqual([['2024-01-02']]);
  await page.locator('#export-xlsx').click();
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('fitted-date.xlsx');
  await (await download).saveAs(path);
  const file = XLSX.read(readFileSync(path), { cellStyles: true, cellNF: true });
  expect(file.Sheets.Data['!cols']?.[3]?.width).toBeGreaterThan(8);
  expect(file.Sheets.Data.D1).toMatchObject({ v: 45293, z: 'yyyy\\-mm\\-dd' });
});

for (const action of ['cancel', 'edit', 'selection', 'close'] as const) {
  test(`${action} during a pending fit prevents stale column width writes`, async ({ page }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const before = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('C1').setValues([['Measure this text']]);
      await sheet.setColumnWidth(2, 30);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('C1').bounds });
      const original = book.scanCells.bind(book);
      book.scanCells = async (...args: Parameters<Workbook['scanCells']>) => {
        book.scanCells = original;
        const response = await original(...args);
        return await new Promise((resolve) =>
          Object.assign(window, {
            releaseFit: () => resolve(response),
            fitSignal: args[1]?.signal,
          }),
        );
      };
      return book.revision;
    });
    await workbookTool(page, 'fit-columns');
    const dialog = page.getByRole('dialog', { name: 'Fit column widths' });
    const fit = dialog.getByRole('button', { name: 'Fit widths' });
    await fit.click();
    await page.waitForFunction(() => 'releaseFit' in window);
    if (action === 'cancel') await dialog.getByRole('button', { name: 'Cancel fitting' }).click();
    if (action === 'close') {
      await dialog.getByRole('button', { name: 'Close dialog' }).click();
      await page.waitForFunction(
        () => (window as typeof window & { fitSignal: AbortSignal }).fitSignal.aborted,
      );
    }
    if (action === 'edit')
      await page.evaluate(async () => {
        await window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range('C1')
          .setValues([['New display text']]);
      });
    if (action === 'selection')
      await page.evaluate(() => {
        const app = window.opensheet;
        const [sheet] = app.getWorkbook().getSheets();
        app.selection.set({ sheetId: sheet.id, ...sheet.range('D1').bounds });
      });
    const aborted = await page.evaluate(() => {
      const hooks = window as typeof window & { releaseFit: () => void; fitSignal: AbortSignal };
      hooks.releaseFit();
      return hooks.fitSignal.aborted;
    });
    if (action === 'cancel') {
      await expect(dialog).toContainText('Column fitting cancelled');
      await expect(fit).toBeFocused();
    }
    if (action === 'edit' || action === 'selection')
      await expect(dialog).toContainText('Workbook changed');
    if (action === 'close') await expect(dialog).toBeHidden();
    expect(aborted).toBe(action === 'cancel' || action === 'close');
    const read = () =>
      page.evaluate(() => {
        const book = window.opensheet.getWorkbook();
        const data = book.sheetData(book.getSheets()[0].id);
        return { revision: book.revision, size: data.columns[data.columnOrder[2]]?.size };
      });
    expect(await read()).toEqual({ revision: before + Number(action === 'edit'), size: 30 });
    if (action === 'cancel') {
      await fit.click();
      await expect(dialog).toBeHidden();
      expect((await read()).size).toBeGreaterThan(30);
    }
  });
}
