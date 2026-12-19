import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { workbookTool } from './workbook-tools.js';

async function setup(page: Page) {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    (source) => window.opensheet.load(JSON.parse(source)),
    JSON.stringify(
      createWorkbookFile({
        sheets: [{ name: 'Data', rows: 80, columns: 5 }, { name: 'Rates' }],
      }),
    ),
  );
}

test('fits conditional fonts like direct styles and keeps the dimensions in history', async ({
  page,
}) => {
  await setup(page);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const [data, rates] = app.getWorkbook().getSheets();
    await rates.range('A1').setValues([[1]]);
    await document.fonts.ready;
    // Give the fixture stable metrics even if the fallback font has equal widths at both weights.
    const canvas = CanvasRenderingContext2D.prototype;
    const measure = canvas.measureText;
    canvas.measureText = function (text) {
      const metrics = measure.call(this, text);
      if (/^W+$/.test(text)) {
        const bold = /^(?:600|bold)\s/.test(this.font);
        Object.defineProperty(metrics, 'width', { value: text.length * (bold ? 12 : 10) });
      }
      return metrics;
    };
    const text = 'W'.repeat(30);
    await data.setColumnWidth(0, 320);
    await data.setRowsHeight(0, 3, 35);
    await data.setColumnsWidth(2, 3, 35);
    const wrapped = { wrap: true } as const;
    const bold = { bold: true };
    await data.range('A1:A3').setValues([[text], [text], [text]]);
    await data.range('A1:A3').setStyle(wrapped);
    await data.range('A2').setStyle({ ...wrapped, ...bold });
    await data.range('C65:E65').setValues([[text, text, text]]);
    await data.range('D65').setStyle(bold);
    await data.setConditionalFormats([
      {
        id: 'row-font',
        range: data.range('A1').bounds,
        condition: { kind: 'formula', expression: 'Rates!$A$1=1' },
        style: bold,
        stopIfTrue: true,
      },
      {
        id: 'row-lower-priority',
        range: data.range('A1').bounds,
        condition: { kind: 'formula', expression: 'Rates!$A$1=1' },
        style: { bold: false },
        stopIfTrue: false,
      },
      {
        id: 'columns-font',
        range: data.range('C65').bounds,
        condition: { kind: 'formula', expression: 'Rates!$A$1=1' },
        style: bold,
        stopIfTrue: false,
      },
      {
        id: 'nonmatch',
        range: data.range('E65').bounds,
        condition: { kind: 'formula', expression: 'Rates!$A$1=2' },
        style: bold,
        stopIfTrue: false,
      },
    ]);
    app.selection.set({ sheetId: data.id, ...data.range('A1:A3').bounds });
  });

  await workbookTool(page, 'fit-rows');
  const rows = page.getByRole('dialog', { name: 'Fit row heights' });
  await rows.getByRole('button', { name: 'Fit heights' }).click();
  await expect(rows).toBeHidden();
  await page.evaluate(() => {
    const app = window.opensheet;
    const [data] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: data.id, ...data.range('C1:E65').bounds });
  });
  await workbookTool(page, 'fit-columns');
  const columns = page.getByRole('dialog', { name: 'Fit column widths' });
  await columns.getByRole('button', { name: 'Fit widths' }).click();
  await expect(columns).toBeHidden();

  const sizes = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const read = () => {
      const sheet = book.sheetData(book.getSheets()[0].id);
      return {
        rows: sheet.rowOrder.slice(0, 3).map((id) => sheet.rows[id]?.size),
        columns: sheet.columnOrder.slice(2, 5).map((id) => sheet.columns[id]?.size),
      };
    };
    const fitted = read();
    const undo = [await book.undo(), await book.undo()];
    const original = read();
    const redo = [await book.redo(), await book.redo()];
    await app.open(book.id);
    book = app.getWorkbook();
    return { fitted, undo, original, redo, reopened: read() };
  });
  expect(sizes.fitted.rows[0]).toBe(sizes.fitted.rows[1]);
  expect(sizes.fitted.rows[0]).toBeGreaterThan(sizes.fitted.rows[2]!);
  expect(sizes.fitted.columns[0]).toBe(sizes.fitted.columns[1]);
  expect(sizes.fitted.columns[0]).toBeGreaterThan(sizes.fitted.columns[2]!);
  expect(sizes.original).toEqual({ rows: [35, 35, 35], columns: [35, 35, 35] });
  expect(sizes.undo).toEqual([true, true]);
  expect(sizes.redo).toEqual([true, true]);
  expect(sizes.reopened).toEqual(sizes.fitted);
});

for (const interruption of ['cancel', 'dependency edit'] as const) {
  test(`a ${interruption} during conditional measurement keeps the saved width`, async ({
    page,
  }) => {
    await setup(page);
    const revision = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [data, rates] = book.getSheets();
      await rates.range('A1').setValues([[1]]);
      await data.range('C65').setValues([['Conditional text that extends beyond the column']]);
      await data.setColumnWidth(2, 35);
      await data.setConditionalFormats([
        {
          id: 'offscreen',
          range: data.range('C65').bounds,
          condition: { kind: 'formula', expression: 'Rates!$A$1=1' },
          style: { bold: true },
          stopIfTrue: false,
        },
      ]);
      app.selection.set({ sheetId: data.id, ...data.range('C1:C65').bounds });
      const read = book.readViewportConditionalStyles.bind(book);
      book.readViewportConditionalStyles = async (...args) => {
        const [, positions, , signal] = args;
        if (positions.length !== 1 || positions[0].row !== 64) return read(...args);
        book.readViewportConditionalStyles = read;
        const styles = await read(...args);
        await new Promise<void>((resolve) =>
          Object.assign(window, { releaseFitStyles: resolve, fitStylesSignal: signal }),
        );
        return styles;
      };
      return book.revision;
    });

    await workbookTool(page, 'fit-columns');
    const dialog = page.getByRole('dialog', { name: 'Fit column widths' });
    const fit = dialog.getByRole('button', { name: 'Fit widths' });
    await fit.click();
    await page.waitForFunction(() => 'releaseFitStyles' in window);
    if (interruption === 'cancel') {
      await dialog.getByRole('button', { name: 'Cancel fitting' }).click();
    } else {
      await page.evaluate(() =>
        window.opensheet
          .getWorkbook()
          .getSheets()[1]
          .range('A1')
          .setValues([[2]]),
      );
    }
    const aborted = await page.evaluate(() => {
      const hooks = window as typeof window & {
        releaseFitStyles: () => void;
        fitStylesSignal: AbortSignal;
      };
      hooks.releaseFitStyles();
      return hooks.fitStylesSignal.aborted;
    });
    await expect(dialog).toContainText(
      interruption === 'cancel' ? 'Column fitting cancelled' : 'Workbook changed',
    );
    expect(aborted).toBe(interruption === 'cancel');
    const read = () =>
      page.evaluate(() => {
        const book = window.opensheet.getWorkbook();
        const sheet = book.sheetData(book.getSheets()[0].id);
        return { revision: book.revision, width: sheet.columns[sheet.columnOrder[2]]?.size };
      });
    expect(await read()).toEqual({
      revision: revision + Number(interruption === 'dependency edit'),
      width: 35,
    });
    if (interruption === 'cancel') {
      await expect(fit).toBeFocused();
      await fit.click();
      await expect(dialog).toBeHidden();
      expect((await read()).width).toBeGreaterThan(35);
    }
  });
}
