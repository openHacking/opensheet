import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

async function setup(page: Page) {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    (file) => window.opensheet.load(JSON.parse(file)),
    JSON.stringify(
      createWorkbookFile({
        sheets: [{ name: 'Data', rows: 300, columns: 26 }, { name: 'Rates' }],
      }),
    ),
  );
}

function pixel(page: Page, x: number, y: number) {
  return page.locator('.os-canvas').evaluate(
    (element, { x, y }) => {
      const ctx = (element as HTMLCanvasElement).getContext('2d')!;
      return Array.from(
        ctx.getImageData(Math.round(x * devicePixelRatio), Math.round(y * devicePixelRatio), 1, 1)
          .data,
      ).slice(0, 3);
    },
    { x, y },
  );
}

test('paints only the current conditional style when a dependency changes during a read', async ({
  page,
}) => {
  await setup(page);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [data, rates] = book.getSheets();
    await data.range('A1').setValues([[10]]);
    await data.range('A1').setStyle({ background: '#1450bc' });
    await rates.range('A1').setValues([[1]]);
    app.selection.set({ sheetId: data.id, ...data.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([20, 80, 188]);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [data] = book.getSheets();
    const canvas = app.getGrid()!.element.querySelector('canvas')!;
    const context = canvas.getContext('2d')!;
    const fill = context.fillRect.bind(context);
    canvas.dataset.oldStylePaints = '0';
    context.fillRect = (...args) => {
      if (context.fillStyle === '#d01020')
        canvas.dataset.oldStylePaints = String(Number(canvas.dataset.oldStylePaints) + 1);
      fill(...args);
    };
    const read = book.readViewportConditionalStyles.bind(book);
    book.readViewportConditionalStyles = async (...args) => {
      book.readViewportConditionalStyles = read;
      const held = await read(...args);
      await new Promise<void>((resolve) =>
        Object.assign(window, { releaseConditionalPaint: resolve }),
      );
      return held;
    };
    await data.setConditionalFormats([
      {
        id: 'warn',
        range: data.range('A1').bounds,
        condition: { kind: 'formula', expression: 'Rates!A1=1' },
        style: { background: '#d01020' },
        stopIfTrue: true,
      },
      {
        id: 'other',
        range: data.range('A1').bounds,
        condition: { kind: 'number', operator: 'gt', first: 0 },
        style: { background: '#157a32' },
        stopIfTrue: false,
      },
    ]);
  });
  await page.waitForFunction(() => 'releaseConditionalPaint' in window);
  await expect.poll(() => pixel(page, 58, 39)).toEqual([20, 80, 188]);
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[1]
      .range('A1')
      .setValues([[2]]);
    const release = (window as unknown as { releaseConditionalPaint: () => void })
      .releaseConditionalPaint;
    release();
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([21, 122, 50]);
  await expect(page.locator('.os-canvas')).toHaveAttribute('data-old-style-paints', '0');
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect.poll(() => pixel(page, 58, 39)).toEqual([208, 16, 32]);
  await page.getByRole('tab', { name: 'Rates', exact: true }).click();
  await page.evaluate(() => {
    const app = window.opensheet;
    const [, rates] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: rates.id, ...rates.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([255, 255, 255]);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([208, 16, 32]);
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
    const [data] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: data.id, ...data.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([208, 16, 32]);
  const base = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [data] = book.getSheets();
    const style = (await book.readCells(data.id, data.range('A1').bounds, { fields: ['style'] }))
      .cells[0].style;
    await data.setConditionalFormats([]);
    return style;
  });
  expect(base).toEqual({ background: '#1450bc' });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([20, 80, 188]);
});

test('keeps frozen formatting and visible merge anchors while omitting hidden and offscreen rows', async ({
  page,
}) => {
  await setup(page);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [data] = book.getSheets();
    await data.range('A1').setValues([[10]]);
    await data.range('A3:A210').merge();
    await data.setRowsHidden(5, 55, true);
    await data.setFreeze(1, 1);
    app.selection.set({ sheetId: data.id, ...data.range('B2').bounds });
    await data.setConditionalFormats([
      {
        id: 'frozen',
        range: data.range('A1').bounds,
        condition: { kind: 'number', operator: 'eq', first: 10 },
        style: { background: '#a50016' },
        stopIfTrue: false,
      },
      {
        id: 'merged',
        range: data.range('A3').bounds,
        condition: { kind: 'formula', expression: 'TRUE()' },
        style: { background: '#663bbc' },
        stopIfTrue: false,
      },
    ]);
    await app.getGrid()!.ready();
    const read = book.readViewportConditionalStyles.bind(book);
    book.readViewportConditionalStyles = async (...args) => {
      Object.assign(window, { requestedConditionalPositions: args[1] });
      return read(...args);
    };
    app.getGrid()!.scroller.scrollTop = 1200;
  });
  await page.waitForFunction(() => 'requestedConditionalPositions' in window);
  await expect.poll(() => pixel(page, 58, 39)).toEqual([165, 0, 22]);
  await expect.poll(() => pixel(page, 58, 70)).toEqual([102, 59, 188]);
  const asked = await page.evaluate(
    () =>
      (
        window as unknown as {
          requestedConditionalPositions: { row: number; column: number }[];
        }
      ).requestedConditionalPositions,
  );
  expect(asked).toContainEqual({ row: 0, column: 0 });
  expect(asked).toContainEqual({ row: 2, column: 0 });
  expect(asked.some(({ row }) => row >= 5 && row < 60)).toBe(false);
  expect(asked.some(({ row }) => row === 4 || row >= 150)).toBe(false);
  expect(new Set(asked.map(({ row, column }) => `${row}:${column}`)).size).toBe(asked.length);
});
