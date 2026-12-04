import { createWorkbookFile } from '@opensheetjs/core';
import { expect, test, type Page } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1200, height: 840 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const [sheet] = app.getWorkbook().getSheets();
      await sheet.range('A70').setValues([['Measure the occupied cell below the visible rows']]);
      await sheet.range('C1').setValues([['Wrap these words across several visible lines']]);
      await sheet.range('C1').setStyle({ wrap: true });
      await sheet.setColumnWidth(0, 90);
      await sheet.setColumnWidth(2, 75);
      await sheet.setColumnHidden(1, true);
      await sheet.setRowHidden(1, true);
      await sheet.setFreeze(1, 1);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('D3').bounds });
      const grid = app.getGrid()!;
      grid.setZoom(1.25);
      grid.scroller.scrollTop = 80;
      grid.scroller.scrollLeft = 60;
      await grid.ready();
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Fit', rows: 90, columns: 16 }] })),
  );
});

async function edge(page: Page, axis: 'row' | 'column') {
  return page.evaluate((axis) => {
    const app = window.opensheet;
    const grid = app.getGrid()!;
    const { x, y } = grid.contextPoint({ kind: 'cell', row: 0, column: 0 });
    const data = app.getWorkbook().sheetData(grid.activeSheetId);
    return axis === 'column'
      ? { x: x + (data.columns[data.columnOrder[0]]?.size ?? 128) * grid.getZoom(), y: y - 12 }
      : { x: x - 20, y: y + (data.rows[data.rowOrder[0]]?.size ?? 30) * grid.getZoom() };
  }, axis);
}

const read = (page: Page) =>
  page.evaluate(() => {
    const app = window.opensheet;
    const workbook = app.getWorkbook();
    const [sheet] = workbook.getSheets();
    const { rows, columns, rowOrder, columnOrder } = workbook.sheetData(sheet.id);
    return {
      revision: workbook.revision,
      width: columns[columnOrder[0]]?.size ?? 128,
      height: rows[rowOrder[0]]?.size ?? 30,
      hidden: [columns[columnOrder[1]]?.hidden, rows[rowOrder[1]]?.hidden],
      selection: app.selection.get(),
    };
  });

test('fits frozen row and column boundaries, preserving selection, history and hidden axes', async ({
  page,
}) => {
  const before = await read(page);
  const column = await edge(page, 'column');
  await page.mouse.move(column.x, column.y);
  await expect(page.getByRole('grid')).toHaveAttribute('title', 'Double-click to fit column width');
  await page.mouse.dblclick(column.x, column.y);
  await expect.poll(async () => (await read(page)).revision).toBe(before.revision + 1);
  const columnFit = await read(page);
  expect(columnFit.width).toBeGreaterThan(before.width);
  expect(columnFit.height).toBe(before.height);
  expect(columnFit.selection).toEqual(before.selection);
  const row = await edge(page, 'row');
  await page.mouse.dblclick(row.x, row.y);
  await expect.poll(async () => (await read(page)).revision).toBe(before.revision + 2);
  const fitted = await read(page);
  expect(fitted.height).toBeGreaterThan(before.height);
  expect(fitted.width).toBe(columnFit.width);
  expect(fitted.hidden).toEqual([true, true]);
  expect(fitted.selection).toEqual(before.selection);

  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.undo();
    await book.undo();
  });
  expect(await read(page)).toMatchObject({ width: before.width, height: before.height });
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await book.redo();
    await app.open(book.id);
  });
  expect(await read(page)).toMatchObject({
    width: fitted.width,
    height: fitted.height,
    hidden: [true, true],
  });
});

test('cancels a pending header fit after changing selection and skips read-only workbooks', async ({
  page,
}) => {
  const before = await read(page);
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const scan = book.scanCells.bind(book);
    book.scanCells = async (...args) => {
      const signal = args[1]?.signal;
      if (signal) {
        document.body.dataset.headerFit = 'started';
        await new Promise<void>((resolve, reject) => {
          signal.addEventListener(
            'abort',
            () => {
              document.body.dataset.headerFit = 'cancelled';
              reject(signal.reason);
            },
            { once: true },
          );
        });
      }
      return scan(...args);
    };
  });
  const border = await edge(page, 'column');
  await page.mouse.dblclick(border.x, border.y);
  await expect(page.locator('body')).toHaveAttribute('data-header-fit', 'started');
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('E4').bounds });
  });
  await expect(page.locator('body')).toHaveAttribute('data-header-fit', 'cancelled');
  expect(await read(page)).toMatchObject({ revision: before.revision, width: before.width });
  await page.getByLabel('Read only', { exact: true }).check();
  const frozen = await edge(page, 'column');
  await page.mouse.dblclick(frozen.x, frozen.y);
  expect(await read(page)).toMatchObject({ revision: before.revision, width: before.width });
  await expect(page.locator('body')).toHaveAttribute('data-header-fit', 'cancelled');
});

test('dragging header edges previews and commits one zoom-correct resize per axis', async ({
  page,
}) => {
  const before = await read(page);
  const grid = page.getByRole('grid');
  const guide = page.locator('.os-axis-resize-guide');
  const column = await edge(page, 'column');
  await page.mouse.move(column.x, column.y);
  await expect(grid).toHaveCSS('cursor', 'col-resize');
  await page.mouse.down();
  await page.mouse.move(column.x + 40, column.y, { steps: 4 });
  await expect(guide).toBeVisible();
  await expect(guide).toHaveAttribute('data-axis', 'column');
  expect(await read(page)).toEqual(before);
  await page.mouse.move(column.x, column.y);
  await page.mouse.up();
  await expect(guide).toBeHidden();
  expect(await read(page)).toEqual(before);
  await page.mouse.down();
  await page.mouse.move(column.x + 40, column.y, { steps: 4 });
  await page.mouse.up();
  await expect(guide).toBeHidden();
  await expect.poll(async () => (await read(page)).revision).toBe(before.revision + 1);
  expect(await read(page)).toMatchObject({ width: 122, height: before.height });

  const row = await edge(page, 'row');
  await page.mouse.move(row.x, row.y);
  await expect(grid).toHaveCSS('cursor', 'row-resize');
  await page.mouse.down();
  await page.mouse.move(row.x, row.y - 30, { steps: 3 });
  await expect(guide).toHaveAttribute('data-axis', 'row');
  await page.mouse.up();
  await expect(guide).toBeHidden();
  await expect.poll(async () => (await read(page)).revision).toBe(before.revision + 2);
  expect(await read(page)).toMatchObject({
    width: 122,
    height: 20,
    selection: before.selection,
    hidden: [true, true],
  });
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.undo();
    await book.undo();
  });
  expect(await read(page)).toMatchObject({ width: before.width, height: before.height });
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await book.redo();
    await app.open(book.id);
  });
  expect(await read(page)).toMatchObject({ width: 122, height: 20, hidden: [true, true] });
});

for (const interruption of ['Escape', 'edit', 'read-only', 'window blur', 'reopen'] as const) {
  test(`header resize cancels on ${interruption} without committing its preview`, async ({
    page,
  }) => {
    const before = await read(page);
    const guide = page.locator('.os-axis-resize-guide');
    const column = await edge(page, 'column');
    await page.mouse.move(column.x, column.y);
    await page.mouse.down();
    await page.mouse.move(column.x + 40, column.y);
    await expect(guide).toBeVisible();
    if (interruption === 'Escape') await page.keyboard.press('Escape');
    else if (interruption === 'read-only')
      await page.evaluate(() => window.opensheet.setMode('read'));
    else if (interruption === 'window blur')
      await page.evaluate(() => window.dispatchEvent(new Event('blur')));
    else if (interruption === 'reopen')
      await page.evaluate(() => {
        const app = window.opensheet;
        return app.open(app.getWorkbook().id);
      });
    else
      await page.evaluate(() =>
        window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range('A1')
          .setValues([[21]]),
      );
    await expect(guide).toBeHidden();
    await page.mouse.up();
    expect(await read(page)).toMatchObject({
      revision: before.revision + Number(interruption === 'edit'),
      width: before.width,
      height: before.height,
    });
    if (interruption !== 'reopen') expect((await read(page)).selection).toEqual(before.selection);
  });
}
