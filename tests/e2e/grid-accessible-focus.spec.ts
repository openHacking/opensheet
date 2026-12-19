import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

for (const mode of ['edit', 'read'] as const) {
  test(`Tab leaves the worksheet grid in both directions in ${mode} mode`, async ({ page }) => {
    await page.setViewportSize({ width: 390, height: 760 });
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const initial = await page.evaluate(
      async ({ file, mode }) => {
        const app = window.opensheet;
        await app.load(JSON.parse(file));
        app.setMode(mode);
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        app.selection.set({ sheetId: sheet.id, ...sheet.range('B2').bounds });
        await app.ready();
        return { selection: app.selection.get(), revision: book.revision };
      },
      {
        file: JSON.stringify(
          createWorkbookFile({
            sheets: [
              { name: 'Stock', rows: 100, columns: 24 },
              { name: 'Orders', rows: 8, columns: 4 },
            ],
          }),
        ),
        mode,
      },
    );
    const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
    const formula = page.getByRole('combobox', { name: 'Formula bar', exact: true });
    const horizontal = grid.getByRole('scrollbar', { name: 'Horizontal scroll' });
    const vertical = grid.getByRole('scrollbar', { name: 'Vertical scroll' });
    const switchSheet = page.getByRole('button', { name: 'Switch sheet', exact: true });

    await grid.focus();
    await page.keyboard.press('Tab');
    await expect(horizontal).toBeFocused();
    await page.keyboard.press('Tab');
    await expect(vertical).toBeFocused();
    await page.keyboard.press('Tab');
    await expect(switchSheet).toBeFocused();
    await page.keyboard.press('Shift+Tab');
    await expect(vertical).toBeFocused();
    await page.keyboard.press('Shift+Tab');
    await expect(horizontal).toBeFocused();
    await page.keyboard.press('Shift+Tab');
    await expect(grid).toBeFocused();
    await page.keyboard.press('Shift+Tab');
    await expect(formula).toBeFocused();

    expect(
      await page.evaluate(() => ({
        selection: window.opensheet.selection.get(),
        revision: window.opensheet.getWorkbook().revision,
      })),
    ).toEqual(initial);
  });
}

test('Tab commits a cell edit before returning to the page focus order', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      await app.ready();
    },
    JSON.stringify(
      createWorkbookFile({
        sheets: [
          { name: 'Stock', rows: 4, columns: 2 },
          { name: 'Orders', rows: 4, columns: 2 },
        ],
      }),
    ),
  );
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const editor = page.getByRole('textbox', { name: 'Edit cell', exact: true });
  const switchSheet = page.getByRole('button', { name: 'Switch sheet', exact: true });
  const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
  const scrollbars = await grid.getByRole('scrollbar').all();
  expect(scrollbars).toHaveLength(2);
  for (const scrollbar of scrollbars) {
    await expect(scrollbar).toHaveAttribute('aria-disabled', 'true');
    await expect(scrollbar).toHaveAttribute('tabindex', '-1');
  }

  await grid.focus();
  await page.keyboard.press('F2');
  await expect(editor).toBeFocused();
  await editor.fill('First value');
  await page.keyboard.press('Tab');
  await expect(grid).toBeFocused();
  await expect(grid.getByRole('gridcell')).toHaveAccessibleName('B1:');
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision + 1);

  await page.keyboard.press('F2');
  await expect(editor).toBeFocused();
  await editor.fill('Second value');
  await page.keyboard.press('Shift+Tab');
  await expect(grid).toBeFocused();
  await expect(grid.getByRole('gridcell')).toHaveAccessibleName('A1: First value');
  await page.keyboard.press('Tab');
  await expect(switchSheet).toBeFocused();

  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision + 2);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:B1').getValues(),
    ),
  ).toEqual([['First value', 'Second value']]);
});

test('grid exposes one named cell as keyboard navigation moves the active descendant', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const [stock, orders] = app.getWorkbook().getSheets();
      await stock.range('A1:B2').setValues([
        ['Item', 'Units'],
        ['Boxes', 12],
      ]);
      await orders.range('A1').setValues([['Pending']]);
      await app.getGrid()!.ready();
    },
    JSON.stringify(
      createWorkbookFile({
        sheets: [
          { name: 'Stock', rows: 8, columns: 4 },
          { name: 'Orders', rows: 9, columns: 5 },
        ],
      }),
    ),
  );

  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const cell = grid.getByRole('gridcell');
  const row = grid.getByRole('row');
  async function active(name: string, rowIndex: string, columnIndex: string) {
    await expect(cell).toHaveCount(1);
    await expect(cell).toHaveAccessibleName(name);
    await expect(row).toHaveAttribute('aria-rowindex', rowIndex);
    await expect(cell).toHaveAttribute('aria-colindex', columnIndex);
    const id = await cell.getAttribute('id');
    expect(id).toBeTruthy();
    await expect(grid).toHaveAttribute('aria-activedescendant', id!);
    return id;
  }

  await grid.focus();
  const a1 = await active('A1: Item', '1', '1');
  await grid.press('ArrowRight');
  const b1 = await active('B1: Units', '1', '2');
  expect(b1).not.toBe(a1);
  await grid.press('ArrowDown');
  const b2 = await active('B2: 12', '2', '2');
  expect(b2).not.toBe(b1);
  await expect(grid).toBeFocused();

  await page.evaluate(async () => {
    const app = window.opensheet;
    await app
      .getWorkbook()
      .getSheets()[0]
      .range('B2')
      .setValues([[25]]);
    await app.getGrid()!.ready();
  });
  expect(await active('B2: 25', '2', '2')).toBe(b2);

  await grid.press('ArrowUp');
  await grid.press('ArrowLeft');
  const stock = await active('A1: Item', '1', '1');
  await page.getByRole('tab', { name: 'Orders', exact: true }).press('Enter');
  const orders = await active('A1: Pending', '1', '1');
  expect(orders).not.toBe(stock);
  await expect(grid).toHaveAttribute('aria-rowcount', '9');
  await expect(grid).toHaveAttribute('aria-colcount', '5');
});

test('exposes selection bounds and merged spans without moving DOM focus', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const [sheet] = app.getWorkbook().getSheets();
      await sheet.range('B2').setValues([['Inventory']]);
      await sheet.range('D4').setValues([['Merged title']]);
      await sheet.range('D4:E5').merge();
      await sheet.setHeadersVisible(false);
      app.getGrid()!.setZoom(2);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('C3').bounds });
      app.setMode('read');
      await app.ready();
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Stock', rows: 10, columns: 6 }] })),
  );
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const cell = grid.getByRole('gridcell');
  const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
  await grid.focus();
  await expect(grid).toHaveAttribute('aria-readonly', 'true');
  await expect(grid).toHaveAttribute('aria-multiselectable', 'true');
  await expect(cell).toHaveAttribute('aria-selected', 'true');
  await grid.press('Shift+ArrowLeft');
  await expect(cell).toHaveAccessibleDescription('Selected B3 through C3');
  await grid.press('Shift+ArrowUp');
  await expect(cell).toHaveAccessibleDescription('Selected B2 through C3');
  await expect(cell).toHaveAccessibleName('B2: Inventory');
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowRight');
  await expect(cell).toHaveAccessibleName('C3:');
  await expect(cell).not.toHaveAttribute('aria-description', /.+/);
  await grid.press('Shift+Space');
  await expect(cell).toHaveAccessibleDescription('Selected A3 through F3');
  await grid.press('ArrowRight');
  await grid.press('Control+Space');
  await expect(cell).toHaveAccessibleDescription('Selected B1 through B10');
  await expect(grid).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);

  await page.evaluate(async () => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('E5').bounds });
    await app.ready();
  });
  await expect(cell).toHaveAccessibleName('D4: Merged title');
  await expect(cell).toHaveAttribute('aria-rowspan', '2');
  await expect(cell).toHaveAttribute('aria-colspan', '2');
  await expect(grid.getByRole('row')).toHaveAttribute('aria-rowindex', '4');
  await expect(cell).not.toHaveAttribute('aria-description', /.+/);
  await expect(grid).toBeFocused();
});

test('updates geometry in place and replaces the focus target for a new cell at one address', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const [sheet] = app.getWorkbook().getSheets();
      await sheet.range('B2').setValues([['Before insertion']]);
      await sheet.range('B2:C3').merge();
      app.selection.set({ sheetId: sheet.id, ...sheet.range('B2').bounds });
      await app.ready();
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Stock', rows: 6, columns: 5 }] })),
  );
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const cell = grid.getByRole('gridcell');
  await grid.focus();
  await expect(cell).toHaveAccessibleName('B2: Before insertion');
  await expect(cell).toHaveAttribute('aria-colspan', '2');
  const mergedId = await cell.getAttribute('id');
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('B2:C3').unmerge();
  });
  await expect(cell).toHaveAttribute('id', mergedId!);
  await expect(cell).not.toHaveAttribute('aria-rowspan', /.+/);
  await expect(cell).not.toHaveAttribute('aria-colspan', /.+/);
  await expect(cell).toHaveAccessibleDescription('Selected B2 through C3');

  await page.evaluate(async () => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('B2').bounds });
    await sheet.insertRows(1, 1);
    await app.ready();
  });
  await expect(cell).toHaveAccessibleName('B2:');
  await expect(cell).not.toHaveAttribute('id', mergedId!);
  await expect(grid).toHaveAttribute('aria-activedescendant', (await cell.getAttribute('id'))!);
  await expect(grid).toBeFocused();

  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.getWorkbook().undo();
    await app.ready();
  });
  await expect(cell).toHaveAccessibleName('B2: Before insertion');
  await expect(cell).not.toHaveAttribute('aria-description', /.+/);
  await expect(grid).toBeFocused();
});
