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
