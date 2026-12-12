import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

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
