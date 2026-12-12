import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test('Find navigates rendered matches and can include hidden and filtered cells', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const revision = await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      for (const cell of ['A2', 'A3', 'B4', 'C5', 'D6', 'A8', 'A9']) {
        await sheet.range(cell).setValues([['find target']]);
      }
      await sheet.range('D6:E7').merge();
      await sheet.setRowHidden(1, true);
      await sheet.setColumnHidden(1, true);
      await sheet.setColumnHidden(3, true);
      await sheet.setRowHidden(5, true);
      await sheet.setRowHidden(7, true);
      await sheet
        .range('F2:F9')
        .setValues([[true], [false], [true], [true], [true], [true], [true], [true]]);
      await sheet.setFilter({
        mode: 'all',
        headerRows: 1,
        criteria: [{ column: 5, operator: 'eq', value: true }],
      });
      return book.revision;
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Search', rows: 9, columns: 6 }] })),
  );
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const address = page.getByRole('textbox', { name: 'Cell address', exact: true });
  const count = page.locator('#notice');
  expect((await find.boundingBox())?.width).toBeGreaterThanOrEqual(100);
  const search = async (key: string, match: string, total: number) => {
    await find.press(key);
    await expect(address).toHaveValue(match);
    await expect(count).toHaveText(`${total} matching cells`);
  };
  await find.fill('find target');
  await search('Enter', 'C5', 3);
  await search('Enter', 'D6:E7', 3);
  await search('Enter', 'A9', 3);
  await search('Enter', 'C5', 3);
  await search('Shift+Enter', 'A9', 3);

  const includeHidden = page.getByRole('button', { name: 'Include hidden cells', exact: true });
  await expect(includeHidden).toHaveAttribute('aria-pressed', 'false');
  await includeHidden.press('Space');
  await expect(includeHidden).toHaveAttribute('aria-pressed', 'true');
  await search('Enter', 'A2', 7);
  await search('Enter', 'A3', 7);
  await includeHidden.press('Space');
  await search('Enter', 'C5', 3);
  await page.getByRole('button', { name: 'Replace literal text' }).click();
  await expect(
    page
      .getByRole('dialog', { name: 'Replace text' })
      .getByText('Replace includes hidden and filtered cells in the chosen range.'),
  ).toBeVisible();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  await page.getByRole('dialog', { name: 'Replace text' }).press('Escape');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const query = 'find target';
    const visible = () => book.search(sheet.id, query, -1, { visibleOnly: true });
    const scoped = await book.search(sheet.id, query, -1, {
      visibleOnly: true,
      range: sheet.range('D6').bounds,
    });
    const all = await book.search(sheet.id, query);
    await sheet.setColumnHidden(4, true);
    const hiddenMerge = await visible();
    await book.undo();
    const undone = await visible();
    await app.open(book.id);
    book = app.getWorkbook();
    return { scoped, all, hiddenMerge, undone, reopened: await visible() };
  });
  expect(result).toEqual({
    scoped: { count: 1, match: { row: 5, column: 3 } },
    all: { count: 7, match: { row: 1, column: 0 } },
    hiddenMerge: { count: 2, match: { row: 4, column: 2 } },
    undone: { count: 3, match: { row: 4, column: 2 } },
    reopened: { count: 3, match: { row: 4, column: 2 } },
  });
});
