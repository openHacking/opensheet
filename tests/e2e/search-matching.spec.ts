import { expect, test } from '@playwright/test';

test('find combines case and whole-cell matching within a captured selection', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet
      .range('A1:A7')
      .setValues([['item'], ['ITEM'], ['item fee'], ['other ITEM'], [null], [null], ['item']]);
    await sheet.range('A6').setFormulas([['"item"']]);
    app.selection.set({
      sheetId: sheet.id,
      startRow: 0,
      endRow: 6,
      startColumn: 0,
      endColumn: 1,
    });
    return book.revision;
  });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const notice = page.locator('#notice');
  const matchCase = page.getByRole('button', { name: 'Match case', exact: true });
  const wholeCell = page.getByRole('button', { name: 'Match whole cell', exact: true });
  const scope = page.getByRole('button', { name: 'Find within selection', exact: true });
  const search = async (key: string, count: number, row: number) => {
    await find.press(key);
    await expect(notice).toHaveText(`${count} matching cells`);
    await expect
      .poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow))
      .toBe(row);
  };
  await expect(matchCase).toHaveAttribute('aria-pressed', 'false');
  await expect(wholeCell).toHaveAttribute('aria-pressed', 'false');
  await scope.click();
  await find.fill('item');
  await search('Enter', 5, 0);
  await search('Enter', 5, 1);
  await matchCase.press('Space');
  await expect(matchCase).toHaveAttribute('aria-pressed', 'true');
  await expect(notice).toBeHidden();
  await search('Enter', 3, 0);
  await wholeCell.click();
  await expect(wholeCell).toHaveAttribute('aria-pressed', 'true');
  await search('Shift+Enter', 2, 5);
  await search('Shift+Enter', 2, 0);
  await search('Shift+Enter', 2, 5);
  await matchCase.click();
  await search('Enter', 3, 0);
  await search('Enter', 3, 1);
  await wholeCell.click();
  await search('Enter', 5, 0);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  const searchWidth = await page.locator('.search-wrap').evaluate((wrap) => ({
    content: wrap.scrollWidth,
    available: wrap.clientWidth,
  }));
  expect(searchWidth.content).toBeLessThanOrEqual(searchWidth.available);
});

test('find navigates stored formulas within the captured range in a narrow read-only editor', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([['=SUM(1,2)']]);
    await sheet
      .range('A2:A5')
      .setFormulas([['SUM(1,2)'], ['sum(1,2)'], ['IF(TRUE,"",SUM(1,2))'], ['SUM(1,2)']]);
    await sheet.setRowHidden(2, true);
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 });
    app.setMode('read');
    return book.revision;
  });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const formulas = page.getByRole('button', { name: 'Search formulas', exact: true });
  const replace = page.getByRole('button', { name: 'Replace literal text' });
  const filter = page.getByRole('button', { name: 'Filter column by search' });
  const notice = page.locator('#notice');
  const search = async (key: string, count: number, row: number) => {
    await find.press(key);
    await expect(notice).toHaveText(`${count} matching cells`);
    await expect
      .poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow))
      .toBe(row);
  };
  await page.getByRole('button', { name: 'Find within selection', exact: true }).click();
  await expect(formulas).toHaveAttribute('aria-pressed', 'false');
  await find.fill('SUM(1,2)');
  await search('Enter', 1, 0);
  await formulas.press('Space');
  await expect(formulas).toHaveAttribute('aria-pressed', 'true');
  await expect(replace).toBeDisabled();
  await expect(filter).toBeDisabled();
  await expect(notice).toBeHidden();
  await search('Enter', 2, 1);
  await search('Shift+Enter', 2, 3);
  await search('Enter', 2, 1);
  await page.getByRole('button', { name: 'Include hidden cells' }).click();
  await search('Enter', 3, 1);
  await page.getByRole('button', { name: 'Match whole cell' }).click();
  await find.fill('=SUM(1,2)');
  await search('Enter', 2, 1);
  await page.getByRole('button', { name: 'Match case' }).click();
  await search('Enter', 1, 1);
  await formulas.press('Space');
  await expect(formulas).toHaveAttribute('aria-pressed', 'false');
  await expect(replace).toBeEnabled();
  await expect(filter).toBeEnabled();
  await search('Enter', 1, 0);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  expect(
    await page.locator('.search-wrap').evaluate((wrap) => wrap.scrollWidth <= wrap.clientWidth),
  ).toBe(true);
});

for (const [option, row] of [
  ['Match whole cell', 4],
  ['Search formulas', 5],
] as const) {
  test(`changing ${option} cancels a completed Worker response held by the host`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const selection = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book
        .getSheets()[0]
        .range('A4:A5')
        .setValues([['late match suffix'], ['late match']]);
      await book
        .getSheets()[0]
        .range('A6')
        .setFormulas([['LEN("late match")']]);
      const search = book.search.bind(book);
      book.search = async (...args) => {
        book.search = search;
        const result = await search(...args);
        return new Promise((resolve) => {
          Object.assign(window, {
            releaseFind: () => {
              resolve(result);
              return args[3]?.signal?.aborted;
            },
          });
        });
      };
      return app.selection.get();
    });
    const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
    const notice = page.locator('#notice');
    await find.fill('late match');
    await find.press('Enter');
    await page.waitForFunction(() => 'releaseFind' in window);
    await page.getByRole('button', { name: option, exact: true }).click();
    await expect(page.locator('.search-wrap')).not.toHaveAttribute('aria-busy', 'true');
    const aborted = await page.evaluate(() =>
      (window as Window & { releaseFind?: () => boolean }).releaseFind?.(),
    );
    expect(aborted).toBe(true);
    expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(selection);
    await expect(notice).toBeHidden();
    await find.press('Enter');
    await expect(notice).toHaveText('1 matching cells');
    expect(await page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(row);
  });
}
