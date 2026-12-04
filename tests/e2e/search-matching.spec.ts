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

test('changing Find matching cancels a completed Worker response held by the host', async ({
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
  await page.getByRole('button', { name: 'Match whole cell', exact: true }).click();
  await expect(page.locator('.search-wrap')).not.toHaveAttribute('aria-busy', 'true');
  const aborted = await page.evaluate(() =>
    (window as Window & { releaseFind?: () => boolean }).releaseFind?.(),
  );
  expect(aborted).toBe(true);
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(selection);
  await expect(notice).toBeHidden();
  await find.press('Enter');
  await expect(notice).toHaveText('1 matching cells');
  expect(await page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(4);
});
