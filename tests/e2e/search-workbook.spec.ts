import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test('find wraps across visible sheets in tab order with the query focused', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const snapshot = JSON.stringify(
    createWorkbookFile({
      sheets: [
        { name: 'First', rows: 6, columns: 3 },
        { name: 'Hidden', rows: 6, columns: 3 },
        { name: 'Empty', rows: 6, columns: 2 },
        { name: 'Last', rows: 6, columns: 1 },
      ],
    }),
  );
  const seeded = await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const book = app.getWorkbook();
    const [first, , , last] = book.getSheets();
    await book.transaction({}, async (tx) => {
      const [first, hidden, , last] = tx.getSheets();
      await first.range('B1').setValues([['needle']]);
      await first.range('A2:A3').setValues([['needle'], ['needle']]);
      await first.range('A4').setFormulas([['IF(TRUE,"",LEN("needle"))']]);
      await first.setRowHidden(2, true);
      await hidden.range('A1').setValues([['needle']]);
      await hidden.range('A2').setFormulas([['LEN("needle")']]);
      await hidden.setHidden(true);
      await last.range('A2').setValues([['needle']]);
      await last.range('A3').setFormulas([['LEN("needle")']]);
    });
    app.selection.set({ sheetId: last.id, startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 });
    app.setMode('read');
    return { revision: book.revision, first: first.id, last: last.id };
  }, snapshot);

  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const workbook = page.getByRole('button', { name: 'Search workbook', exact: true });
  const scope = page.getByRole('button', { name: 'Find within selection', exact: true });
  const formulas = page.getByRole('button', { name: 'Search formulas', exact: true });
  const replace = page.getByRole('button', { name: 'Replace literal text' });
  const filter = page.getByRole('button', { name: 'Filter column by search' });
  const search = async (key: string, count: number, sheetId: string, row: number, column = 0) => {
    await find.press(key);
    await expect(page.locator('#notice')).toHaveText(`${count} matching cells`);
    await expect
      .poll(() => page.evaluate(() => window.opensheet.selection.get()))
      .toMatchObject({
        sheetId,
        startRow: row,
        startColumn: column,
      });
    await expect(find).toBeFocused();
  };
  await scope.click();
  await expect(scope).toHaveAttribute('aria-pressed', 'true');
  await find.fill('needle');
  await search('Enter', 1, seeded.last, 1);
  await workbook.press('Space');
  await expect(workbook).toHaveAttribute('aria-pressed', 'true');
  await expect(scope).toHaveAttribute('aria-pressed', 'false');
  await expect(scope).toBeDisabled();
  await expect(replace).toBeDisabled();
  await expect(filter).toBeDisabled();
  await search('Enter', 3, seeded.first, 0, 1);
  await search('Enter', 3, seeded.first, 1);
  await search('Enter', 3, seeded.last, 1);
  await expect(page.getByRole('tab', { name: 'Last', exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await expect(page.getByRole('tab', { name: 'Hidden', exact: true })).toHaveCount(0);
  await search('Enter', 3, seeded.first, 0, 1);
  await search('Shift+Enter', 3, seeded.last, 1);
  await search('Shift+Enter', 3, seeded.first, 1);
  await page.getByRole('button', { name: 'Include hidden cells' }).click();
  await search('Enter', 4, seeded.first, 0, 1);
  await formulas.press('Space');
  await search('Shift+Enter', 2, seeded.last, 2);
  await search('Shift+Enter', 2, seeded.first, 3);
  await workbook.press('Space');
  await expect(scope).toBeEnabled();
  await expect(replace).toBeDisabled();
  await search('Enter', 1, seeded.first, 3);
  await formulas.press('Space');
  await expect(replace).toBeEnabled();
  await expect(filter).toBeEnabled();
  await expect(find).toHaveValue('needle');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(seeded.revision);
  expect(
    await page.locator('.search-wrap').evaluate((el) => el.scrollWidth <= el.clientWidth),
  ).toBe(true);
});

test('leaving workbook search aborts a pending sheet and prevents later scans', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const origin = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [first] = book.getSheets();
    const later = await book.addSheet('Later match');
    await first.range('A4').setValues([['needle']]);
    await later.range('A1').setValues([['needle']]);
    const original = book.search.bind(book);
    let calls = 0;
    book.search = async (...args) => {
      calls++;
      const response = await original(...args);
      if (calls !== 1) return response;
      return new Promise((resolve) => {
        Object.assign(window, {
          releaseWorkbookFind: () => {
            resolve(response);
            return args[3]?.signal?.aborted;
          },
          workbookFindCalls: () => calls,
        });
      });
    };
    return app.selection.get();
  });
  const workbook = page.getByRole('button', { name: 'Search workbook', exact: true });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  await workbook.click();
  await find.fill('needle');
  await find.press('Enter');
  await page.waitForFunction(() => 'releaseWorkbookFind' in window);
  await workbook.click();
  await expect(page.locator('.search-wrap')).not.toHaveAttribute('aria-busy', 'true');
  const result = await page.evaluate(async () => {
    const host = window as Window & {
      releaseWorkbookFind?: () => boolean;
      workbookFindCalls?: () => number;
    };
    const aborted = host.releaseWorkbookFind?.();
    await new Promise(requestAnimationFrame);
    return {
      aborted,
      calls: host.workbookFindCalls?.(),
      selection: window.opensheet.selection.get(),
    };
  });
  expect(result).toEqual({ aborted: true, calls: 1, selection: origin });
  await expect(page.locator('#notice')).toBeHidden();
  await find.press('Enter');
  await expect(page.locator('#notice')).toHaveText('1 matching cells');
});
