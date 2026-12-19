import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test('explains a selected formula error without changing the workbook or a draft', async ({
  page,
}) => {
  await page.goto('/#budget');
  await page.waitForFunction(() => !!window.opensheet?.selection.get());
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(() => window.opensheet.ready());
  const before = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book.getSheets()[0].range('A1').setInput('=1/0');
    return book.revision;
  });
  const button = page.getByRole('button', { name: 'Explain formula error #DIV/0!' });
  await expect(button).toBeVisible();
  await button.focus();
  await button.press('Enter');
  await expect(button).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('.os-formula-error-details')).toContainText('referenced cell');
  await button.press('Escape');
  await expect(button).toHaveAttribute('aria-expanded', 'false');
  const input = page.getByRole('combobox', { name: 'Formula bar', exact: true });
  await input.fill('=2+2');
  await expect(button).toBeHidden();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before);
  await input.press('Enter');
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(before + 1);
  await expect(button).toBeHidden();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([[4]]);
});

test('follows propagated errors and clears stale explanations after recalculation and selection', async ({
  page,
}) => {
  await page.goto('/#budget');
  await page.waitForFunction(() => !!window.opensheet?.selection.get());
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.range('A1').setInput('=1/0');
    await sheet.range('B1').setInput('=A1');
    const selection = window.opensheet.selection.get()!;
    window.opensheet.selection.set({ ...selection, startColumn: 1, endColumn: 2 });
  });
  const button = page.getByRole('button', { name: 'Explain formula error #DIV/0!' });
  await expect(button).toBeVisible();
  await button.focus();
  await button.press('Enter');
  await expect(page.locator('.os-formula-error-details')).toContainText(
    'may originate in a referenced cell',
  );
  await page.evaluate(async () => {
    await window.opensheet.getWorkbook().getSheets()[0].range('A1').setInput('=1/1');
  });
  await expect(button).toBeHidden();
  await expect(page.locator('.os-formula-error-details')).toBeHidden();
  await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toBeFocused();
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.range('A1').setInput('=1/0');
  });
  await expect(button).toBeVisible();
  await button.focus();
  await button.press('Enter');
  await page.evaluate(() => {
    const selection = window.opensheet.selection.get()!;
    window.opensheet.selection.set({ ...selection, startColumn: 2, endColumn: 3 });
  });
  await expect(button).toBeHidden();
  await expect(page.locator('.os-formula-error-details')).toBeHidden();
  await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toBeFocused();
});

test('keeps error guidance inside a narrow editor and preserves focus moved elsewhere', async ({
  page,
}) => {
  await page.setViewportSize({ width: 700, height: 650 });
  await page.goto('/#budget');
  await page.waitForFunction(() => !!window.opensheet?.selection.get());
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    await window.opensheet.getWorkbook().getSheets()[0].range('A1').setInput('=1/0');
    const bar = document.querySelector<HTMLElement>('.os-formula-bar')!;
    bar.style.width = '260px';
  });
  const button = page.getByRole('button', { name: 'Explain formula error #DIV/0!' });
  await button.click();
  const bounds = await page.locator('.os-formula-error-details').evaluate((element) => {
    const box = element.getBoundingClientRect();
    const bar = element.parentElement!.getBoundingClientRect();
    return { left: box.left, right: box.right, barLeft: bar.left, barRight: bar.right };
  });
  expect(bounds.left).toBeGreaterThanOrEqual(bounds.barLeft);
  expect(bounds.right).toBeLessThanOrEqual(bounds.barRight);
  const address = page.getByRole('textbox', { name: 'Cell address' });
  await address.focus();
  await page.evaluate(async () => {
    await window.opensheet.getWorkbook().getSheets()[0].range('A1').setInput('=1/1');
  });
  await expect(button).toBeHidden();
  await expect(address).toBeFocused();
});

test('links to matching errors in ranges and named references without writing cells', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [origin] = book.getSheets();
    const remote = await book.addSheet("O'Brien", { rows: 4, columns: 4 });
    const hidden = await book.addSheet('Hidden', { rows: 2, columns: 2 });
    await remote.range('A2:B2').setFormulas([['1/0', '"text"+1']]);
    await origin.range('D3').setFormulas([['1/0']]);
    await hidden.range('B1').setFormulas([['1/0']]);
    await hidden.setHidden(true);
    await book.setNamedRanges([
      {
        id: 'issue',
        name: 'IssueCell',
        scopeSheetId: null,
        target: { sheetId: origin.id, range: origin.range('D3').bounds },
      },
    ]);
    const formula = "SUM('O''Brien'!A2:B3,IssueCell,D3,Hidden!B1)";
    await origin.range('A1').setFormulas([[formula]]);
    return { revision: book.revision, remoteId: remote.id, originId: origin.id, formula };
  });
  const button = page.getByRole('button', { name: 'Explain formula error #DIV/0!' });
  await button.focus();
  await button.press('Enter');
  const matches = page.getByRole('group', { name: 'References with matching errors' });
  await expect(matches.getByRole('button')).toHaveText(["O'Brien!A2", 'D3']);
  const target = matches.getByRole('button', { name: "Go to O'Brien!A2" });
  await button.press('ArrowDown');
  await expect(target).toBeFocused();
  await target.press('Escape');
  await expect(button).toBeFocused();
  await expect(button).toHaveAttribute('aria-expanded', 'false');
  await button.press('Enter');
  await expect(target).toBeVisible();
  await target.press('Enter');
  await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toBeFocused();
  const result = await page.evaluate(async ({ originId, remoteId }) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    return {
      revision: book.revision,
      selection: app.selection.get(),
      formula: await book.getSheetById(originId)!.range('A1').getFormulas(),
      referenced: await book.getSheetById(remoteId)!.range('A2').getFormulas(),
    };
  }, fixture);
  expect(result).toEqual({
    revision: fixture.revision,
    selection: { sheetId: fixture.remoteId, startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 },
    formula: [[fixture.formula]],
    referenced: [['1/0']],
  });
});

test('error links skip hidden cells and can reach a partially visible merge', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const seed = createWorkbookFile({
    sheets: [
      { name: 'Report', rows: 4, columns: 4 },
      { name: 'Errors', rows: 8, columns: 7 },
    ],
  });
  seed.sheets[1].rows.meta = { 3: { size: 0 } };
  seed.sheets[1].columns.meta = { 3: { size: 0 } };
  const fixture = await page.evaluate(async (seed) => {
    const app = window.opensheet;
    await app.load(JSON.parse(seed));
    const book = app.getWorkbook();
    const [origin, remote] = book.getSheets();
    await book.transaction({}, async (tx) => {
      const errors = tx.getSheetById(remote.id)!;
      for (const cell of ['A2', 'B2', 'C2', 'E2', 'F2', 'B3', 'B4', 'A4', 'D5', 'E6', 'B7', 'F8'])
        await errors.range(cell).setFormulas([['1/0']]);
      await errors.range('C2:D2').merge();
      await errors.range('B7:C8').merge();
      await errors.setRowHidden(1, true);
      await errors.setRowHidden(6, true);
      await errors.setColumnHidden(1, true);
      await errors
        .range('G2:G8')
        .setValues([[true], [true], [true], [true], [false], [true], [true]]);
      await errors.setFilter({
        mode: 'all',
        headerRows: 1,
        criteria: [{ column: 6, operator: 'eq', value: true }],
      });
      await tx
        .getSheetById(origin.id)!
        .range('A1')
        .setFormulas([['SUM(Errors!A2:F8)']]);
    });
    app.selection.set({ sheetId: origin.id, ...origin.range('A1').bounds });
    return { remoteId: remote.id, revision: book.revision };
  }, JSON.stringify(seed));
  const button = page.getByRole('button', { name: 'Explain formula error #DIV/0!' });
  const group = page.getByRole('group', { name: 'References with matching errors' });
  const links = group.getByRole('button');
  await button.press('Enter');
  await expect(links).toHaveText(['Errors!B7', 'Errors!F8']);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(fixture.revision);

  const revision = await page.evaluate(async (id) => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheetById(id)!
      .range('G6')
      .setValues([[true]]);
    return book.revision;
  }, fixture.remoteId);
  await expect(group).toBeHidden();
  await button.press('Enter');
  await expect(links).toHaveText(['Errors!E6', 'Errors!B7', 'Errors!F8']);
  await group.getByRole('button', { name: 'Go to Errors!B7', exact: true }).press('Enter');
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  await expect(grid).toBeFocused();
  await expect(grid.getByRole('gridcell')).toHaveAccessibleName('B7: #DIV/0!');
  expect(
    await page.evaluate(() => ({
      selection: window.opensheet.selection.get(),
      revision: window.opensheet.getWorkbook().revision,
    })),
  ).toEqual({
    selection: { sheetId: fixture.remoteId, startRow: 6, endRow: 8, startColumn: 1, endColumn: 3 },
    revision,
  });
});

test('selection change cancels delayed reference reads and prevents late links', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:B1').setFormulas([['1/0', 'A1']]);
    window.opensheet.selection.set({ ...sheet.range('B1').bounds, sheetId: sheet.id });
    const read = book.readCells.bind(book);
    book.readCells = async (...args) => {
      const result = await read(...args);
      if (
        args[1].startColumn === 0 &&
        args[1].startRow === 0 &&
        args[2]?.fields?.includes('value')
      ) {
        const signal = args[2].signal;
        document.body.dataset.errorScan = 'pending';
        await new Promise<void>((resolve) =>
          document.addEventListener('release-error-scan', () => resolve(), { once: true }),
        );
        document.body.dataset.errorScan = signal?.aborted ? 'aborted' : 'complete';
      }
      return result;
    };
    return book.revision;
  });
  await page.getByRole('button', { name: 'Explain formula error #DIV/0!' }).click();
  await expect(page.locator('body')).toHaveAttribute('data-error-scan', 'pending');
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ ...sheet.range('C1').bounds, sheetId: sheet.id });
    document.dispatchEvent(new Event('release-error-scan'));
  });
  await expect(page.locator('body')).toHaveAttribute('data-error-scan', 'aborted');
  await expect(page.getByRole('button', { name: 'Go to A1' })).toHaveCount(0);
  await expect(page.locator('.os-formula-error-details')).toBeHidden();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before);
});

test('error inspection skips oversized ranges and still checks later references', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async (seed) => {
      const app = window.opensheet;
      await app.load(JSON.parse(seed));
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A2').setFormulas([['1/0']]);
      await sheet.range('B1').setFormulas([['1/0']]);
      await sheet.range('A1').setFormulas([['SUM(A2:A130,B1)']]);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
      await app.ready();
      const read = book.readCells.bind(book);
      book.readCells = async (...args) => {
        const { startColumn, startRow, endRow } = args[1];
        document.body.dataset.errorRead = `${startColumn}/${startRow}/${endRow}`;
        return read(...args);
      };
      return book.revision;
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Errors', rows: 130, columns: 2 }] })),
  );
  await page.getByRole('button', { name: 'Explain formula error #DIV/0!' }).click();
  await expect(
    page.getByRole('group', { name: 'References with matching errors' }).getByRole('button'),
  ).toHaveText(['B1']);
  await expect(page.locator('body')).toHaveAttribute('data-error-read', '1/0/1');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(result);
});
