import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

async function openFormulaWorkbook(page: Page) {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  return page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const book = app.getWorkbook();
      const [origin, remote, hidden] = book.getSheets();
      await book.transaction({}, async (tx) => {
        const [from, to, secret] = tx.getSheets();
        await secret.setHidden(true);
        await tx.setNamedRanges([
          {
            id: 'workbook-quantity',
            name: 'Quantity',
            scopeSheetId: null,
            target: { sheetId: from.id, range: from.range('A9').bounds },
          },
          {
            id: 'local-quantity',
            name: 'Quantity',
            scopeSheetId: from.id,
            target: { sheetId: to.id, range: to.range('D8').bounds },
          },
        ]);
        await from
          .range('A1')
          .setFormulas([
            [
              `SUM(B1:B2)+SUM(B1:B2)+SUM(Quantity)+SUM('Other Team'!C2:C3)+SUM('${hidden.name}'!A1)+IF(FALSE,"[B5]",0)`,
            ],
          ]);
        await from.range('A2').setFormulas([['1+1']]);
        await from.range('A70').setFormulas([["'Other Team'!C2"]]);
      });
      await app.ready();
      return { origin: origin.id, remote: remote.id, revision: book.revision };
    },
    JSON.stringify(
      createWorkbookFile({
        sheets: [
          { name: 'Origin', rows: 80, columns: 8 },
          ...['Other Team', 'Hidden'].map((name) => ({ name, rows: 12, columns: 8 })),
        ],
      }),
    ),
  );
}

async function inspectReferences(page: Page) {
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  await grid.press('Shift+F10');
  await page.getByRole('menuitem', { name: 'Inspect formula references…' }).press('Enter');
  return page.getByRole('dialog', { name: /^Formula references/ });
}

test('inspects saved references and navigates to a visible cross-sheet range in read-only mode', async ({
  page,
}) => {
  await page.setViewportSize({ width: 420, height: 760 });
  const { origin, remote, revision } = await openFormulaWorkbook(page);
  await page.evaluate(() => window.opensheet.setMode('read'));
  const dialog = await inspectReferences(page);
  await expect(dialog).toHaveAccessibleName('Formula references — A1');
  await expect(dialog.getByRole('listitem')).toHaveText([
    'B1:B2',
    'Other Team!D8',
    'Other Team!C2:C3',
  ]);
  await expect(dialog.getByRole('button', { name: 'Close dialog' })).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(dialog.getByRole('button', { name: 'B1:B2', exact: true })).toBeFocused();
  await page.keyboard.press('ArrowUp');
  await expect(dialog.getByRole('button', { name: 'Other Team!C2:C3', exact: true })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(dialog).toBeHidden();
  await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.selection.get()?.sheetId)).toBe(origin);

  await page.evaluate(async (sheetId) => {
    const app = window.opensheet;
    app.selection.set({ sheetId, startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 });
    await app.ready();
  }, origin);
  await page.getByRole('grid', { name: 'Spreadsheet', exact: true }).click({
    button: 'right',
    position: { x: 86, y: 72 },
  });
  await page.getByRole('menuitem', { name: 'Inspect formula references…' }).click();
  await expect(dialog).toHaveAccessibleName('Formula references — A2');
  await expect(dialog.getByRole('listitem')).toHaveCount(0);
  await page.keyboard.press('Escape');

  await inspectReferences(page);
  await expect(dialog.getByRole('listitem')).toHaveCount(3);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowDown');
  await expect(dialog.getByRole('button', { name: 'Other Team!C2:C3', exact: true })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(dialog).toBeHidden();
  await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
  expect(
    await page.evaluate(() => ({
      selection: window.opensheet.selection.get(),
      revision: window.opensheet.getWorkbook().revision,
    })),
  ).toEqual({
    selection: { sheetId: remote, startRow: 1, endRow: 3, startColumn: 2, endColumn: 3 },
    revision,
  });
});

test('discards late named references and closes inspection when its cell changes', async ({
  page,
}) => {
  const { origin } = await openFormulaWorkbook(page);
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const read = book.resolveNamedRange.bind(book);
    book.resolveNamedRange = async (...args) => {
      const name = await read(...args);
      await new Promise<void>((release) =>
        Object.assign(window, { releaseInspectionNames: release }),
      );
      return name;
    };
  });
  const dialog = await inspectReferences(page);
  await expect(dialog.getByRole('status')).toHaveText('Checking formula…');
  await page.waitForFunction(() => 'releaseInspectionNames' in window);
  await page.evaluate((sheetId) => {
    window.opensheet.selection.set({
      sheetId,
      startRow: 1,
      endRow: 2,
      startColumn: 0,
      endColumn: 1,
    });
  }, origin);
  await expect(dialog).toBeHidden();
  await page.evaluate(() => {
    if (
      !('releaseInspectionNames' in window) ||
      typeof window.releaseInspectionNames !== 'function'
    )
      throw new Error('Expected the name lookup to be pending');
    window.releaseInspectionNames();
  });
  await inspectReferences(page);
  await expect(dialog).toHaveAccessibleName('Formula references — A2');
  await expect(dialog.getByRole('status')).toHaveText(
    'No references available on visible worksheets.',
  );
  await expect(dialog.getByRole('listitem')).toHaveCount(0);
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A2').setFormulas([['B2']]);
  });
  await expect(dialog).toBeHidden();
  await inspectReferences(page);
  await expect(dialog.getByRole('listitem')).toHaveText(['B2']);
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A2').setFormulas([['SUM(Table1[B2])']]);
  });
  await expect(dialog).toBeHidden();
  await inspectReferences(page);
  await expect(dialog.getByRole('status')).toHaveText(
    'References are unavailable for this formula.',
  );
  await expect(dialog.getByRole('listitem')).toHaveCount(0);
});

test('reads a formula outside the cached viewport and closes inspection on workbook replacement', async ({
  page,
}) => {
  const { origin } = await openFormulaWorkbook(page);
  await page.evaluate((sheetId) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const range = sheet.range('A70').bounds;
    const prefetch = book.prefetch.bind(book);
    book.prefetch = async (id, bounds) => {
      if (id !== sheetId || bounds.endRow <= range.startRow) await prefetch(id, bounds);
    };
    if (book.isLoaded(sheetId, range.startRow, range.startColumn))
      throw new Error('Expected the formula to start outside the viewport cache');
    app.selection.set({ sheetId, ...range });
  }, origin);
  const dialog = await inspectReferences(page);
  await expect(dialog).toHaveAccessibleName('Formula references — A70');
  await expect(dialog.getByRole('listitem')).toHaveText(['Other Team!C2']);
  await page.evaluate(
    async (file) => {
      await window.opensheet.load(JSON.parse(file));
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Replacement', rows: 4, columns: 4 }] })),
  );
  await expect(dialog).toBeHidden();
  await expect(page.getByRole('tab', { name: 'Replacement', exact: true })).toBeVisible();
});
