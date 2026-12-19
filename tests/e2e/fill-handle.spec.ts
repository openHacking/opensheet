import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(
    async (file) => {
      await window.opensheet.load(JSON.parse(file));
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Fill', rows: 140, columns: 16 }] })),
  );
});

const handle = (page: Page) => page.locator('.os-fill-handle');
const revision = (page: Page) => page.evaluate(() => window.opensheet.getWorkbook().revision);
const select = (page: Page, address: string) =>
  page.evaluate((address) => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range(address).bounds });
  }, address);
const values = (page: Page, address: string) =>
  page.evaluate(
    (address) => window.opensheet.getWorkbook().getSheets()[0].range(address).getValues(),
    address,
  );

async function startDrag(page: Page, address: string) {
  await select(page, address);
  await page.evaluate(() => window.opensheet.getGrid()!.ready());
  await expect(handle(page)).toBeVisible();
  const { x, y, width, height } = (await handle(page).boundingBox())!;
  await page.mouse.move(x + width / 2, y + height / 2);
  await page.mouse.down();
  await expect(handle(page)).toHaveAttribute('data-dragging', 'true');
}

async function moveToCell(page: Page, row: number, column: number) {
  const { x, y } = await page.evaluate(
    ([row, column]) => window.opensheet.getGrid()!.contextPoint({ kind: 'cell', row, column }),
    [row, column],
  );
  await page.mouse.move(x + 8, y + 8);
}

async function useNeighborFillMenu(page: Page) {
  const grid = page.getByRole('grid');
  await grid.focus();
  await page.keyboard.press('Shift+F10');
  const menu = page.getByRole('menu', { name: 'Cell actions' });
  await expect(menu).toBeVisible();
  const action = menu.getByRole('menuitem', { name: 'Fill down using adjacent data' });
  await expect(action).toBeEnabled();
  await page.keyboard.press('End');
  const items = await menu.getByRole('menuitem').count();
  for (let i = 0; i < items; i++) {
    if (await action.evaluate((element) => element === document.activeElement)) break;
    await page.keyboard.press('ArrowUp');
  }
  await expect(action).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(menu).toBeHidden();
  await expect(grid).toBeFocused();
}

test('the keyboard menu fills a selection whose handle is offscreen', async ({ page }) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('D1').setValues([[100]]);
    await sheet.range('B2').setFormulas([['A2+$D$1']]);
    await sheet.range('B3').setValues([[9]]);
    await sheet.range('A86:A88').setValues([[86], [87], [88]]);
    await sheet.range('B88').setValues([[5]]);
  });
  await select(page, 'B2:B85');
  await page.evaluate(() => window.opensheet.getGrid()!.ready());
  await expect(handle(page)).toBeHidden();
  const before = await revision(page);
  await useNeighborFillMenu(page);
  await expect.poll(() => revision(page)).toBe(before + 1);
  expect(await values(page, 'B86:B89')).toEqual([[186], [9], [null], [null]]);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const selection = app.selection.get();
    await book.undo();
    const undone = await book.getSheets()[0].range('B86:B89').getValues();
    await app.open(book.id);
    const redo = await app.getWorkbook().redo();
    return { selection, undone, redo };
  });
  expect(result.selection).toMatchObject({ startRow: 1, endRow: 88, startColumn: 1, endColumn: 2 });
  expect(result.undone).toEqual([[null], [null], [5], [null]]);
  expect(result.redo).toBe(true);
  expect(await values(page, 'B86:B89')).toEqual([[186], [9], [null], [null]]);
});

test('the keyboard menu cancels a pending guide read and retries from the same selection', async ({
  page,
}) => {
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A3:A4').setValues([[1], [2]]);
    await sheet.range('B2').setValues([[7]]);
    const read = book.readCells.bind(book);
    book.readCells = async (...args) => {
      const signal = args[2]?.signal;
      if (signal && args[1].startColumn === 0 && args[1].startRow === 2) {
        book.readCells = read;
        document.body.dataset.fillRead = 'pending';
        await new Promise<void>((resolve) =>
          signal.addEventListener('abort', () => resolve(), { once: true }),
        );
        document.body.dataset.fillRead = 'aborted';
      }
      return read(...args);
    };
  });
  await select(page, 'B2');
  const before = await revision(page);
  await useNeighborFillMenu(page);
  await expect(page.locator('body')).toHaveAttribute('data-fill-read', 'pending');
  await page.keyboard.press('Escape');
  await expect(page.locator('body')).toHaveAttribute('data-fill-read', 'aborted');
  expect(await revision(page)).toBe(before);
  expect(await values(page, 'B3:B4')).toEqual([[null], [null]]);
  await useNeighborFillMenu(page);
  await expect.poll(() => revision(page)).toBe(before + 1);
  expect(await values(page, 'B3:B4')).toEqual([[7], [7]]);
});

test('neighbor fill is disabled for selections without a destination and in read-only mode', async ({
  page,
}) => {
  const menu = page.getByRole('menu', { name: 'Cell actions' });
  const action = menu.getByRole('menuitem', { name: 'Fill down using adjacent data' });
  const expectDisabled = async (address: string) => {
    await select(page, address);
    await page.getByRole('grid').focus();
    await page.keyboard.press('Shift+F10');
    await expect(action).toBeDisabled();
    await page.keyboard.press('Escape');
    await expect(menu).toBeHidden();
  };
  await expectDisabled('A2:P2');
  await expectDisabled('B140');
  await page.getByLabel('Read only').check();
  await expectDisabled('B2');
});

test('double-click repeats a pattern down the left guide across read batches', async ({ page }) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A2:A132').setValues(Array.from({ length: 131 }, (_, i) => [i + 2]));
    await sheet.range('C4:C136').fillSeries({ start: 4, step: 1 });
    await sheet.range('D1').setValues([[100]]);
    await sheet.range('B2').setFormulas([['A2+$D$1']]);
    await sheet.range('B3').setValues([[90]]);
    await sheet.range('B132:B133').setValues([[8], [9]]);
    await sheet.setRowHidden(64, true);
  });
  const before = await revision(page);
  await select(page, 'B2:B3');
  await handle(page).dblclick();
  await expect.poll(() => revision(page)).toBe(before + 1);
  const expected = Array.from({ length: 129 }, (_, i) => [i % 2 === 0 ? i + 104 : 90]);
  expect(await values(page, 'B4:B132')).toEqual(expected);
  expect(await values(page, 'B133')).toEqual([[9]]);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const selection = app.selection.get();
    const formula = await sheet.range('B130').getFormulas();
    await book.undo();
    const undone = await sheet.range('B132:B133').getValues();
    await app.open(book.id);
    const redo = await app.getWorkbook().redo();
    return { selection, formula, undone, redo };
  });
  expect(result.selection).toMatchObject({
    startRow: 1,
    endRow: 132,
    startColumn: 1,
    endColumn: 2,
  });
  expect(result.formula).toEqual([['(A130+$D$1)']]);
  expect(result.undone).toEqual([[8], [9]]);
  expect(result.redo).toBe(true);
  expect(await values(page, 'B4:B132')).toEqual(expected);
});

test('double-click uses the right guide and stops at a styled blank', async ({ page }) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('B2').setValues([[7]]);
    await sheet.range('C3:C4').setValues([[0], [false]]);
    await sheet.range('C5').setFormulas([['""']]);
    await sheet.range('C6').setStyle({ bold: true });
    await sheet.range('C7').setValues([[1]]);
  });
  const before = await revision(page);
  await select(page, 'B2');
  await handle(page).dblclick();
  await expect.poll(() => revision(page)).toBe(before + 1);
  expect(await values(page, 'B2:B7')).toEqual([[7], [7], [7], [7], [null], [null]]);

  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const read = book.readCells.bind(book);
    book.readCells = async (...args) => {
      const result = await read(...args);
      if (args[1].startColumn === 5 && args[1].startRow === 2) {
        document.body.dataset.guideChecked = 'true';
        book.readCells = read;
      }
      return result;
    };
  });
  await select(page, 'E2');
  await handle(page).dblclick();
  await expect(page.locator('body')).toHaveAttribute('data-guide-checked', 'true');
  expect(await values(page, 'E3')).toEqual([[null]]);
  expect(await revision(page)).toBe(before + 1);
});

for (const cancel of ['Escape', 'selection change', 'workbook edit', 'new drag'] as const) {
  test(`double-click fill cancels a pending guide read on ${cancel}`, async ({ page }) => {
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A3:A5').setValues([[1], [2], [3]]);
      await sheet.range('B2').setValues([[7]]);
      const read = book.readCells.bind(book);
      book.readCells = async (...args) => {
        const signal = args[2]?.signal;
        if (signal && args[1].startColumn === 0 && args[1].startRow === 2) {
          document.body.dataset.fillRead = 'pending';
          await new Promise<void>((resolve) =>
            signal.addEventListener('abort', () => resolve(), { once: true }),
          );
          document.body.dataset.fillRead = 'aborted';
        }
        return read(...args);
      };
    });
    const before = await revision(page);
    await select(page, 'B2');
    await handle(page).dblclick();
    await expect(page.locator('body')).toHaveAttribute('data-fill-read', 'pending');
    if (cancel === 'Escape') await page.keyboard.press('Escape');
    else if (cancel === 'selection change') await select(page, 'E2');
    else if (cancel === 'workbook edit')
      await page.evaluate(() =>
        window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range('D1')
          .setValues([[9]]),
      );
    else {
      const { x, y, width, height } = (await handle(page).boundingBox())!;
      await page.mouse.move(x + width / 2, y + height / 2);
      await page.mouse.down();
      await expect(handle(page)).toHaveAttribute('data-dragging', 'true');
      await expect(page.locator('body')).toHaveAttribute('data-fill-read', 'aborted');
      await page.mouse.up();
    }
    await expect(page.locator('body')).toHaveAttribute('data-fill-read', 'aborted');
    expect(await revision(page)).toBe(before + (cancel === 'workbook edit' ? 1 : 0));
    expect(await values(page, 'B2:B5')).toEqual([[7], [null], [null], [null]]);
  });
}

test('drag repeats multiple rows with formulas, metadata and one history entry', async ({
  page,
}) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A2:A7').setValues([[2], [3], [4], [5], [6], [7]]);
    await sheet.range('B2').setFormulas([['A2+$A$2']]);
    await sheet.range('B2').setStyle({ bold: true });
    await sheet.range('B2').setNote('formula');
    await sheet.range('B3:B7').setValues([[90], [13], [14], [15], [16]]);
  });
  const before = await revision(page);
  await startDrag(page, 'B2:B3');
  await moveToCell(page, 6, 1);
  expect(await revision(page)).toBe(before);
  expect(await values(page, 'B4:B7')).toEqual([[13], [14], [15], [16]]);
  await page.mouse.up();
  await expect.poll(() => revision(page)).toBe(before + 1);
  expect(await values(page, 'B2:B7')).toEqual([[4], [90], [6], [90], [8], [90]]);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const selected = app.selection.get();
    const formulas = await sheet.range('B4:B6').getFormulas();
    const notes = await sheet.range('B4:B6').getNotes();
    const bold = book.getStyle((await book.getCell(sheet.id, 3, 1))?.styleId).bold;
    await book.undo();
    const undone = await sheet.range('B4:B7').getValues();
    await book.redo();
    await app.open(book.id);
    return { selected, formulas, notes, bold, undone };
  });
  expect(result.selected).toMatchObject({ startRow: 1, endRow: 7, startColumn: 1, endColumn: 2 });
  expect(result.formulas).toEqual([['(A4+$A$2)'], [null], ['(A6+$A$2)']]);
  expect(result.notes).toEqual([['formula'], [null], ['formula']]);
  expect(result.bold).toBe(true);
  expect(result.undone).toEqual([[13], [14], [15], [16]]);
  expect(await values(page, 'B4:B7')).toEqual([[6], [90], [8], [90]]);
});

for (const [direction, source, endpoint, result, expected] of [
  ['right', 'B2:C2', [1, 4], 'B2:E2', [[1, 2, 1, 2]]],
  ['left', 'D2:E2', [1, 0], 'A2:E2', [[2, 1, 2, 1, 2]]],
  ['up', 'B4:B5', [0, 1], 'B1:B5', [[2], [1], [2], [1], [2]]],
] as const) {
  test(`drag fills ${direction} and keeps the adjacent edge of the source pattern`, async ({
    page,
  }) => {
    await page.evaluate(
      ({ source, direction }) =>
        window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range(source)
          .setValues(direction === 'up' ? [[1], [2]] : [[1, 2]]),
      { source, direction },
    );
    const before = await revision(page);
    await startDrag(page, source);
    await moveToCell(page, endpoint[0], endpoint[1]);
    await page.mouse.up();
    await expect.poll(() => revision(page)).toBe(before + 1);
    expect(await values(page, result)).toEqual(expected);
  });
}

test('drag cancellation, revision changes and an intersecting merge keep data intact', async ({
  page,
}) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('B2').setValues([[7]]);
    await sheet.range('B4:C4').merge();
  });
  let before = await revision(page);
  await startDrag(page, 'B2');
  await moveToCell(page, 5, 1);
  await page.keyboard.press('Escape');
  await page.mouse.up();
  await expect(handle(page)).not.toHaveAttribute('data-dragging', 'true');
  expect(await revision(page)).toBe(before);
  await startDrag(page, 'B2');
  await moveToCell(page, 3, 1);
  await page.mouse.up();
  await expect(page.locator('#notice')).toContainText('Unmerge before copying or filling');
  expect(await revision(page)).toBe(before);
  await startDrag(page, 'B2');
  await moveToCell(page, 5, 1);
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([[42]]),
  );
  await page.mouse.up();
  before++;
  expect(await revision(page)).toBe(before);
  expect(await values(page, 'B2:B6')).toEqual([[7], [null], [null], [null], [null]]);
  await page.getByLabel('Read only', { exact: true }).check();
  await expect(handle(page)).toBeHidden();
});

test('holding the drag at the viewport edge scrolls and extends the fill', async ({ page }) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('B2:B3').setValues([[11], [22]]);
    await sheet.setFreeze(1, 1);
  });
  const before = await revision(page);
  await startDrag(page, 'B2:B3');
  const initialViewport = (await page.locator('.os-scroll').boundingBox())!;
  const position = (await handle(page).boundingBox())!;
  await page.mouse.move(
    position.x + position.width / 2,
    initialViewport.y + initialViewport.height - 1,
  );
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getGrid()!.scroller.scrollTop))
    .toBeGreaterThan(1500);
  expect(await revision(page)).toBe(before);
  await page.mouse.up();
  await expect.poll(() => revision(page)).toBe(before + 1);
  const selected = await page.evaluate(() => window.opensheet.selection.get()!);
  expect(selected.endRow).toBeGreaterThan(64);
  const matrix = await values(page, `B2:B${selected.endRow}`);
  expect(matrix).toEqual(Array.from({ length: selected.endRow - 1 }, (_, i) => [i % 2 ? 22 : 11]));
});

test('a repeated source spanning storage pages fills backward with blanks and undo', async ({
  page,
}) => {
  const result = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A63:A65').setValues([[11], [null], [33]]);
    await sheet.range('A2').setValues([[99]]);
    const range = sheet.range('A1:A65');
    const revision = book.revision;
    const fill = (sourceSize: number) =>
      book.execute({
        type: 'core.cells.fillUp',
        payload: { sheetId: sheet.id, range: range.bounds, sourceSize },
      });
    const rejected = await fill(66).then(
      () => 'applied',
      (error) => error.code,
    );
    const afterInvalid = book.revision;
    await fill(3);
    const matrix = await range.getValues();
    await book.undo();
    const original = await sheet.range('A2').getValues();
    return { rejected, revision, afterInvalid, matrix, original };
  });
  expect(result.rejected).toBe('INVALID_RANGE');
  expect(result.afterInvalid).toBe(result.revision);
  expect(result.matrix).toEqual(
    Array.from({ length: 65 }, (_, index) => [[null, 33, 11][index % 3]]),
  );
  expect(result.original).toEqual([[99]]);
});
