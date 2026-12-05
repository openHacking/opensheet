import { expect, test } from '@playwright/test';
import type { Selection } from '@opensheetjs/core';

declare global {
  interface Window {
    goToSelections: Selection[];
  }
}

test('cross-sheet Go To publishes and paints only the distant destination', async ({ page }) => {
  await page.setViewportSize({ width: 480, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const saved = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [origin] = book.getSheets();
    const target = await book.addSheet('Large Data', { rows: 100_000, columns: 80 });
    const merged = target.range('CA99999:CB100000');
    await target.setFreeze(1, 1);
    await target.setColumnWidth(0, 42);
    await target.setColumnWidth(78, 48);
    await target.setColumnWidth(79, 48);
    await target.setRowHidden(4, true);
    await target.setColumnHidden(4, true);
    await target.range('CA99999').setStyle({ background: '#ff00ff' });
    await target.range('CA99999').setValues([['Distant value']]);
    await merged.merge();
    app.getGrid()!.setZoom(2);
    app.setMode('read');
    window.goToSelections = [];
    app.selection.onChange((selection) => window.goToSelections.push(selection));
    return {
      origin: { id: origin.id, name: origin.name, rows: origin.rowCount },
      destination: { sheetId: target.id, ...merged.bounds },
      revision: book.revision,
    };
  });
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  await grid.focus();
  await grid.press('Control+g');
  const box = page.getByRole('textbox', { name: 'Cell address' });
  await box.fill("'Large Data'!CB100000");
  await box.press('Enter');
  await expect(grid).toBeFocused();
  await expect(box).toHaveValue('CA99999:CB100000');
  await expect(page.getByRole('tab', { name: 'Large Data', exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  expect(await page.evaluate(() => window.goToSelections)).toEqual([saved.destination]);

  const visible = await page.evaluate(
    async ({ row, column, sheetId }) => {
      const app = window.opensheet;
      const grid = app.getGrid()!;
      await grid.ready();
      const scroll = grid.scroller;
      const { x, y } = grid['position'](row, column);
      const canvas = document.querySelector<HTMLCanvasElement>('.os-canvas')!;
      const context = canvas.getContext('2d')!;
      const data = context.getImageData(
        Math.round((x + 32) * devicePixelRatio),
        Math.round((y + 24) * devicePixelRatio),
        1,
        1,
      ).data;
      return {
        left: x,
        top: y,
        remainingWidth: scroll.clientWidth - x,
        remainingHeight: scroll.clientHeight - y,
        scrolled: scroll.scrollTop > 5_000_000 && scroll.scrollLeft > 10_000,
        value: app.getWorkbook().peekDisplay(sheetId, row, column),
        pixel: [...data],
      };
    },
    {
      row: saved.destination.startRow,
      column: saved.destination.startColumn,
      sheetId: saved.destination.sheetId,
    },
  );
  expect(visible.left).toBeGreaterThanOrEqual(48 + 84);
  expect(visible.top).toBeGreaterThanOrEqual(30 + 60);
  // The browser may round a scroll position to the nearest device pixel.
  expect(visible.remainingWidth).toBeGreaterThanOrEqual(192 - 1);
  expect(visible.remainingHeight).toBeGreaterThanOrEqual(120 - 1);
  expect(visible).toMatchObject({ scrolled: true, value: 'Distant value' });
  expect(visible.pixel[0]).toBeGreaterThan(230);
  expect(visible.pixel[1]).toBeLessThan(30);
  expect(visible.pixel[2]).toBeGreaterThan(230);

  const invalid = await page.evaluate(({ id, rows }) => {
    const app = window.opensheet;
    const scroll = app.getGrid()!.scroller;
    const before = [scroll.scrollTop, scroll.scrollLeft];
    try {
      app.selection.set({
        sheetId: id,
        startRow: rows,
        endRow: rows + 1,
        startColumn: 0,
        endColumn: 1,
      });
      throw new Error('Invalid selection accepted');
    } catch (error) {
      return {
        code: (error as { code?: string }).code,
        selection: app.selection.get(),
        scrollChanged: scroll.scrollTop !== before[0] || scroll.scrollLeft !== before[1],
        changes: window.goToSelections,
      };
    }
  }, saved.origin);
  expect(invalid).toEqual({
    code: 'INVALID_RANGE',
    selection: saved.destination,
    scrollChanged: false,
    changes: [saved.destination],
  });

  await page.getByRole('tab', { name: saved.origin.name, exact: true }).click();
  await expect(box).toHaveValue('A1');
  expect(await page.evaluate(() => window.goToSelections)).toEqual([
    saved.destination,
    { sheetId: saved.origin.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
  ]);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(saved.revision);
});

test('keyboard Go To selects the current address and navigates in a narrow read-only editor', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const state = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [origin] = book.getSheets();
    const target = await book.addSheet("O'Brien", { rows: 10, columns: 8 });
    const destination = { sheetId: target.id, ...target.range('C3:D4').bounds };
    await book.setNamedRanges([
      {
        id: 'destination',
        name: 'Details',
        scopeSheetId: target.id,
        target: {
          sheetId: target.id,
          range: target.range('C3:D4').bounds,
        },
      },
    ]);
    const selection = { sheetId: origin.id, ...origin.range('B2:C3').bounds };
    app.selection.set(selection);
    app.getGrid()?.setZoom(2);
    app.setMode('read');
    return { selection, destination, revision: book.revision };
  });
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const address = page.getByRole('textbox', { name: 'Cell address' });
  await expect(address).toHaveAttribute('aria-keyshortcuts', 'Control+G Meta+G');
  await grid.focus();
  await page.keyboard.press('Control+g');
  await expect(address).toBeFocused();
  await expect(address).toBeInViewport();
  await expect(address).toHaveValue('B2:C3');
  expect(
    await address.evaluate((el: HTMLInputElement) => [el.selectionStart, el.selectionEnd]),
  ).toEqual([0, 5]);
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(state.selection);

  await address.fill("'O''Brien'!Details");
  await address.press('Enter');
  await expect(grid).toBeFocused();
  await expect(address).toHaveValue('C3:D4');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(state.destination);

  await page.keyboard.press('Meta+g');
  await expect(address).toBeFocused();
  await address.fill('A100');
  await address.press('Enter');
  await expect(page.locator('.os-toast')).toContainText('Range exceeds sheet dimensions');
  await expect(address).toBeFocused();
  await expect(address).toHaveValue('A100');
  await address.press('Escape');
  await expect(grid).toBeFocused();
  await expect(address).toHaveValue('C3:D4');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(state.destination);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(state.revision);
});

test('keyboard Go To leaves editor drafts and modified keys alone across reattachment', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(() => {
    const app = window.opensheet;
    return { selection: app.selection.get(), revision: app.getWorkbook().revision };
  });
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const address = page.getByRole('textbox', { name: 'Cell address', exact: true });
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  const cell = page.getByRole('textbox', { name: 'Edit cell', exact: true });
  await grid.focus();
  expect(
    await grid.evaluate((element) =>
      [
        { key: 'G', ctrlKey: true, shiftKey: true },
        { key: 'g', ctrlKey: true, altKey: true },
        { key: 'g', ctrlKey: true, metaKey: true },
        { key: 'g', ctrlKey: true, isComposing: true },
      ].map((key) => {
        const event = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...key });
        element.dispatchEvent(event);
        return event.defaultPrevented;
      }),
    ),
  ).toEqual([false, false, false, false]);
  await expect(grid).toBeFocused();

  await grid.press('F2');
  await cell.fill('cell draft');
  await cell.dispatchEvent('compositionstart');
  await cell.press('Control+g');
  await expect(cell).toBeFocused();
  await expect(cell).toHaveValue('cell draft');
  await cell.dispatchEvent('compositionend');
  await cell.press('Escape');

  await formula.fill('=SUM(');
  await formula.press('Alt+ArrowDown');
  const draft = await formula.inputValue();
  expect(draft).not.toBe('=SUM(');
  await formula.press('Meta+g');
  await expect(formula).toBeFocused();
  await expect(formula).toHaveValue(draft);
  await formula.press('Escape');

  const oldHandled = await page.evaluate(async () => {
    const app = window.opensheet;
    const old = app.getGrid()!.element;
    await app.attachWorkbook(app.getWorkbook());
    const key = new KeyboardEvent('keydown', {
      key: 'g',
      ctrlKey: true,
      bubbles: true,
      cancelable: true,
    });
    old.dispatchEvent(key);
    return key.defaultPrevented;
  });
  expect(oldHandled).toBe(false);
  await grid.focus();
  await grid.press('Control+g');
  await expect(address).toBeFocused();
  await address.press('Escape');
  await expect(grid).toBeFocused();
  expect(
    await page.evaluate(() => {
      const app = window.opensheet;
      return { selection: app.selection.get(), revision: app.getWorkbook().revision };
    }),
  ).toEqual(before);
});

test('a delayed data jump cannot move the selection after keyboard Go To', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A4').setValues([[1], [2], [3], [4]]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
    const navigate = book.navigateData.bind(book);
    let resolveJump!: () => void;
    const gate = new Promise<void>((resolve) => (resolveJump = resolve));
    const state = { ready: false, release: resolveJump };
    Object.assign(window, { addressJumpProbe: state });
    book.navigateData = async (...args: Parameters<typeof navigate>) => {
      const result = await navigate(...args);
      state.ready = true;
      await gate;
      return result;
    };
  });
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const address = page.getByRole('textbox', { name: 'Cell address', exact: true });
  await grid.focus();
  await grid.press('Control+ArrowDown');
  await page.waitForFunction(
    () => (window as Window & { addressJumpProbe?: { ready: boolean } }).addressJumpProbe?.ready,
  );
  await grid.press('Control+g');
  await expect(address).toBeFocused();
  await address.fill('B3');
  await address.press('Enter');
  await expect(grid).toBeFocused();
  await page.evaluate(async () => {
    (window as Window & { addressJumpProbe?: { release: () => void } }).addressJumpProbe!.release();
    await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
  });
  await expect(address).toHaveValue('B3');
  const selection = await page.evaluate(() => window.opensheet.selection.get());
  expect(selection).toMatchObject({ startRow: 2, startColumn: 1 });
});
