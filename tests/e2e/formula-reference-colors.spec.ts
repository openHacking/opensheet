import { expect, test } from '@playwright/test';
import type { Selection } from '@opensheetjs/core';

declare global {
  interface Window {
    referencePreviews: Selection[];
    namePreviewCalls: number;
    releaseNamePreview: () => void;
    namePreviewSettled: Promise<void>;
  }
}

test('marks scoped names and their destination rectangles in both formula editors', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [origin] = book.getSheets();
    const scoped = await book.addSheet("O'Brien", { rows: 10, columns: 10 });
    const target = (address: string) => ({
      range: origin.range(address).bounds,
      sheetId: origin.id,
    });
    await book.setNamedRanges([
      { id: 'global-units', name: 'Units', scopeSheetId: null, target: target('A1') },
      { id: 'local-units', name: 'Units', scopeSheetId: origin.id, target: target('B2:C3') },
      { id: 'scoped-rate', name: 'Rate', scopeSheetId: scoped.id, target: target('D4') },
      { id: 'global-rate', name: 'Rate', scopeSheetId: null, target: target('A2') },
      { id: 'broken-rate', name: 'Rate', scopeSheetId: origin.id, target: null },
    ]);
    const select = (address: string) => ({ ...target(address).range, sheetId: origin.id });
    app.selection.set(select('F6'));
    const grid = app.getGrid();
    if (!grid) throw new Error('Expected a grid');
    const set = grid.setFormulaReferences.bind(grid);
    grid.setFormulaReferences = (references) => {
      window.referencePreviews = references;
      set(references);
    };
    const getNames = book.getNamedRanges.bind(book);
    window.namePreviewCalls = 0;
    book.getNamedRanges = () => {
      window.namePreviewCalls++;
      return getNames();
    };
    return {
      before: book.revision,
      selection: select('F6'),
      references: [select('B2:C3'), select('E5'), select('D4')],
    };
  });
  const bar = page.getByRole('combobox', { name: 'Formula bar' });
  const grid = page.getByRole('grid', { name: 'Spreadsheet', exact: true });
  const cell = page.getByRole('textbox', { name: 'Edit cell', exact: true });
  const source = `=SUM(Units,E5,'O''Brien'!rate,Rate,"Units")`;
  for (const [input, mirrorSelector] of [
    [bar, '.os-formula-reference-mirror'],
    [cell, '.os-cell-reference-mirror'],
  ] as const) {
    if (input === cell) await grid.press('F2');
    await input.fill(source);
    const marks = page.locator(mirrorSelector).locator('b');
    await expect(marks).toHaveText(['Units', 'E5', "'O''Brien'!rate"]);
    await expect(input).toHaveValue(source);
    expect(await page.evaluate(() => window.referencePreviews)).toEqual(fixture.references);
    expect(await page.evaluate(() => window.namePreviewCalls)).toBe(1);
    await input.press('Escape');
    await expect(marks).toHaveCount(0);
    expect(await page.evaluate(() => window.referencePreviews)).toEqual([]);
  }
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(fixture.selection);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(fixture.before);
});

test('refreshes a named reference at the new revision and ignores the delayed old draft', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const [oldTarget, newTarget] = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const target = (address: string) => ({ ...sheet.range(address).bounds, sheetId: sheet.id });
    await book.setNamedRanges([
      {
        id: 'units',
        name: 'Units',
        scopeSheetId: null,
        target: { sheetId: sheet.id, range: sheet.range('B2').bounds },
      },
    ]);
    const grid = app.getGrid();
    if (!grid) throw new Error('Expected a grid');
    const set = grid.setFormulaReferences.bind(grid);
    grid.setFormulaReferences = (references) => {
      window.referencePreviews = references;
      set(references);
    };
    window.namePreviewCalls = 0;
    const original = book.getNamedRanges.bind(book);
    let release!: () => void;
    let settled!: () => void;
    const wait = new Promise<void>((resolve) => (release = resolve));
    window.namePreviewSettled = new Promise<void>((resolve) => (settled = resolve));
    window.releaseNamePreview = release;
    book.getNamedRanges = async () => {
      const call = ++window.namePreviewCalls;
      const names = await original();
      if (call === 1) {
        await wait;
        settled();
      }
      return names;
    };
    return [target('B2'), target('D4')];
  });
  const bar = page.getByRole('combobox', { name: 'Formula bar' });
  const marks = page.locator('.os-formula-reference-mirror b');
  await bar.fill('=Units');
  await expect.poll(() => page.evaluate(() => window.namePreviewCalls)).toBe(1);
  await bar.fill('=Units+E5');
  await expect(marks).toHaveText(['E5']);
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await book.setNamedRanges([
      {
        id: 'units',
        name: 'Units',
        scopeSheetId: null,
        target: { sheetId: sheet.id, range: sheet.range('D4').bounds },
      },
    ]);
  });
  await expect(marks).toHaveText(['Units', 'E5']);
  await page.evaluate(async () => {
    window.releaseNamePreview();
    await window.namePreviewSettled;
  });
  expect(await page.evaluate(() => window.namePreviewCalls)).toBe(2);
  const references = await page.evaluate(() => window.referencePreviews);
  expect(references[0]).toEqual(newTarget);
  expect(references).not.toContainEqual(oldTarget);
  await expect(bar).toHaveValue('=Units+E5');
});

test('reference underlines remain visible at 200% zoom on a wide viewport', async ({ page }) => {
  await page.setViewportSize({ width: 1920, height: 1080 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(() => {
    document.body.style.zoom = '2';
  });
  const input = page.getByRole('combobox', { name: 'Formula bar' });
  await input.fill('=SUM(A1,B2,C3)');
  await expect(page.locator('.os-formula-reference-mirror')).toBeVisible();
  await expect(page.locator('.os-formula-reference-mirror b')).toHaveText(['A1', 'B2', 'C3']);
  const errors = await input.evaluate((element) => {
    if (!(element instanceof HTMLInputElement)) throw new Error('Expected formula input');
    const mirror = element.parentElement!.querySelector('.os-formula-reference-mirror')!;
    const plain = document.createElement('span');
    plain.textContent = element.value;
    Object.assign(plain.style, {
      position: 'absolute',
      whiteSpace: 'pre',
      font: getComputedStyle(element).font,
      padding: '0',
      fontKerning: 'none',
      fontVariantLigatures: 'none',
    });
    mirror.append(plain);
    const range = document.createRange();
    const origin = plain.getBoundingClientRect().left;
    const result = [...mirror.querySelectorAll('b')].map((mark) => {
      const start = element.value.indexOf(mark.textContent!);
      range.setStart(plain.firstChild!, 0);
      range.setEnd(plain.firstChild!, start);
      return Math.abs(
        mark.getBoundingClientRect().left -
          mirror.getBoundingClientRect().left -
          (range.getBoundingClientRect().right - origin),
      );
    });
    plain.remove();
    return result;
  });
  expect(errors).toHaveLength(3);
  for (const error of errors) expect(error).toBeLessThan(2);
});

test('formula references use the grid outline colors and clear on blur', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const getNames = book.getNamedRanges.bind(book);
    window.namePreviewCalls = 0;
    book.getNamedRanges = () => {
      window.namePreviewCalls++;
      return getNames();
    };
  });
  const input = page.getByRole('combobox', { name: 'Formula bar' });
  await input.fill('=SUM(MissingName,A1,B2,"C3")');
  const marks = page.locator('.os-formula-reference-mirror b');
  await expect(marks).toHaveText(['A1', 'B2']);
  expect(
    await marks.evaluateAll((nodes) =>
      nodes.map((node) => (node as HTMLElement).style.textDecorationColor),
    ),
  ).toEqual(['rgb(37, 99, 235)', 'rgb(217, 119, 6)']);
  expect(await page.evaluate(() => window.namePreviewCalls)).toBe(0);
  await input.press('Escape');
  await expect(marks).toHaveCount(0);
});

test('overflowing formula never displays misaligned underlines', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const input = page.getByRole('combobox', { name: 'Formula bar' });
  const formula =
    '=SUM(' + Array.from({ length: 50 }, (_, index) => `A${index + 1}`).join(',') + ')';
  await input.fill(formula);
  await input.press('End');
  await expect
    .poll(() => input.evaluate((element) => element.scrollWidth - element.clientWidth))
    .toBeGreaterThan(0);
  await expect(page.locator('.os-formula-reference-mirror')).toBeHidden();
  const styles = await input.evaluate((element) => {
    const mirror = element.parentElement!.querySelector('.os-formula-reference-mirror')!;
    const a = getComputedStyle(element),
      b = getComputedStyle(mirror);
    return {
      inputFont: a.fontFamily + '/' + a.fontSize + '/' + a.letterSpacing,
      mirrorFont: b.fontFamily + '/' + b.fontSize + '/' + b.letterSpacing,
    };
  });
  expect(styles.mirrorFont).toBe(styles.inputFont);
  await expect(page.locator('.os-formula-reference-mirror b')).toHaveCount(50);
  await input.fill('=A1+B2');
  await expect(page.locator('.os-formula-reference-mirror')).toBeVisible();
});

test('ignores unresolved references and hides stale underlines during composition', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const input = page.getByRole('combobox', { name: 'Formula bar' });
  await input.fill('=Missing!A1+A1+A1');
  const mirror = page.locator('.os-formula-reference-mirror');
  const marks = mirror.locator('b');
  await expect(marks).toHaveText(['A1', 'A1']);
  expect(
    await marks.evaluateAll((nodes) =>
      nodes.map((node) => (node as HTMLElement).style.textDecorationColor),
    ),
  ).toEqual(['rgb(37, 99, 235)', 'rgb(217, 119, 6)']);
  await input.dispatchEvent('compositionstart');
  await expect(mirror).toBeHidden();
  await input.dispatchEvent('compositionend');
  await expect(mirror).toBeVisible();
  await expect(marks).toHaveText(['A1', 'A1']);
});
