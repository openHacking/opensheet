import { expect, test, type Page } from '@playwright/test';

const picker = (page: Page) => page.getByRole('combobox', { name: 'Number format' });
const select = (page: Page, ref: string) =>
  page.evaluate((address) => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range(address).bounds });
  }, ref);

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.loadJSON(createWorkbookFile({ sheets: [{ name: 'Formats', rows: 80, columns: 4 }] }));
    const [sheet] = app.getWorkbook().getSheets();
    await sheet.range('A1:B1').setValues([[45293.5, 0.25]]);
    await sheet.range('A1').setStyle({ numberFormat: '0.00', bold: true });
    await sheet.range('B1').setStyle({ numberFormat: '0.0%' });
    await sheet.range('A66').setStyle({ numberFormat: '$#,##0.00' });
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
    await app.getGrid()!.ready();
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
});

test('shows the selected format and applies time presets with history and read-only support', async ({
  page,
}) => {
  const format = picker(page);
  await expect(format).toHaveValue('0.00');
  await select(page, 'B1');
  await expect(format).toHaveValue('0.0%');
  await select(page, 'A1:B1');
  await expect(format).toHaveValue('');
  await format.focus();
  const revision = () => page.evaluate(() => window.opensheet.getWorkbook().revision);
  const before = await revision();
  await format.selectOption({ label: 'Time' });
  await expect.poll(revision).toBeGreaterThan(before);
  await expect(format).toBeFocused();
  await select(page, 'A1');
  await expect(format).toHaveValue('hh:mm:ss');
  const display = () =>
    page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:B1').getDisplayValues(),
    );
  expect(await display()).toEqual([['12:00:00', '06:00:00']]);

  await format.selectOption({ label: 'Date and time' });
  await expect(format).toHaveValue('yyyy-mm-dd hh:mm:ss');
  expect(await display()).toEqual([['2024-01-02 12:00:00', '06:00:00']]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect(format).toHaveValue('hh:mm:ss');
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    await book.redo();
    await app.open(book.id);
    app.setMode('read');
  });
  await expect(format).toBeDisabled();
  await expect(format).toHaveValue('yyyy-mm-dd hh:mm:ss');
  await select(page, 'B1');
  await expect(format).toHaveValue('hh:mm:ss');
  const style = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    return book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId);
  });
  expect(style).toMatchObject({ bold: true, numberFormat: 'yyyy-mm-dd hh:mm:ss' });
});

test('ignores an old format response after selecting a different cell', async ({ page }) => {
  const format = picker(page);
  await expect(format).toHaveValue('0.00');
  await page.evaluate(() => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const read = book.readCells.bind(book);
    let release!: () => void;
    const wait = new Promise<void>((resolve) => {
      release = resolve;
    });
    Object.assign(window, { releaseNumberFormat: release });
    book.readCells = async (...args) => {
      const result = await read(...args);
      if (args[1].startRow === 65 && args[2]?.fields?.[0] === 'numberFormat') {
        document.body.dataset.formatHeld = 'true';
        await wait;
        document.body.dataset.formatReleased = 'true';
      }
      return result;
    };
  });
  await select(page, 'A66');
  await expect(page.locator('body')).toHaveAttribute('data-format-held', 'true');
  await expect(format).toHaveValue('');
  await select(page, 'B1');
  await expect(format).toHaveValue('0.0%');
  await page.evaluate(() =>
    (window as unknown as { releaseNumberFormat(): void }).releaseNumberFormat(),
  );
  await expect(page.locator('body')).toHaveAttribute('data-format-released', 'true');
  await expect(format).toHaveValue('0.0%');
  await select(page, 'A66');
  await expect(format).toHaveValue('$#,##0.00');
});
