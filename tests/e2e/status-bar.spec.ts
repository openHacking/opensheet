import { expect, test } from '@playwright/test';
import type { Selection, Workbook } from '@opensheetjs/core';

test('selection summaries reuse the same revision across viewport loads', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const counts = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = await book.addSheet('Selection summary', { rows: 400, columns: 2 });
    await sheet.range('A1:A2').setValues([[2], [5]]);
    const grid = app.getGrid()!;
    grid.setSheet(sheet.id);
    await grid.ready();

    const status = document.querySelector('.os-status')!;
    const waitForStatus = (text: string) =>
      new Promise<void>((resolve) => {
        const observer = new MutationObserver(check);
        function check() {
          if (status.textContent?.includes(text)) {
            observer.disconnect();
            resolve();
          }
        }
        observer.observe(status, { childList: true, characterData: true, subtree: true });
        check();
      });
    const original = book.readRange.bind(book);
    let reads = 0;
    book.readRange = (...args) => {
      if (args[0] === sheet.id && args[2] !== false) reads++;
      return original(...args);
    };
    const select = (address: string) =>
      app.selection.set({ sheetId: sheet.id, ...sheet.range(address).bounds });
    try {
      select('A1:A2');
      await waitForStatus('Sum 7');
      const initial = reads;
      grid.scroller.scrollTop = 128 * 30;
      await grid.ready();
      const afterScroll = reads;
      await sheet.range('A2').setValues([[8]]);
      await waitForStatus('Sum 10');
      const afterEdit = reads;
      select('A1');
      await waitForStatus('Ready');
      grid.scroller.scrollTop = 256 * 30;
      await grid.ready();
      return { initial, afterScroll, afterEdit, afterSingleCell: reads };
    } finally {
      book.readRange = original;
    }
  });
  expect(counts).toEqual({ initial: 1, afterScroll: 1, afterEdit: 2, afterSingleCell: 2 });
});

test('a delayed selection summary cannot overwrite the current selection', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (moduleUrl) => {
    const { StatusBar } = await import(/* @vite-ignore */ moduleUrl);
    const bar = new StatusBar();
    let finish!: (values: number[][]) => void;
    const values = new Promise<number[][]>((resolve) => {
      finish = resolve;
    });
    const book = {
      revision: 1,
      getSheetById: () => ({ range: () => ({ getValues: () => values }) }),
    } as unknown as Workbook;
    const single: Selection = {
      sheetId: 'sheet',
      startRow: 0,
      endRow: 1,
      startColumn: 0,
      endColumn: 1,
    };
    const stale = bar.update(book, { ...single, endRow: 2 });
    await bar.update(book, single);
    finish([[2], [5]]);
    await stale;
    return bar.element.textContent;
  }, `/@fs${process.cwd()}/packages/opensheet/src/ui/status.ts`);
  expect(result).toBe('Ready  ·  Local only');
});
