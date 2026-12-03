import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { readForPoll } from './read-for-poll.js';

test('paints imported strikethrough independently of underline and saves toolbar changes', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.addInitScript(() => {
    const offsets: number[] = [];
    Object.assign(window, { strikePaintOffsets: offsets });
    const fillText = CanvasRenderingContext2D.prototype.fillText;
    const fillRect = CanvasRenderingContext2D.prototype.fillRect;
    let target: { x: number; y: number } | undefined;
    CanvasRenderingContext2D.prototype.fillText = function (...args: Parameters<typeof fillText>) {
      if (this.canvas.classList.contains('os-canvas')) {
        target = args[0] === 'Done' ? { x: args[1], y: args[2] } : undefined;
        if (target) offsets.length = 0;
      }
      return Reflect.apply(fillText, this, args);
    };
    CanvasRenderingContext2D.prototype.fillRect = function (...args: Parameters<typeof fillRect>) {
      const [x, y, width, height] = args;
      if (
        target &&
        this.canvas.classList.contains('os-canvas') &&
        x === target.x &&
        width > 0 &&
        height === 1
      )
        offsets.push(Math.round(y - target.y));
      return Reflect.apply(fillRect, this, args);
    };
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.locator('#file').setInputFiles({
    name: 'strikethrough.xlsx',
    mimeType: 'application/octet-stream',
    buffer: readFileSync('benchmarks/xlsx-strike-reader-2026-12-03/source.xlsx'),
  });
  await page.getByRole('button', { name: 'Import converted workbook' }).click();
  const sheetTab = page.getByRole('tab', { name: 'Completion', exact: true });
  await expect(sheetTab).toBeVisible();
  const offsets = () =>
    page.evaluate(() => (window as Window & { strikePaintOffsets?: number[] }).strikePaintOffsets);
  await expect.poll(offsets).toEqual([8, 0]);

  const htmlResult = await page.evaluate(async () => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    const select = (address: string) =>
      app.selection.set({ ...sheet.range(address).bounds, sheetId: sheet.id });
    select('A1');
    const copy = await app.getGrid()!.copyClipboard();
    const template = document.createElement('template');
    template.innerHTML = copy.html;
    const cell = template.content.querySelector('td')!;
    const style = cell.getAttribute('style');
    select('A2');
    app.getGrid()!.pasteHTML(`<table><tr><td style="${style}">Paste sample</td></tr></table>`);
    return style;
  });
  expect(htmlResult).toContain('text-decoration:underline line-through');
  await expect.poll(() => readForPoll(page, 'A2')).toEqual([['Paste sample']]);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ ...sheet.range('A1').bounds, sheetId: sheet.id });
  });
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].getConditionalStyles('A2'),
    ),
  ).toEqual([{ color: '#123456', underline: true, strike: true }]);

  const button = page.getByRole('button', { name: 'Strikethrough', exact: true });
  if (!(await button.isVisible()))
    await page.getByRole('button', { name: 'More tools', exact: true }).click();
  await button.click();
  await expect.poll(offsets).toEqual([8]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect.poll(offsets).toEqual([8, 0]);
  await page.evaluate(() => window.opensheet.getWorkbook().redo());
  await page.reload();
  await expect(sheetTab).toBeVisible();
  await expect.poll(offsets).toEqual([8]);
});
