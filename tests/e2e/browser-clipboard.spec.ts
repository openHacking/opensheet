import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { readForPoll } from './read-for-poll.js';

test.skip(
  ({ browserName, headless }) => browserName !== 'chromium' || !headless,
  'Uses the clipboard isolated inside headless Chromium',
);

test('round-trips Calc HTML through browser copy and paste events', async ({
  page,
  context,
}, info) => {
  const fixture = JSON.parse(readFileSync('benchmarks/calc-clipboard-2026-12-03.json', 'utf8'));
  for (const part of [fixture.html, fixture.text])
    expect(createHash('sha256').update(part.text).digest('hex')).toBe(part.sha256);

  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], {
    origin: new URL(page.url()).origin,
  });
  const file = createWorkbookFile({
    sheets: [{ name: 'Clipboard round trip', rows: 20, columns: 10 }],
  });
  await page.evaluate(async (json) => window.opensheet.loadJSON(json), JSON.stringify(file));
  const grid = page.getByRole('grid', { exact: true });
  await grid.focus();
  await expect(grid).toBeFocused();
  const revision = await page.evaluate(
    async ({ html, text }) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
      app.getGrid()!.element.addEventListener('paste', (event) => {
        document.body.dataset.browserPaste = JSON.stringify({
          trusted: event.isTrusted,
          types: [...(event.clipboardData?.types ?? [])].sort(),
        });
      });
      app.getGrid()!.element.addEventListener('copy', (event) => {
        document.body.dataset.browserCopy = String(event.isTrusted);
      });
      await navigator.clipboard.write([
        new ClipboardItem({
          'text/plain': new Blob([text], { type: 'text/plain' }),
          'text/html': new Blob([html], { type: 'text/html' }),
        }),
      ]);
      return book.revision;
    },
    { html: fixture.html.text, text: fixture.text.text },
  );

  await grid.press('ControlOrMeta+v');
  const pasteEvent = JSON.stringify({ trusted: true, types: ['text/html', 'text/plain'] });
  await expect(page.locator('body')).toHaveAttribute('data-browser-paste', pasteEvent);
  const values = [
    ['Region & stock', null, 'Units'],
    ['North', 'Desk', 5],
    [null, 'Lamp', 8],
    ['007', '=2+3', -0.125],
    ["'literal", 'line one\nline two', 1220],
  ];
  await expect.poll(() => readForPoll(page, 'A1:C5')).toEqual(values);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision + 1);

  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:C5').bounds });
    delete document.body.dataset.browserPaste;
  });
  await grid.press('ControlOrMeta+c');
  await expect(page.locator('body')).toHaveAttribute('data-browser-copy', 'true');
  const readHTML = () =>
    page.evaluate(async () => {
      try {
        const html = (await navigator.clipboard.read()).find((item) =>
          item.types.includes('text/html'),
        );
        return html ? await (await html.getType('text/html')).text() : '';
      } catch (error) {
        // The async copy can replace the previous item between read and getType.
        if (error instanceof DOMException && error.name === 'InvalidStateError') return '';
        throw error;
      }
    });
  await expect.poll(readHTML).toContain('data-opensheet-clipboard="2"');
  const html = await readHTML();
  expect(await page.evaluate(() => navigator.clipboard.readText())).toContain('007\t=2+3\t-12.5%');
  const metadata = await page.evaluate((html) => {
    const document = new DOMParser().parseFromString(html, 'text/html');
    return [...document.querySelectorAll('td[sdnum]')].map((cell) => [
      cell.getAttribute('sdnum'),
      cell.getAttribute('sdval'),
    ]);
  }, html);
  expect(metadata).toEqual(
    expect.arrayContaining([
      ['1033;0;@', null],
      ['1033;1033;0.0%', '-0.125'],
      ['1033;1033;0.0E+00', '1220'],
    ]),
  );
  const capture = info.outputPath('browser-clipboard.html');
  writeFileSync(capture, html);
  await info.attach('browser-clipboard.html', { path: capture, contentType: 'text/html' });
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision + 1);

  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('E1').bounds });
  });
  await grid.press('ControlOrMeta+v');
  await expect(page.locator('body')).toHaveAttribute('data-browser-paste', pasteEvent);
  await expect.poll(() => readForPoll(page, 'E1:G5')).toEqual(values);
  const readback = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const afterPaste = book.revision;
    const undo = await book.undo();
    const undone = await sheet.range('E5:G5').getValues();
    const redo = await book.redo();
    await app.open(book.id);
    const reopened = app.getWorkbook();
    const [restored] = reopened.getSheets();
    return {
      afterPaste,
      undo,
      undone,
      redo,
      reopened: await restored.range('E1:G5').getValues(),
      display: await restored.range('G4:G5').getDisplayValues(),
      formulas: await restored.range('E4:F4').getFormulas(),
      merges: reopened.sheetData(restored.id).merges,
    };
  });
  expect(readback).toEqual({
    afterPaste: revision + 2,
    undo: true,
    undone: [[null, null, null]],
    redo: true,
    reopened: values,
    display: [['-12.5%'], ['1.2E+03']],
    formulas: [[null, null]],
    merges: [
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      { startRow: 1, endRow: 3, startColumn: 0, endColumn: 1 },
      { startRow: 0, endRow: 1, startColumn: 4, endColumn: 6 },
      { startRow: 1, endRow: 3, startColumn: 4, endColumn: 5 },
    ],
  });
});
