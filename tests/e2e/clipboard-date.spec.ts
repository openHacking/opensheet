import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { readForPoll } from './read-for-poll.js';

const fixture = 'benchmarks/calc-clipboard-dates-2026-12-05';
const display = ['1900-02-28', '1900-03-01', '1904-01-01', '2024-02-29', '9999-12-31'];
const result1900 = [59, 61, 1462, 45351.75, 2958465];
const result1904 = ['1900-02-28', '1900-03-01', 0, 43889.75, 2957003];

for (const dateSystem of ['1900', '1904'] as const) {
  test(`round-trips Calc ISO dates through a ${dateSystem} workbook`, async ({ page }, info) => {
    const source = JSON.parse(readFileSync(`${fixture}/source.json`, 'utf8'));
    const html = source.html.text;
    const text = source.text.text;
    expect(createHash('sha256').update(html).digest('hex')).toBe(
      'c808d185bd3350310acba912709041d74269ae1d5da387963107770cfa0f3a0e',
    );
    expect(createHash('sha256').update(text).digest('hex')).toBe(
      'f7786d5555295c1ef4594b4f7111721ef859eb58a64be642927645b68b4c2af2',
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const file = createWorkbookFile({ sheets: [{ name: 'Dates', rows: 12, columns: 6 }] });
    await page.evaluate(
      async ({ json, html, text }) => {
        const app = window.opensheet;
        await app.loadJSON(json);
        const [sheet] = app.getWorkbook().getSheets();
        await sheet.range('A4').setValues([['before']]);
        await sheet.range('E1:F1').setFormulas([['DAY(A4)', 'MOD(A4,1)']]);
        app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
        app.getGrid()!.pasteHTML(html, text);
      },
      { json: JSON.stringify({ ...file, dateSystem }), html, text },
    );
    const values = (dateSystem === '1900' ? result1900 : result1904).map((v) => [v]);
    await expect.poll(() => readForPoll(page, 'A1:A5')).toEqual(values);
    const readback = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const arithmetic = await sheet.range('E1:F1').getValues();
      const undo = await book.undo();
      const undone = await sheet.range('A4').getValues();
      const redo = await book.redo();
      await app.open(book.id);
      const [restored] = app.getWorkbook().getSheets();
      app.selection.set({ sheetId: restored.id, ...restored.range('A1:B5').bounds });
      const exported = await app.getGrid()!.copyClipboard();
      return {
        arithmetic,
        undo,
        undone,
        redo,
        exported,
        restored: await restored.range('A1:A5').getValues(),
        display: await restored.range('A1:A5').getDisplayValues(),
      };
    });
    const { exported, ...verified } = readback;
    expect(verified).toEqual({
      arithmetic: [[29, 0.75]],
      undo: true,
      undone: [['before']],
      redo: true,
      restored: values,
      display: display.map((label) => [label]),
    });
    const raw = await page.evaluate((html) => {
      const document = new DOMParser().parseFromString(html, 'text/html');
      return [...document.querySelectorAll('tr > td:first-child')].map((cell) =>
        cell.getAttribute('sdval'),
      );
    }, exported.html);
    expect(raw).toEqual([
      ...(dateSystem === '1900' ? ['60', '61'] : [null, null]),
      '1462',
      '45351.75',
      '2958465',
    ]);
    const output = info.outputPath(`calc-iso-dates-${dateSystem}.html`);
    writeFileSync(output, exported.html);
    await info.attach('calc-iso-dates.html', { path: output, contentType: 'text/html' });

    if (dateSystem === '1900') {
      const compatibility = await page.evaluate(async () => {
        const app = window.opensheet;
        const [sheet] = app.getWorkbook().getSheets();
        await sheet.range('D1:D2').setValues([[0], [60.5]]);
        await sheet.range('D1:D2').setStyle({ numberFormat: 'yyyy-mm-dd' });
        app.selection.set({ sheetId: sheet.id, ...sheet.range('D1:D2').bounds });
        const { html } = await app.getGrid()!.copyClipboard();
        const document = new DOMParser().parseFromString(html, 'text/html');
        return [...document.querySelectorAll('td')].map((cell) => [
          cell.textContent,
          cell.getAttribute('sdval'),
          cell.getAttribute('sdnum'),
        ]);
      });
      expect(compatibility).toEqual([
        ['1900-01-00', null, '1033;0;@'],
        ['1900-02-29', null, '1033;0;@'],
      ]);
    }
  });
}
