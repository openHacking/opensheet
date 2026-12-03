import { workbookTool } from './workbook-tools.js';
import { test, expect } from '@playwright/test';
import { readForPoll } from './read-for-poll.js';

test('copy event publishes HTML and text through ClipboardItem promises without changing cells', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const initial = await page.evaluate(async () => {
    const app = window.opensheet,
      book = app.getWorkbook(),
      sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([[42]]);
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 });
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        write: async (items: ClipboardItem[]) => {
          document.body.dataset.copiedText = await (await items[0].getType('text/plain')).text();
          document.body.dataset.copiedHtml = await (await items[0].getType('text/html')).text();
        },
        writeText: async (text: string) => {
          document.body.dataset.copiedText = text;
        },
      },
    });
    return { revision: book.revision, rich: typeof ClipboardItem !== 'undefined' };
  });
  await page.getByRole('grid', { exact: true }).dispatchEvent('copy');
  await expect(page.locator('body')).toHaveAttribute('data-copied-text', '42');
  if (initial.rich)
    await expect(page.locator('body')).toHaveAttribute(
      'data-copied-html',
      /data-opensheet-clipboard="1"/,
    );
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(initial.revision);
  await page.evaluate(() => {
    Object.defineProperty(window, 'ClipboardItem', { configurable: true, value: undefined });
    delete document.body.dataset.copiedText;
    delete document.body.dataset.copiedHtml;
  });
  await page.getByRole('grid', { exact: true }).dispatchEvent('copy');
  await expect(page.locator('body')).toHaveAttribute('data-copied-text', '42');
  await expect(page.locator('body')).not.toHaveAttribute('data-copied-html');
});

test('structured copy preserves exact inputs, relocates formulas and pastes captured values', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const data = await page.evaluate(async () => {
    const app = window.opensheet,
      sheet = app.getWorkbook().getSheets()[0];
    await sheet.range('A1:F4').clear({ all: true });
    await sheet.range('A1').setValues([[7]]);
    await sheet.range('A1').setNote('copied <script>literal</script>');
    await sheet.range('A1').setLink({ target: 'https://example.com/source', tooltip: 'Source' });
    await sheet.range('C2:D2').setNote('old target');
    await sheet.range('B1').setFormulas([['A1+$A$1']]);
    await sheet.range('A1:B1').setStyle({ bold: true, numberFormat: '0.00' });
    await sheet.range('A1').setStyle({ strike: true });
    await sheet.range('B1').setStyle({ strike: false });
    await sheet.range('C1').setValues([['<script>literal</script>\r\n"quoted"']]);
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 3 });
    return app.getGrid()!.copyClipboard();
  });
  expect(data.text).toContain('7.00\t14.00');
  expect(data.html).not.toContain('<script>literal</script>');
  await page.evaluate((data) => {
    const app = window.opensheet,
      sheet = app.getWorkbook().getSheets()[0];
    app.selection.set({ sheetId: sheet.id, startRow: 1, endRow: 2, startColumn: 2, endColumn: 3 });
    app.getGrid()!.pasteHTML(data.html, data.text);
  }, data);
  await expect
    .poll(() => readForPoll(page, 'C2:E2'))
    .toEqual([[7, 14, '<script>literal</script>\r\n"quoted"']]);
  expect(
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook(),
        sheet = book.getSheets()[0];
      return {
        formulas: await sheet.range('C2:D2').getFormulas(),
        display: await sheet.range('C2:D2').getDisplayValues(),
        strike: (await sheet.getConditionalStyles('C2:D2')).map((style) => style.strike),
      };
    }),
  ).toEqual({
    formulas: [[null, '(C2+$A$1)']],
    display: [['7.00', '14.00']],
    strike: [true, false],
  });
  expect(
    await page.evaluate(async () => {
      const sheet = window.opensheet.getWorkbook().getSheets()[0];
      return {
        notes: await sheet.range('C2:D2').getNotes(),
        links: await sheet.range('C2:D2').getLinks(),
      };
    }),
  ).toEqual({
    notes: [['copied <script>literal</script>', null]],
    links: [[{ target: 'https://example.com/source', tooltip: 'Source' }, null]],
  });
  await page.evaluate(async () => {
    const app = window.opensheet,
      sheet = app.getWorkbook().getSheets()[0];
    await sheet.range('A1').setValues([[100]]);
    await sheet.range('A4').setNote('keep target');
    app.selection.set({ sheetId: sheet.id, startRow: 3, endRow: 4, startColumn: 0, endColumn: 1 });
  });
  await workbookTool(page, 'paste-special');
  await page.getByLabel('Paste clipboard here').evaluate((element, data) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', data.text);
    clipboardData.setData('text/html', data.html);
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  }, data);
  await page.getByLabel('Paste mode').selectOption('values');
  await page.getByRole('button', { name: 'Apply paste' }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  await expect
    .poll(() => readForPoll(page, 'A4:C4'))
    .toEqual([[7, 14, '<script>literal</script>\r\n"quoted"']]);
  expect(
    await page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].range('A4').getNotes()),
  ).toEqual([['keep target']]);
});

test('copies complete merges, relative formulas and metadata under a merge', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (url) => {
    const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
      /* @vite-ignore */ url
    );
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const selection = (ref: string) => ({ sheetId: sheet.id, ...sheet.range(ref).bounds });
    await sheet.range('A1:G10').clear({ all: true });
    await sheet.range('C1:D1').setValues([[5, 10]]);
    await sheet.range('A1').setFormulas([['C1+$D$1']]);
    await sheet.range('B1').setStyle({ italic: true });
    await sheet.range('B1').setNote('covered <note>');
    await sheet.range('B1').setLink({ target: 'https://example.com/covered' });
    await sheet.range('A2').setValues([[7]]);
    await sheet.range('B3:C3').setValues([[8, 9]]);
    await sheet.range('A1:B1').merge();
    await sheet.range('A2:A3').merge();
    const revision = book.revision;
    const data = await copyClipboard(sheet.range('A1:C3'));
    const partial = await copyClipboard(sheet.range('A1')).then(
      () => 'copied',
      (error) => error.code,
    );
    const markup = new DOMParser().parseFromString(data.html, 'text/html');
    const source = markup.querySelector('table')!;
    const version = source.getAttribute('data-opensheet-clipboard');
    const widths = Array.from(source.rows, (row) => row.cells.length);
    const spans = Array.from(source.querySelectorAll('[colspan]'), (element) => [
      element.getAttribute('rowspan'),
      element.getAttribute('colspan'),
    ]);
    const unchanged = book.revision === revision;
    await sheet.range('D1').setValues([[20]]);
    const beforePaste = book.revision;
    await pasteClipboard(book, selection('E4'), data);
    const afterPaste = book.revision;
    const installed = await sheet.range('E4:G6').getValues();
    const formula = await sheet.range('E4').getFormulas();
    const style = book.getStyle((await book.getCell(sheet.id, 3, 5))?.styleId);
    const note = await sheet.range('F4').getNotes();
    const link = await sheet.range('F4').getLinks();
    await book.undo();
    const countAfterUndo = book.sheetData(sheet.id).merges.length;
    await book.redo();
    await pasteClipboard(book, selection('A8'), data, { mode: 'values' });
    const scalar = await sheet.range('A8:C10').getValues();
    // A covered-cell entry must not overwrite an anchor or an ordinary table cell.
    source.setAttribute('data-opensheet-covered', JSON.stringify([[0, 0, {}, 'forged', null]]));
    const beforeRejected = book.revision;
    const rejected = await pasteClipboard(book, selection('E8'), {
      text: data.text,
      html: source.outerHTML,
    }).then(
      () => 'pasted',
      (error) => error.code,
    );
    const unchangedOnReject = book.revision === beforeRejected;
    for (const element of source.querySelectorAll('td'))
      element.removeAttribute('data-opensheet-cell');
    for (const attribute of [...source.attributes])
      if (attribute.name.startsWith('data-')) source.removeAttribute(attribute.name);
    await pasteClipboard(book, selection('E8'), { text: data.text, html: source.outerHTML });
    const ordinary = await sheet.range('E8:G10').getValues();
    const ordinaryFormula = await sheet.range('E8').getFormulas();
    await app.open(book.id);
    const reopened = app.getWorkbook();
    const [restored] = reopened.getSheets();
    return {
      unchanged,
      partial,
      version,
      widths,
      spans,
      installed,
      formula,
      style,
      note,
      link,
      pasteRevisions: afterPaste - beforePaste,
      countAfterUndo,
      scalar,
      rejected,
      unchangedOnReject,
      ordinary,
      ordinaryFormula,
      reopened: await restored.range('E4:G6').getValues(),
      merges: reopened.sheetData(restored.id).merges,
    };
  }, `/@fs${process.cwd()}/packages/renderer/src/index.ts`);
  expect(result).toMatchObject({
    unchanged: true,
    partial: 'INVALID_RANGE',
    version: '2',
    widths: [2, 3, 2],
    spans: [
      ['1', '2'],
      ['2', '1'],
    ],
    installed: [
      [25, null, 5],
      [7, null, null],
      [null, 8, 9],
    ],
    formula: [['(G4+$D$1)']],
    style: { italic: true },
    note: [['covered <note>']],
    link: [[{ target: 'https://example.com/covered' }]],
    pasteRevisions: 1,
    countAfterUndo: 2,
    scalar: [
      [15, null, 5],
      [7, null, null],
      [null, 8, 9],
    ],
    rejected: 'INVALID_ARGUMENT',
    unchangedOnReject: true,
    ordinary: [
      [15, null, 5],
      [7, null, null],
      [null, 8, 9],
    ],
    ordinaryFormula: [[null]],
  });
  expect(result.reopened).toEqual(result.installed);
  expect(result.merges).toEqual([
    { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
    { startRow: 1, endRow: 3, startColumn: 0, endColumn: 1 },
    { startRow: 3, endRow: 4, startColumn: 4, endColumn: 6 },
    { startRow: 4, endRow: 6, startColumn: 4, endColumn: 5 },
    { startRow: 7, endRow: 8, startColumn: 4, endColumn: 6 },
    { startRow: 8, endRow: 10, startColumn: 4, endColumn: 5 },
  ]);
});

test('structured values paste keeps exact strings and captured calculated values', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const data = await page.evaluate(async () => {
    const app = window.opensheet;
    const sheet = app.getWorkbook().getSheets()[0];
    await sheet.range('A1:C2').clear({ all: true });
    await sheet.range('A1:B1').setValues([["'", "'=1+1"]]);
    await sheet.range('C1').setFormulas([['1+1']]);
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 3 });
    const copied = await app.getGrid()!.copyClipboard();
    await sheet.range('C1').setFormulas([['2+2']]);
    app.selection.set({ sheetId: sheet.id, startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 });
    return copied;
  });
  await workbookTool(page, 'paste-special');
  await page.getByLabel('Paste clipboard here').evaluate((element, payload) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', payload.text);
    clipboardData.setData('text/html', payload.html);
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  }, data);
  await page.getByLabel('Paste mode').selectOption('values');
  await page.getByRole('button', { name: 'Apply paste' }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A2:C2').getValues(),
    ),
  ).toEqual([["'", "'=1+1", 2]]);
});

test('copies thin border colors in structured and ordinary clipboard HTML', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const { html, ordinary } = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A3').clear({ all: true });
    await sheet.range('A1').setValues([['Outlined']]);
    await sheet.range('A1').setStyle({ border: true, borderColor: '#345678' });
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
    const { html } = await app.getGrid()!.copyClipboard();
    const ordinary = new DOMParser().parseFromString(html, 'text/html');
    for (const element of ordinary.querySelectorAll('table,td'))
      for (const attribute of [...element.attributes])
        if (attribute.name.startsWith('data-')) element.removeAttribute(attribute.name);
    return { html, ordinary: ordinary.body.innerHTML };
  });
  const revision = () => page.evaluate(() => window.opensheet.getWorkbook().revision);
  for (const [ref, markup] of [
    ['A2', html],
    ['A3', ordinary],
  ]) {
    const before = await revision();
    await page.evaluate(
      ({ ref, markup }) => {
        const app = window.opensheet;
        const [sheet] = app.getWorkbook().getSheets();
        app.selection.set({ sheetId: sheet.id, ...sheet.range(ref).bounds });
        app.getGrid()!.pasteHTML(markup);
      },
      { ref, markup },
    );
    await expect.poll(revision).toBeGreaterThan(before);
  }
  expect(html).toContain('border:1px solid #345678');
  const styles = await page.evaluate(() =>
    window.opensheet.getWorkbook().getSheets()[0].getConditionalStyles('A2:A3'),
  );
  expect(styles).toEqual([
    { border: true, borderColor: '#345678' },
    { border: true, borderColor: '#345678' },
  ]);
});

test('malformed structured payloads fail atomically', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const original = await page.evaluate(async () => {
    const app = window.opensheet,
      sheet = app.getWorkbook().getSheets()[0];
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 });
    return { revision: app.getWorkbook().revision, values: await sheet.range('A1').getValues() };
  });
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML(
        '<table data-opensheet-clipboard="1" data-row="0" data-column="0"><tr><td data-opensheet-cell="{}">99</td></tr></table>',
      ),
  );
  await expect(page.locator('#notice')).toContainText('Invalid structured clipboard cell');
  expect(
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      return { revision: book.revision, values: await book.getSheets()[0].range('A1').getValues() };
    }),
  ).toEqual(original);
});

test('rejects unknown structured fields atomically and preserves legacy omitted annotations', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const original = await page.evaluate(async () => {
    const app = window.opensheet;
    const sheet = app.getWorkbook().getSheets()[0];
    await sheet.range('A1').setValues([[123]]);
    await sheet.range('A1').setNote('keep');
    await sheet.range('A1').setLink({ target: 'https://example.com/' });
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 });
    return app.getWorkbook().revision;
  });
  const payload = {
    input: { type: 'number', value: 7 },
    value: { type: 'number', value: 7 },
    style: {},
  };
  for (const bad of [
    { ...payload, futureSemantics: true },
    { ...payload, input: { ...payload.input, futureSemantics: true } },
    { ...payload, value: { ...payload.value, futureSemantics: true } },
    { ...payload, input: { type: 'formula', expression: '1+1', futureSemantics: true } },
  ]) {
    await page.evaluate((value) => {
      document.querySelector('#notice')!.textContent = '';
      const table = document.createElement('table');
      table.dataset.opensheetClipboard = '1';
      table.dataset.row = '0';
      table.dataset.column = '0';
      const row = table.insertRow();
      row.insertCell().dataset.opensheetCell = JSON.stringify({
        input: { type: 'number', value: 8 },
        value: { type: 'number', value: 8 },
        style: {},
      });
      row.insertCell().dataset.opensheetCell = JSON.stringify(value);
      window.opensheet.getGrid()!.pasteHTML(table.outerHTML);
    }, bad);
    await expect(page.locator('#notice')).toContainText('Invalid structured clipboard cell');
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(original);
    expect(
      await page.evaluate(() =>
        window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
      ),
    ).toEqual([[123]]);
  }
  await page.evaluate((value) => {
    const table = document.createElement('table');
    table.dataset.opensheetClipboard = '1';
    table.dataset.row = '0';
    table.dataset.column = '0';
    table.insertRow().insertCell().dataset.opensheetCell = JSON.stringify(value);
    window.opensheet.getGrid()!.pasteHTML(table.outerHTML);
  }, payload);
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(original + 1);
  const restored = await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    return {
      value: await sheet.range('A1').getValues(),
      note: await sheet.range('A1').getNotes(),
      link: await sheet.range('A1').getLinks(),
    };
  });
  expect(restored).toEqual({
    value: [[7]],
    note: [['keep']],
    link: [[{ target: 'https://example.com/' }]],
  });
});

test('rich cut preserves formulas, formats and annotations until clipboard acceptance', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:D2').clear({ all: true });
    await sheet.range('A1').setValues([[7]]);
    await sheet.range('B1').setFormulas([['A1*2']]);
    await sheet.range('A1').setStyle({ strike: true, numberFormat: '0.00' });
    await sheet.range('A1').setNote('Source note');
    await sheet.range('A1').setLink({ target: 'https://example.test/source' });
    app.selection.set({ ...sheet.range('A1:B1').bounds, sheetId: sheet.id });
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        write: async ([item]: ClipboardItem[]) => {
          const data = {
            text: await (await item.getType('text/plain')).text(),
            html: await (await item.getType('text/html')).text(),
          };
          Object.assign(window, { capturedCut: data });
          await new Promise<void>((resolve) =>
            window.addEventListener('accept-cut', () => resolve(), { once: true }),
          );
        },
      },
    });
    return book.revision;
  });
  const grid = page.getByRole('grid', { exact: true });
  await grid.dispatchEvent('cut');
  await page.waitForFunction(() => 'capturedCut' in window);
  expect(await readForPoll(page, 'A1:B1')).toEqual([[7, 14]]);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  await page.evaluate(() => window.dispatchEvent(new Event('accept-cut')));
  await expect.poll(() => readForPoll(page, 'A1:B1')).toEqual([[null, null]]);

  const captured = await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ ...sheet.range('C2').bounds, sheetId: sheet.id });
    return (window as Window & { capturedCut?: { text: string; html: string } }).capturedCut!;
  });
  expect(captured.text).toBe('7.00\t14');
  expect(captured.html).toContain('data-opensheet-clipboard="1"');
  await grid.evaluate((element, data) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', data.text);
    clipboardData.setData('text/html', data.html);
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  }, captured);
  await expect.poll(() => readForPoll(page, 'C2:D2')).toEqual([[7, 14]]);

  const stored = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    await book.undo();
    const undoPaste = await book.getSheets()[0].range('C2:D2').getValues();
    await book.undo();
    const undoCut = await book.getSheets()[0].range('A1:B1').getValues();
    await book.redo();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const destination = sheet.range('C2:D2');
    return {
      undoPaste,
      undoCut,
      cleared: await sheet.range('A1:B1').getValues(),
      formula: await destination.getFormulas(),
      display: await destination.getDisplayValues(),
      style: await sheet.getConditionalStyles('C2'),
      notes: await destination.getNotes(),
      links: await destination.getLinks(),
    };
  });
  expect(stored).toEqual({
    undoPaste: [[null, null]],
    undoCut: [[7, 14]],
    cleared: [[null, null]],
    formula: [[null, '(C2*2)']],
    display: [['7.00', '14']],
    style: [{ strike: true, numberFormat: '0.00' }],
    notes: [['Source note', null]],
    links: [[{ target: 'https://example.test/source' }, null]],
  });
});

test('rich cut falls back to complete text when its HTML exceeds the clipboard limit', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async () => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    const range = sheet.range('A1:A23');
    await range.setValues(Array.from({ length: 23 }, () => ['x'.repeat(32000)]));
    app.selection.set({ ...range.bounds, sheetId: sheet.id });
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        write: async ([item]: ClipboardItem[]) => {
          const text = await (await item.getType('text/plain')).text();
          const html = await (await item.getType('text/html')).text();
          document.body.dataset.cutLength = String(text.length);
          document.body.dataset.cutHtmlLength = String(html.length);
        },
      },
    });
  });
  await page.getByRole('grid', { exact: true }).dispatchEvent('cut');
  await expect(page.locator('body')).toHaveAttribute('data-cut-length', String(23 * 32000 + 22));
  await expect(page.locator('body')).toHaveAttribute('data-cut-html-length', '0');
  await expect
    .poll(() => readForPoll(page, 'A1:A23'))
    .toEqual(Array.from({ length: 23 }, () => [null]));
});
