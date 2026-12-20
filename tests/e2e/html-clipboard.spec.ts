import { test, expect } from '@playwright/test';
import { readFileSync, writeFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { readForPoll } from './read-for-poll.js';

test.beforeEach(async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async () => {
    const app = window.opensheet,
      sheet = app.getWorkbook().getSheets()[0];
    await sheet.range('A1:C3').clear({ all: true });
    app.selection.set({ sheetId: sheet.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 });
  });
});

test('pastes the Calc clipboard flavors with exact types, formats and merges', async ({ page }) => {
  const fixture = JSON.parse(readFileSync('benchmarks/calc-clipboard-2026-12-03.json', 'utf8'));
  for (const part of [fixture.html, fixture.text])
    expect(createHash('sha256').update(part.text).digest('hex')).toBe(part.sha256);
  const revision = await page.evaluate(
    ({ html, text }) => {
      const book = window.opensheet.getWorkbook();
      const before = book.revision;
      const clipboard = new DataTransfer();
      clipboard.setData('text/plain', text);
      clipboard.setData('text/html', html);
      const event = new Event('paste', { bubbles: true, cancelable: true });
      Object.defineProperty(event, 'clipboardData', { value: clipboard });
      window.opensheet.getGrid()!.element.dispatchEvent(event);
      return before;
    },
    { html: fixture.html.text, text: fixture.text.text },
  );
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision + 1);
  const expected = [
    ['Region & stock', null, 'Units'],
    ['North', 'Desk', 5],
    [null, 'Lamp', 8],
    ['007', '=2+3', -0.125],
    ["'literal", 'line one\nline two', 1220],
  ];
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const initial = await sheet.range('A1:C5').getValues();
    const formulas = await sheet.range('A4:B4').getFormulas();
    const display = await sheet.range('C4:C5').getDisplayValues();
    const align = book.getStyle((await book.getCell(sheet.id, 3, 2))?.styleId).align;
    await book.undo();
    const mergesAfterUndo = book.sheetData(sheet.id).merges;
    await book.redo();
    await app.open(book.id);
    const reopened = app.getWorkbook();
    const [reopenedSheet] = reopened.getSheets();
    app.selection.set({ sheetId: reopenedSheet.id, ...reopenedSheet.range('A1:C5').bounds });
    const { html: copied } = await app.getGrid()!.copyClipboard();
    return {
      initial,
      formulas,
      display,
      align,
      mergesAfterUndo,
      reopened: await reopenedSheet.range('A1:C5').getValues(),
      merges: reopened.sheetData(reopenedSheet.id).merges,
      copied,
    };
  });
  const { copied, ...readback } = result;
  expect(readback).toEqual({
    initial: expected,
    formulas: [[null, null]],
    display: [['-12.5%'], ['1.2E+03']],
    align: 'right',
    mergesAfterUndo: [],
    reopened: expected,
    merges: [
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      { startRow: 1, endRow: 3, startColumn: 0, endColumn: 1 },
    ],
  });
  expect(copied).toContain('<td sdnum="1033;0;@"');
  expect(copied).toContain('sdval="-0.125" sdnum="1033;1033;0.0%"');
  expect(copied).toContain('sdval="1220" sdnum="1033;1033;0.0E+00"');
  await test.info().attach('calc-readback.html', { body: copied, contentType: 'text/html' });
});

test('checks typed clipboard metadata against displayed text and supported formats', async ({
  page,
}) => {
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML(
        '<table><tr>' +
          '<td data-sheets-value=\'{ "1": 2, "2": "hidden" }\'>visible</td>' +
          '<td sdval="0.8" sdnum="2052;1033;0.0%">-12.5%</td>' +
          '<td sdval="59" sdnum="2052;1033;yyyy-mm-dd">1900-02-28</td>' +
          '<td sdval="1e999" sdnum="2052;1033;0.0E+00">12</td>' +
          '<td sdnum="1033;0;@">=2+3</td>' +
          '<td sdval="1" sdnum="2052;1033;0.00&quot; kg&quot;">2.00 kg</td>' +
          '<td sdval="-12.54" sdnum="2052;1033;0.00;[Red](0.0);&quot;None&quot;">(12.5)</td>' +
          '<td sdval="0.25" sdnum="1033;1033;# ??/??">1/3</td>' +
          '<td sdval="0.25" sdnum="1033;1033;# ????/????">1/4</td>' +
          '<td sdval="0.25" sdnum="1033;1033;# ??/??">1<br>/4</td>' +
          '</tr></table>',
      ),
  );
  await expect
    .poll(() => readForPoll(page, 'A1:J1'))
    .toEqual([
      ['visible', '-12.5%', '1900-02-28', 12, '=2+3', '2.00 kg', '(12.5)', '1/3', '1/4', '1\n/4'],
    ]);
});

for (const { label, name, date = '2026-12-13', values, displays, formats } of [
  {
    label: 'supported custom formats',
    name: 'custom-number',
    values: [1234.56, -12.54, 0, 1234500, 0.125],
    displays: ['1,234.56 kg & net', '(12.5)', 'None; yet', '1234.5 K', '12.5%'],
    formats: [
      '#,##0.00" kg & net"',
      '0.00;(0.0);"None; yet"',
      '0.00;(0.0);"None; yet"',
      '0.0," K"',
      '0.0%;(0.0%);0%;"Ref "@',
    ],
  },
  {
    label: 'mixed fractions',
    name: 'fraction-number',
    values: [1.33, -0.25, 3.14159, -1.25, 0.98],
    displays: ['1 1/3', '- \u20071/4\u2007', '3 \u200716/113', '-1 4/16', '1 \u2007 \u2007\u2007'],
    formats: ['# ?/?', '# ??/??', '# ???/???', '# ?/16', '# ?/16'],
  },
  {
    label: 'threshold formats',
    name: 'threshold-number',
    date: '2026-12-20',
    values: [999.999, 1000, 999999.999, 1000000, -1250.25],
    displays: ['1000.00', '1.0 K', '1000.0 K', '1.0 M', '($1,250.25)'],
    formats: [
      ...Array<string>(4).fill('[>=1000000]0.0,," M";[>=1000]0.0," K";0.00'),
      '[<0]($#,##0.00);$#,##0.00',
    ],
  },
]) {
  test(`round-trips Calc clipboard numbers with ${label}`, async ({ page }) => {
    test.setTimeout(60_000);
    const fixture = JSON.parse(
      readFileSync(`benchmarks/calc-${name}-clipboard-${date}.json`, 'utf8'),
    );
    for (const part of [fixture.html, fixture.text])
      expect(createHash('sha256').update(part.text).digest('hex')).toBe(part.sha256);
    const { html, text } = fixture;
    const initial = await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A5').getValues(),
    );
    await page.evaluate(
      ({ html, text }) => {
        const clipboard = new DataTransfer();
        clipboard.setData('text/plain', text);
        clipboard.setData('text/html', html);
        const event = new Event('paste', { bubbles: true, cancelable: true });
        Object.defineProperty(event, 'clipboardData', { value: clipboard });
        window.opensheet.getGrid()!.element.dispatchEvent(event);
      },
      { html: html.text, text: text.text },
    );
    await expect.poll(() => readForPoll(page, 'A1:A5')).toEqual(values.map((value) => [value]));
    const result = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const undo = await book.undo();
      const cleared = (await sheet.range('A1:A5').getValues()).flat();
      const redo = await book.redo();
      await app.open(book.id);
      const reopened = app.getWorkbook().getSheets()[0];
      app.selection.set({ sheetId: reopened.id, ...reopened.range('A1:B5').bounds });
      const copied = await app.getGrid()!.copyClipboard();
      const table = new DOMParser().parseFromString(copied.html, 'text/html');
      const firstColumn = [...table.querySelectorAll('tr > td:first-child')];
      return {
        undo,
        cleared,
        redo,
        values: (await reopened.range('A1:A5').getValues()).flat(),
        displays: (await reopened.range('A1:A5').getDisplayValues()).flat(),
        metadata: firstColumn.map((cell) => [
          cell.getAttribute('sdval'),
          cell.getAttribute('sdnum'),
          cell.textContent,
        ]),
        copied,
      };
    });
    expect(result.undo).toBe(true);
    expect(result.cleared).toEqual(initial.flat());
    expect(result.redo).toBe(true);
    expect(result.values).toEqual(values);
    expect(result.displays).toEqual(displays);
    expect(result.metadata).toEqual(
      values.map((value, row) => [String(value), '1033;1033;' + formats[row], displays[row]]),
    );
    writeFileSync(test.info().outputPath(`calc-${name}-readback.html`), result.copied.html);
  });
}

test('checks threshold clipboard display, grammar, and metadata length before restoring numbers', async ({
  page,
}) => {
  const scaled = '[>=1000]0.0," K";0.00';
  const prefix = '[>=1000]"';
  const suffix = '";0';
  const label = 'a'.repeat(100 - prefix.length - suffix.length);
  const exact = prefix + label + suffix;
  const longer = prefix + label + 'b' + suffix;
  const inputs = [
    [1000.25, scaled, '1.0 K'],
    [999.95, scaled, '1.0 K'],
    [1000.25, '[=>1000]0.0," K";0.00', '1.0 K'],
    [1000.25, '[>=1000][Red]0.0," K";0.00', '1.0 K'],
    [1.5, '[h]:mm', '36:00'],
    [1234.5, exact, label],
    [1234.5, longer, label + 'b'],
    ['1e999', scaled, '1.0 K'],
  ];
  const revision = await page.evaluate((inputs) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const table = document.createElement('table');
    const row = table.insertRow();
    for (const [value, format, display] of inputs) {
      const cell = row.insertCell();
      cell.setAttribute('sdval', String(value));
      cell.setAttribute('sdnum', '1033;1033;' + format);
      cell.textContent = String(display);
    }
    const revision = book.revision;
    app.getGrid()!.pasteHTML(table.outerHTML);
    return revision;
  }, inputs);
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision + 1);
  const result = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    return {
      values: await sheet.range('A1:H1').getValues(),
      formats: (
        await book.readCells(sheet.id, sheet.range('A1:H1').bounds, {
          fields: ['numberFormat'],
        })
      ).cells.map(({ numberFormat }) => numberFormat ?? null),
    };
  });
  expect(result).toEqual({
    values: [[1000.25, '1.0 K', '1.0 K', '1.0 K', '36:00', 1234.5, label + 'b', '1.0 K']],
    formats: [scaled, null, null, null, null, exact, null, null],
  });
});

test('handles deep markup and exact text limits without counting a removed block newline', async ({
  page,
}) => {
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML(
        '<table><tr><td><p>' +
          'x'.repeat(32768) +
          '</p></td><td>' +
          '<span>'.repeat(12000) +
          'deep' +
          '</span>'.repeat(12000) +
          '</td><td>line<br></td></tr></table>',
      ),
  );
  await expect
    .poll(async () => {
      const values = await readForPoll(page, 'A1:C1');
      if (values === 'retry') return values;
      return [
        typeof values[0][0] === 'string' ? values[0][0].length : 0,
        values[0][1],
        values[0][2],
      ];
    })
    .toEqual([32768, 'deep', 'line\n']);
  const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML('<table><tr><td><p>' + 'x'.repeat(32769) + '</p></td></tr></table>'),
  );
  await expect(page.locator('#notice')).toContainText('Pasted cell text is too long');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
});

test('preserves block boundaries without trailing synthetic newlines or embedded foreign text', async ({
  page,
}) => {
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML(
        '<table><tr><td><div>first</div>second<p>third</p>end</td><td><div>42</div></td><td>safe<svg><script>hiddenScript</script><text>drawing</text></svg><math><mi>hiddenMath</mi></math><video>fallback</video>end</td></tr></table>',
      ),
  );
  await expect
    .poll(() => readForPoll(page, 'A1:C1'))
    .toEqual([['first\nsecond\nthird\nend', 42, 'safeend']]);
});

test('HTML paste event preserves cell text and supported formats in one history entry', async ({
  page,
}) => {
  await page.getByRole('grid', { exact: true }).evaluate((element) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', 'fallback must not win');
    clipboardData.setData(
      'text/html',
      '<table><tr><td style="font-weight:700;color:rgb(18,52,86);background-color:#abc;font-size:12pt;text-align:right;vertical-align:middle;text-decoration-line:line-through">42</td><td>first<br>second &amp; third</td></tr><tr><td style="font-style:italic;text-decoration:underline line-through;white-space:pre-wrap">=A1*2</td></tr></table>',
    );
    // Firefox does not retain constructor-supplied clipboardData on synthetic ClipboardEvents.
    const event = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: clipboardData });
    element.dispatchEvent(event);
  });
  await expect
    .poll(() => readForPoll(page, 'A1:B2'))
    .toEqual([
      [42, 'first\nsecond & third'],
      [84, null],
    ]);
  const result = await page.evaluate(async () => {
    const app = window.opensheet,
      book = app.getWorkbook(),
      sheet = book.getSheets()[0];
    const first = book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId);
    const second = book.getStyle((await book.getCell(sheet.id, 1, 0))?.styleId);
    await book.undo();
    const undone = await sheet.range('A1:B2').getValues();
    await book.redo();
    await app.open(book.id);
    return {
      first,
      second,
      undone,
      reopened: await app.getWorkbook().getSheets()[0].range('A1:B2').getValues(),
    };
  });
  expect(result.first).toEqual({
    bold: true,
    color: '#123456',
    background: '#aabbcc',
    fontSize: 16,
    align: 'right',
    verticalAlign: 'middle',
    strike: true,
  });
  expect(result.second).toEqual({ italic: true, underline: true, strike: true, wrap: true });
  expect(result.undone).toEqual([
    [null, null],
    [null, null],
  ]);
  expect(result.reopened).toEqual([
    [42, 'first\nsecond & third'],
    [84, null],
  ]);
});

test('clipboard markup remains inert and does not import script or embedded resource text', async ({
  page,
}) => {
  const requests: string[] = [];
  page.on('request', (request) => {
    if (request.url().includes('clipboard-probe')) requests.push(request.url());
  });
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML(
        '<table onclick="window.clipboardInjected=1"><tr><td>safe<script>window.clipboardInjected=1</script><style>body{display:none}</style><img src="/clipboard-probe" onerror="window.clipboardInjected=1"><iframe src="/clipboard-probe">hidden</iframe><a href="javascript:alert(1)"> link</a></td></tr></table>',
      ),
  );
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([['safe link']]);
  expect(await page.evaluate(() => Object.hasOwn(window, 'clipboardInjected'))).toBe(false);
  expect(requests).toEqual([]);
  await expect(
    page.locator('table[onclick], img[src="/clipboard-probe"], iframe[src="/clipboard-probe"]'),
  ).toHaveCount(0);
});

test('imports a cell-wide absolute link and retains annotations for unsupported anchors', async ({
  page,
}) => {
  const target = 'https://example.test/plan?day=1&view=review';
  const tooltip = 'Read "plan" <today>';
  const before = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([['Original']]);
    await sheet.range('A1').setNote('keep note');
    await sheet.range('A1').setLink({ target: 'https://example.test/original' });
    await sheet.range('C1:H1').setLink({ target: 'https://example.test/keep' });
    return book.revision;
  });
  await page.evaluate(() =>
    window.opensheet
      .getGrid()!
      .pasteHTML(
        '<table><tr>' +
          '<td style="font-weight:bold"><p> <a href="https://example.test/plan?day=1&amp;view=review" title="Read &quot;plan&quot; &lt;today&gt;"><b>Project</b><br>plan</a> </p></td>' +
          '<td><a href="mailto:team@example.test">Team</a></td>' +
          '<td><a href="/relative">Relative</a></td>' +
          '<td><a href="javascript:void(0)">Unsupported</a></td>' +
          '<td>Prefix <a href="https://example.test/partial">partial</a></td>' +
          '<td><a href="https://example.test/one">One</a> <a href="https://example.test/two">Two</a></td>' +
          '<td><a href="https://example.test/empty"> </a></td>' +
          '<td><a href="https://example.test/title" title="' +
          'x'.repeat(1001) +
          '">Long title</a></td>' +
          '</tr></table>',
      ),
  );
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(before + 1);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const read = async () => {
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const data = await book.readCells(sheet.id, sheet.range('A1:H1').bounds, {
        fields: ['input', 'link', 'note', 'style'],
      });
      return data.cells.map(({ input, link, note, style }) => ({
        value: input?.type === 'string' ? input.value : null,
        link,
        note,
        bold: style?.bold,
      }));
    };
    const initial = await read();
    await app.getWorkbook().undo();
    const undone = await read();
    await app.getWorkbook().redo();
    await app.open(app.getWorkbook().id);
    return { initial, undone, reopened: await read() };
  });
  expect(result.initial.map(({ value }) => value)).toEqual([
    ' Project\nplan ',
    'Team',
    'Relative',
    'Unsupported',
    'Prefix partial',
    'One Two',
    ' ',
    'Long title',
  ]);
  expect(result.initial[0]).toMatchObject({
    link: { target, tooltip },
    note: 'keep note',
    bold: true,
  });
  expect(result.initial[1].link).toEqual({ target: 'mailto:team@example.test' });
  for (const cell of result.initial.slice(2))
    expect(cell.link).toEqual({ target: 'https://example.test/keep' });
  expect(result.undone[0]).toMatchObject({
    value: 'Original',
    link: { target: 'https://example.test/original' },
    note: 'keep note',
  });
  expect(result.undone[1].link).toBeUndefined();
  expect(result.reopened).toEqual(result.initial);
});

test('round-trips standards-only HTML links in tiled paste and preserves links in values mode', async ({
  page,
}) => {
  const rendererUrl = `/@fs${process.cwd()}/packages/renderer/src/index.ts`;
  const exercise = await page.evaluate(async (rendererUrl) => {
    const { pasteClipboard } = (await import(
      /* @vite-ignore */ rendererUrl
    )) as typeof import('../../packages/renderer/src/index.js');
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const link = { target: 'https://example.test/?q=a&b=2', tooltip: '"Q" <brief> & response' };
    const inner = '<Plan> & review\nnext';
    await sheet.range('A1').setValues([[inner]]);
    await sheet.range('A1').setLink(link);
    await sheet.range('B1').setLink({ target: 'https://example.test/blank' });
    app.selection.set({ ...sheet.range('A1:B1').bounds, sheetId: sheet.id });
    const copy = await app.getGrid()!.copyClipboard();
    const template = document.createElement('template');
    template.innerHTML = copy.html;
    const table = template.content.querySelector('table')!;
    const anchors = [...table.querySelectorAll('a')].map((anchor) => ({
      target: anchor.getAttribute('href'),
      tooltip: anchor.getAttribute('title'),
    }));
    for (const element of [table, ...table.querySelectorAll('td')]) {
      for (const name of element.getAttributeNames()) {
        if (name.startsWith('data-')) element.removeAttribute(name);
      }
    }
    const selection = (address: string) => ({ ...sheet.range(address).bounds, sheetId: sheet.id });
    const clipboard = { text: copy.text, html: table.outerHTML };
    await sheet.range('C1').setNote('first');
    await sheet.range('C2').setNote('second');
    const keep = { target: 'https://example.test/keep' };
    await sheet.range('D1:D2').setLink(keep);
    await sheet.range('E1').setLink(keep);
    const before = book.revision;
    await pasteClipboard(book, selection('C1:D2'), clipboard);
    const afterTile = book.revision;
    const tiled = (
      await book.readCells(sheet.id, selection('C1:D2'), { fields: ['input', 'note', 'link'] })
    ).cells;
    await pasteClipboard(book, selection('E1:F1'), clipboard, { mode: 'values' });
    const selective = (
      await book.readCells(sheet.id, selection('E1:F1'), { fields: ['input', 'link'] })
    ).cells;
    return {
      before,
      afterTile,
      anchors,
      link,
      keep,
      tiled,
      selective,
      text: copy.text,
      inner,
    };
  }, rendererUrl);
  expect(exercise.anchors).toEqual([exercise.link]);
  expect(exercise.text).toBe('"<Plan> & review\nnext"\t');
  expect(exercise.afterTile).toBe(exercise.before + 1);
  expect(exercise.tiled).toEqual([
    {
      row: 0,
      column: 2,
      input: { type: 'string', value: exercise.inner },
      note: 'first',
      link: exercise.link,
    },
    { row: 0, column: 3, input: { type: 'blank' }, link: exercise.keep },
    {
      row: 1,
      column: 2,
      input: { type: 'string', value: exercise.inner },
      note: 'second',
      link: exercise.link,
    },
    { row: 1, column: 3, input: { type: 'blank' }, link: exercise.keep },
  ]);
  expect(exercise.selective).toEqual([
    { row: 0, column: 4, input: { type: 'string', value: exercise.inner }, link: exercise.keep },
    { row: 0, column: 5, input: { type: 'blank' } },
  ]);
});

test('pastes rowspan and colspan with their values, style and link in a single undo step', async ({
  page,
}) => {
  const html =
    '<table><thead><tr><th colspan="2" style="font-weight: bold">Region</th><th>Units</th></tr></thead>' +
    '<tbody><tr><td rowspan="0"><a href="https://example.com/north">North</a></td><td>Desk</td><td>5</td></tr>' +
    '<tr><td>Lamp</td><td>8</td></tr></tbody></table>';
  const originalRevision = await page.evaluate(async (table) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:B1').setValues([['old anchor', 'old covered']]);
    const revision = book.revision;
    app.getGrid()!.pasteHTML(table);
    return revision;
  }, html);
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(originalRevision + 1);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const snapshot = async () => ({
      values: await sheet.range('A1:C3').getValues(),
      merges: book.sheetData(sheet.id).merges,
      bold: book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId).bold,
      link: await sheet.range('A2').getLinks(),
    });
    const beforeUndo = await snapshot();
    const selected = app.selection.get();
    await book.undo();
    const undone = await snapshot();
    await book.redo();
    await app.open(book.id);
    const reopened = app.getWorkbook();
    const [restored] = reopened.getSheets();
    return {
      beforeUndo,
      selected,
      undone,
      restored: {
        values: await restored.range('A1:C3').getValues(),
        merges: reopened.sheetData(restored.id).merges,
        bold: reopened.getStyle((await reopened.getCell(restored.id, 0, 0))?.styleId).bold,
        link: await restored.range('A2').getLinks(),
      },
    };
  });
  expect(result.selected).toMatchObject({ startRow: 0, endRow: 3, startColumn: 0, endColumn: 3 });
  expect(result.beforeUndo).toEqual({
    values: [
      ['Region', null, 'Units'],
      ['North', 'Desk', 5],
      [null, 'Lamp', 8],
    ],
    merges: [
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      { startRow: 1, endRow: 3, startColumn: 0, endColumn: 1 },
    ],
    bold: true,
    link: [[{ target: 'https://example.com/north' }]],
  });
  expect(result.undone.values[0]).toEqual(['old anchor', 'old covered', null]);
  expect(result.undone.merges).toEqual([]);
  expect(result.restored).toEqual(result.beforeUndo);
});

test('tiles source spans and applies selective paste without creating merges', async ({ page }) => {
  const result = await page.evaluate(async (url) => {
    const { pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
      /* @vite-ignore */ url
    );
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const target = (range: string) => ({ sheetId: sheet.id, ...sheet.range(range).bounds });
    const data = {
      text: '',
      html: '<table><tr><td colspan="2">Heading</td></tr><tr><td>5</td><td>6</td></tr></table>',
    };
    await pasteClipboard(book, target('A1:D4'), data);
    const tiled = await sheet.range('A1:D4').getValues();
    await pasteClipboard(book, target('A6:B7'), data, { mode: 'values' });
    const selected = await sheet.range('A6:B7').getValues();
    const revision = book.revision;
    const overlap = await pasteClipboard(book, target('B1'), data).then(
      () => 'applied',
      (error) => error.code,
    );
    return {
      tiled,
      selected,
      merges: book.sheetData(sheet.id).merges,
      overlap,
      sameRevision: book.revision === revision,
      after: await sheet.range('A1:D4').getValues(),
    };
  }, `/@fs${process.cwd()}/packages/renderer/src/index.ts`);
  expect(result.tiled).toEqual([
    ['Heading', null, 'Heading', null],
    [5, 6, 5, 6],
    ['Heading', null, 'Heading', null],
    [5, 6, 5, 6],
  ]);
  expect(result.selected).toEqual([
    ['Heading', null],
    [5, 6],
  ]);
  expect(result.merges).toEqual(
    [0, 2].flatMap((row) =>
      [0, 2].map((column) => ({
        startRow: row,
        endRow: row + 1,
        startColumn: column,
        endColumn: column + 2,
      })),
    ),
  );
  expect(result.overlap).toBe('INVALID_RANGE');
  expect(result.sameRevision).toBe(true);
  expect(result.after).toEqual(result.tiled);
});

test('rejects invalid spans, nested and oversized HTML atomically and falls back for non-table HTML', async ({
  page,
}) => {
  for (const html of [
    '<table><thead><tr><td rowspan="2">overrun</td></tr></thead><tbody><tr><td>body</td></tr></tbody></table>',
    '<table><tr><td>first</td><td rowspan="2">occupied</td></tr><tr><td colspan="2">overlap</td></tr></table>',
    '<table><tr><td><table><tr><td>nested</td></tr></table></td></tr></table>',
    '<table><tr>' + '<td>x</td>'.repeat(1001) + '</tr></table>',
  ]) {
    const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
    await page.evaluate((html) => window.opensheet.getGrid()!.pasteHTML(html), html);
    await expect(page.locator('#notice')).toBeVisible();
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  }
  await page.evaluate(() => window.opensheet.getGrid()!.pasteHTML('<p>plain</p>', 'fallback\t2'));
  await expect.poll(() => readForPoll(page, 'A1:B1')).toEqual([['fallback', 2]]);
  await page.getByLabel('Read only', { exact: true }).check();
  await page.evaluate(() =>
    window.opensheet.getGrid()!.pasteHTML('<table><tr><td>forbidden</td></tr></table>'),
  );
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([['fallback']]);
});

test('rejects empty rows that would expand a wide HTML table past the cell budget', async ({
  page,
}) => {
  const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
  await page.evaluate(() => {
    const html =
      '<table><tr>' + '<td>x</td>'.repeat(1000) + '</tr>' + '<tr></tr>'.repeat(200) + '</table>';
    window.opensheet.getGrid()!.pasteHTML(html);
  });
  await expect(page.locator('#notice')).toContainText('Paste dimensions are too large');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([[null]]);
});
