import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';
import { readForPoll } from './read-for-poll.js';

for (const reader of ['openpyxl', 'calc']) {
  test(`round-trips ${reader} COUNTBLANK formatting through both XLSX workers`, async ({
    page,
  }) => {
    const fixture = readFileSync(
      new URL(`../../benchmarks/xlsx-countblank-rules.${reader}.xlsx`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page.locator('#file').setInputFiles({
      name: 'completion.xlsx',
      mimeType: 'application/octet-stream',
      buffer: fixture,
    });
    await expect(review).toContainText('Formula conditional formatting imported');
    await expect(review).toContainText('Some conditional formatting rules were omitted');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Completion rules', exact: true })).toBeVisible();

    const history = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const rowStyles = () => sheet.getConditionalStyles('D2:D4');
      const fixedStyles = () => sheet.getConditionalStyles('G2:G3');
      const initial = { rows: await rowStyles(), fixed: await fixedStyles() };
      await sheet.range('B2:B3').setValues([['complete'], [null]]);
      const edited = await rowStyles();
      await book.undo();
      const undone = await rowStyles();
      await book.redo();
      await sheet.range('A8').setValues([['complete']]);
      const fixedAfterEdit = await fixedStyles();
      return { initial, edited, undone, fixedAfterEdit };
    });
    const initial = [{ bold: true }, {}, {}];
    const edited = [{}, { bold: true }, {}];
    expect(history).toEqual({
      initial: { rows: initial, fixed: [{ bold: true }, { bold: true }] },
      edited,
      undone: initial,
      fixedAfterEdit: [{}, {}],
    });

    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Formula conditional formatting written to XLSX');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const converted = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'completion-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await converted.path())!),
    });
    await expect(review).toContainText('Formula conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Completion rules', exact: true })).toBeVisible();
    expect(
      await page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        return {
          rows: await sheet.getConditionalStyles('D2:D4'),
          fixed: await sheet.getConditionalStyles('G2:G3'),
          ruleCount: (await sheet.getConditionalFormats()).length,
        };
      }),
    ).toEqual({ rows: edited, fixed: [{}, {}], ruleCount: 2 });
  });
}

test('numeric conditional XLSX rules keep booleans unstyled through history', async ({ page }) => {
  const workbook = XLSX.read(
    readFileSync(
      new URL('../../benchmarks/xlsx-numeric-guard-2026-12-05.candidate.xlsx', import.meta.url),
    ),
    { bookFiles: true, sheetStubs: true },
  );
  const { file } = fromSheetJSWithRules(workbook);
  expect(file.schemaVersion === 5 && file.sheets[0].conditionalFormats[0].condition).toEqual({
    kind: 'number',
    operator: 'gte',
    first: 0,
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const styles = async () =>
      (await sheet.getConditionalStyles('B1:B10')).map((s) => s.color ?? null);
    const initial = await styles();
    const values = await sheet.range('B1:B10').getValues();
    await sheet.range('B4').setValues([[8]]);
    const changed = await styles();
    const undo = await book.undo();
    const undone = await styles();
    const redo = await book.redo();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return {
      initial,
      values,
      changed,
      undo,
      undone,
      redo,
      reopened: (await reopened.getConditionalStyles('B1:B10')).map((s) => s.color ?? null),
      changedValue: await reopened.range('B4').getValues(),
    };
  }, JSON.stringify(file));
  const red = '#ff0000';
  const initial = [red, red, null, null, null, null, null, null, null, red];
  const changed = initial.map((color, index) => (index === 3 ? red : color));
  expect(result).toEqual({
    initial,
    values: [[7], [0], [-1], [true], [false], ['7'], [null], [{ error: '#DIV/0!' }], [true], [1]],
    changed,
    undo: true,
    undone: initial,
    redo: true,
    reopened: changed,
    changedValue: [[8]],
  });
});

test('keeps mixed XLSX references when every area shares the relative axis', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = readFileSync(
    new URL('../../benchmarks/xlsx-common-axis-formulas-openpyxl-2026-12-05.xlsx', import.meta.url),
  );
  await page.locator('#file').setInputFiles({
    name: 'common-anchors.xlsx',
    mimeType: 'application/octet-stream',
    buffer: fixture,
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Common anchors', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = () => app.getWorkbook().getSheets()[0];
    const styles = () =>
      Promise.all(['B3', 'D4', 'G2', 'H5', 'D8'].map((cell) => sheet().getConditionalStyles(cell)));
    const initial = await styles();
    await sheet()
      .range('A4')
      .setValues([[11]]);
    await sheet()
      .range('H1')
      .setValues([[11]]);
    const changed = await styles();
    const revision = book.revision;
    const failures = [];
    for (const cell of ['A4', 'H1']) {
      failures.push(
        await sheet()
          .range(cell)
          .setValues([[-1]])
          .then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          ),
      );
    }
    const preserved = book.revision === revision;
    const ruleCounts = [
      (await sheet().getConditionalFormats()).length,
      (await sheet().getValidationRules()).length,
    ];
    await app.open(book.id);
    return { initial, changed, failures, preserved, ruleCounts, reopened: await styles() };
  });
  const changed = [[{}], [{ background: '#578138' }], [{}], [{ background: '#147ecc' }], [{}]];
  expect(result).toEqual({
    initial: [[{}], [{}], [{}], [{}], [{}]],
    changed,
    failures: ['VALIDATION_REJECTED', 'VALIDATION_REJECTED'],
    preserved: true,
    ruleCounts: [4, 4],
    reopened: changed,
  });
});

test('keeps fixed formula rules across multiple XLSX areas', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = readFileSync(
    new URL(
      '../../benchmarks/xlsx-multi-area-fixed-formulas-openpyxl-2026-12-05.xlsx',
      import.meta.url,
    ),
  );
  await page.locator('#file').setInputFiles({
    name: 'fixed-formula-rules.xlsx',
    mimeType: 'application/octet-stream',
    buffer: fixture,
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Fixed rules', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const id = app.getWorkbook().id;
    const data = () => app.getWorkbook().getSheets()[0];
    const styles = async () =>
      Promise.all(['B2', 'D3', 'F4', 'H4'].map((cell) => data().getConditionalStyles(cell)));
    const ruleCounts = {
      conditional: (await data().getConditionalFormats()).length,
      validation: (await data().getValidationRules()).length,
    };
    const initial = await styles();
    await data()
      .range('A1')
      .setValues([[-1]]);
    const changed = await styles();
    const before = app.getWorkbook().revision;
    const invalid = await data()
      .range('A1')
      .setValues([['text']])
      .then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
    const preserved = app.getWorkbook().revision === before;
    await app.open(id);
    return { ruleCounts, initial, changed, invalid, preserved, reopened: await styles() };
  });
  expect(result).toEqual({
    ruleCounts: { conditional: 4, validation: 4 },
    initial: [[{ background: '#578138' }], [{ background: '#578138' }], [{ bold: true }], [{}]],
    changed: [[{}], [{}], [{ bold: true }], [{}]],
    invalid: 'VALIDATION_REJECTED',
    preserved: true,
    reopened: [[{}], [{}], [{ bold: true }], [{}]],
  });
});

test('imports numeric conditional formatting across separate XLSX areas', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = readFileSync(
    new URL(
      '../../benchmarks/xlsx-multi-area-conditional-openpyxl-2026-12-05.xlsx',
      import.meta.url,
    ),
  );
  await page.locator('#file').setInputFiles({
    name: 'multi-area-conditional.xlsx',
    mimeType: 'application/octet-stream',
    buffer: fixture,
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Some conditional formatting rules were omitted');
  await expect(dialog).toContainText('Cell comparisons imported as numeric rules');
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Areas', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const id = app.getWorkbook().id;
    const inspect = async () => {
      const [sheet] = app.getWorkbook().getSheets();
      const rules = await sheet.getConditionalFormats();
      return {
        ids: rules.map(({ id }) => id),
        stops: rules.map(({ stopIfTrue }) => stopIfTrue),
        styles: await sheet.getConditionalStyles('A1:C3'),
      };
    };
    const imported = await inspect();
    await app.open(id);
    return { imported, reopened: await inspect() };
  });
  const expected = {
    ids: ['xlsx-1-1', 'xlsx-1-2', 'xlsx-2'],
    stops: [true, true, false],
    styles: [
      { background: '#d01020' },
      { bold: true },
      { background: '#d01020' },
      { bold: true },
      { bold: true },
      { bold: true },
      { bold: true },
      { bold: true },
      { bold: true },
    ],
  };
  expect(result).toEqual({ imported: expected, reopened: expected });
});

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips multi-area literal text conditional formatting from ${fixture}`, async ({
    page,
  }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-multi-area-text-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(review).toContainText('Text conditional formatting imported');
    await expect(review).toContainText('Some conditional formatting rules were omitted');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Tickets', exact: true })).toBeVisible();
    const readStyles = () =>
      page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        const cells = [
          'A2',
          'A3',
          'C2',
          'C6',
          'C7',
          'E2',
          'E6',
          'G2',
          'I5',
          'K2',
          'M5',
          'O2',
          'Q5',
        ];
        return Promise.all(cells.map(async (cell) => (await sheet.getConditionalStyles(cell))[0]));
      });
    const ready =
      fixture === 'source.xlsx' ? { color: '#c01020' } : { color: '#c01020', bold: true };
    const expected = [
      ready,
      { bold: true },
      { bold: true },
      ready,
      { bold: true },
      { color: '#008040' },
      { color: '#008040' },
      { color: '#003399' },
      { color: '#003399' },
      { color: '#993399' },
      { color: '#993399' },
      {},
      {},
    ];
    expect(await readStyles()).toEqual(expected);
    await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      await sheet.range('C6').setValues([['waiting']]);
    });
    expect((await readStyles())[3]).toEqual({ bold: true });
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect(await readStyles()).toEqual(expected);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Text conditional formatting uses XLSX text functions');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'text-format-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText('Text conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Tickets', exact: true })).toBeVisible();
    expect(await readStyles()).toEqual(expected);
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips blank and error conditional formatting from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-presence-conditional-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(review).toContainText('Formula conditional formatting imported');
    if (fixture === 'source.xlsx')
      await expect(review).toContainText('Some conditional formatting rules were omitted');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Presence', exact: true })).toBeVisible();
    const inspect = () =>
      page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        const main = await sheet.getConditionalStyles('B2:E11');
        const outside = await sheet.getConditionalStyles('H4:I5');
        return [...main, ...outside].map(({ background }) => background ?? null);
      });
    const blank = '#abe6a2';
    const nonblank = '#f6d688';
    const error = '#f09a9a';
    const nonerror = '#b7c7ef';
    const expected = [
      [blank, null, null, nonerror],
      [blank, null, null, nonerror],
      [blank, null, null, nonerror],
      [null, nonblank, null, nonerror],
      [null, nonblank, null, nonerror],
      [null, null, error, null],
      [null, nonblank, null, nonerror],
      [null, nonblank, null, nonerror],
      [null, null, error, null],
      [null, nonblank, null, nonerror],
      [blank, error, null, null],
    ].flat();
    expect(await inspect()).toEqual(expected);
    await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      await sheet.range('H4').setValues([['filled']]);
    });
    expect((await inspect())[40]).toBeNull();
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect(await inspect()).toEqual(expected);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Formula conditional formatting written to XLSX');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'presence-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText('Formula conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Presence', exact: true })).toBeVisible();
    expect(await inspect()).toEqual(expected);
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips referenced conditional thresholds from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(
        `../../benchmarks/xlsx-referenced-conditional-2026-12-05/${fixture}`,
        import.meta.url,
      ),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(review).toContainText(
      'Cell comparisons with worksheet references imported as numeric formulas',
    );
    await expect(review).toContainText('Some conditional formatting rules were omitted');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Thresholds', exact: true })).toBeVisible();
    const colors = () =>
      page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        const cells = ['A2', 'A4', 'C5', 'E2', 'E3', 'G2', 'G3', 'J2', 'J5', 'O2'];
        return Promise.all(
          cells.map(async (cell) => (await sheet.getConditionalStyles(cell))[0].background ?? null),
        );
      });
    const original = [
      '#f09999',
      null,
      '#f09999',
      '#9ad4a1',
      '#9ad4a1',
      null,
      '#9ad4a1',
      '#a5bff3',
      '#a5bff3',
      null,
    ];
    expect(await colors()).toEqual(original);
    const select = page.getByRole('textbox', { name: 'Cell address' });
    await select.fill('H1');
    await select.press('Enter');
    const formula = page.getByRole('combobox', { name: 'Formula bar' });
    await expect(formula).toHaveValue('5');
    await formula.fill('6');
    await formula.press('Enter');
    await expect.poll(() => readForPoll(page, 'H1')).toEqual([[6]]);
    const edited = [...original];
    edited[2] = null;
    expect(await colors()).toEqual(edited);
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect(await colors()).toEqual(original);
    await page.evaluate(() => window.opensheet.getWorkbook().redo());
    expect(await colors()).toEqual(edited);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Formula conditional formatting written to XLSX');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'referenced-thresholds-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText('Formula conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Thresholds', exact: true })).toBeVisible();
    expect(await colors()).toEqual(edited);
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`reports print layout differences from ${fixture} before replacing the workbook`, async ({
    page,
  }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-print-layout-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const original = await page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    const open = async () => {
      await page
        .locator('#file')
        .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
      for (const text of [
        'Print layout: Worksheet print settings imported',
        'Fit report: Fit to one page imported',
      ])
        await expect(review).toContainText(text);
      if (fixture === 'calc-saved.xlsx')
        await expect(review).toContainText(
          'Fit report: Some XLSX page setup settings are not imported',
        );
      await expect(review).not.toContainText('ORDER REGISTER');
    };
    await open();
    await review.getByRole('button', { name: 'Close dialog', exact: true }).click();
    await expect(review).toBeHidden();
    expect(
      await page.evaluate(() => {
        const book = window.opensheet.getWorkbook();
        return { id: book.id, revision: book.revision };
      }),
    ).toEqual(original);
    await open();
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Print layout', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'E22')).toEqual([['excluded 22']]);
    const settings = await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].getPrintSettings(),
    );
    expect(settings).toMatchObject({
      paper: 'A5',
      scale: 75,
      rowBreaks: [11],
      columnBreaks: [2],
      headerFooter: { header: { center: 'ORDER REGISTER' }, footer: { center: 'Page &P' } },
      appearance: {
        gridLines: true,
        headings: true,
        horizontalCentered: true,
        verticalCentered: false,
      },
    });
    await page.locator('#export-xlsx').click();
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'print-layout-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    // The mapped settings alone can be reimported without a compatibility approval.
    await expect
      .poll(
        async () =>
          (await review.isVisible()) ||
          (await page.evaluate(() => window.opensheet.getWorkbook().id)) !== prior,
      )
      .toBe(true);
    if (await review.isVisible())
      await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    expect(
      await page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].getPrintSettings()),
    ).toEqual(settings);

    await page.reload();
    await expect(page.getByRole('tab', { name: 'Fit report', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'H25', 1)).toEqual([['Fit boundary']]);
  });
}

test('imports delimited text with empty fields after enabling worksheet stubs', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'blank-fields.csv',
    mimeType: 'text/csv',
    buffer: Buffer.from('left,,right\n1,,3'),
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toBeVisible();
  const confirm = dialog.getByRole('button', { name: 'Import converted workbook' });
  if (await confirm.isVisible()) await confirm.click();
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().id))
    .not.toBe(original);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:C2').getValues(),
    ),
  ).toEqual([
    ['left', null, 'right'],
    [1, null, 3],
  ]);
});

test('imports independent formulas without cached values and recalculates after reopen', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL('../../benchmarks/formula-uncached-openpyxl-2026-11-11.xlsx', import.meta.url),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles({ name: 'uncached.xlsx', mimeType: 'application/octet-stream', buffer });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Formula uses a function that OpenSheet does not support');
  const confirm = dialog.getByRole('button', { name: 'Import converted workbook' });
  if (await confirm.isVisible()) await confirm.click();
  await expect(page.getByRole('tab', { name: 'Sheet', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    const first = await sheet.range('A1:A3').getValues();
    const cached = await Promise.all(
      [0, 1, 2].map(async (row) => !!(await book.getCell(sheet.id, row, 0))?.cached),
    );
    const display = await sheet.range('A3').getDisplayValues();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return { first, cached, display, reopened: await sheet.range('A1:A3').getValues() };
  });
  expect(result).toEqual({
    first: [[64], [1], [{ error: '#NAME?' }]],
    cached: [false, false, false],
    display: [['#NAME?']],
    reopened: [[64], [1], [{ error: '#NAME?' }]],
  });
});

test('imports supported exponent formulas with source precedence and reopens', async ({ page }) => {
  const sheet = XLSX.utils.aoa_to_sheet([[null], [null]]);
  sheet.A1 = { t: 'n', f: '2^3^2', v: 64 };
  sheet.A2 = { t: 'n', f: '-2^2', v: 4 };
  sheet.A3 = { t: 'n', f: '2^+3^2', v: 64 };
  sheet['!ref'] = 'A1:A3';
  const buffer = XLSX.write(XLSX.utils.book_new(sheet, 'Power compatible'), {
    type: 'buffer',
    bookType: 'xlsx',
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles({ name: 'power.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(page.getByRole('tab', { name: 'Power compatible', exact: true })).toBeVisible();
  const values = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const first = await book.getSheets()[0].range('A1:A3').getValues();
    await app.open(book.id);
    book = app.getWorkbook();
    return { first, reopened: await book.getSheets()[0].range('A1:A3').getValues() };
  });
  expect(values).toEqual({ first: [[64], [4], [64]], reopened: [[64], [4], [64]] });
});

test('warns about differing exponent precedence before importing XLSX', async ({ page }) => {
  const sheet = XLSX.utils.aoa_to_sheet([[null], [null]]);
  sheet.A1 = { t: 'n', f: '2^3^2', v: 64 };
  sheet.A2 = { t: 'n', f: '-2^2', v: 4 };
  sheet.A3 = { t: 'n', f: 'UNSUPPORTED(1)^-2', v: 0 };
  sheet['!ref'] = 'A1:A3';
  const workbook = XLSX.utils.book_new(sheet, 'Power precedence');
  const buffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page
    .locator('#file')
    .setInputFiles({ name: 'precedence.xlsx', mimeType: 'application/octet-stream', buffer });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Exponentiation and negation may calculate differently');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Power precedence', exact: true })).toBeVisible();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([[64], [4]]);
});
import { fromSheetJS } from '../../packages/adapter-sheetjs/src/index.js';

test('rejects unterminated worksheet markup without replacing the workbook', async ({ page }) => {
  const source = XLSX.utils.book_new(XLSX.utils.aoa_to_sheet([[5]]), 'Malformed');
  const zip = XLSX.CFB.read(XLSX.write(source, { type: 'buffer', bookType: 'xlsx' }), {
    type: 'buffer',
  });
  const part = XLSX.CFB.find(zip, '/xl/worksheets/sheet1.xml');
  part.content = Buffer.concat([Buffer.from(part.content), Buffer.from('<!--'.repeat(20_000))]);
  part.size = part.content.length;
  const buffer = XLSX.CFB.write(zip, {
    type: 'buffer',
    fileType: 'zip',
    compression: true,
  }) as Buffer;
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(() => ({
    id: window.opensheet.getWorkbook().id,
    revision: window.opensheet.getWorkbook().revision,
  }));
  await page
    .locator('#file')
    .setInputFiles({ name: 'malformed.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(page.locator('#notice')).toContainText('Unterminated XLSX XML markup');
  expect(
    await page.evaluate(() => ({
      id: window.opensheet.getWorkbook().id,
      revision: window.opensheet.getWorkbook().revision,
    })),
  ).toEqual(before);
});

test('rejects an oversized XLSX formula without replacing the current workbook', async ({
  page,
}) => {
  const sheet = XLSX.utils.aoa_to_sheet([[1]]);
  sheet.A1 = { t: 'n', f: 'A'.repeat(32_769), v: 1 };
  const book = XLSX.utils.book_new(sheet, 'Oversized');
  const buffer = Buffer.from(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }));
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(async () => {
    const current = window.opensheet.getWorkbook();
    return {
      id: current.id,
      revision: current.revision,
      cells: await current.getSheets()[0].range('A1:B3').getInputs(),
    };
  });
  await page
    .locator('#file')
    .setInputFiles({ name: 'oversized.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(page.locator('#notice')).toContainText('Formula exceeds text limit');
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      await app.open(app.getWorkbook().id);
      const current = app.getWorkbook();
      return {
        id: current.id,
        revision: current.revision,
        cells: await current.getSheets()[0].range('A1:B3').getInputs(),
      };
    }),
  ).toEqual(before);
});

test('preserves long formula inputs across XLSX import and reopen', async ({ page }) => {
  const formulas = ['A'.repeat(32_000), '['.repeat(32_000), 'SUM(1,UNKNOWN(2))'];
  const sheet = XLSX.utils.aoa_to_sheet([[1], [2], [3]]);
  for (let row = 0; row < formulas.length; row++)
    sheet[`A${row + 1}`] = { t: 'n', f: formulas[row], v: row + 1 };
  const book = XLSX.utils.book_new(sheet, 'Long formulas');
  const buffer = Buffer.from(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }));
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles({ name: 'long-formulas.xlsx', mimeType: 'application/octet-stream', buffer });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Formula uses a function that OpenSheet does not support');
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Long formulas', exact: true })).toBeVisible();
  if (await page.getByRole('dialog').isVisible())
    await page.getByRole('button', { name: 'Close dialog' }).click();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const read = async () => {
      const current = app.getWorkbook();
      const sheet = current.getSheets()[0];
      return Promise.all(
        [0, 1, 2].map(async (row) => (await current.getCell(sheet.id, row, 0))?.input),
      );
    };
    const initial = await read();
    await app.open(app.getWorkbook().id);
    return { initial, reopened: await read() };
  });
  const expected = formulas.map((expression) => ({ type: 'formula', expression }));
  expect(result).toEqual({ initial: expected, reopened: expected });
});

test('warns about an unsupported function before importing XLSX', async ({ page }) => {
  const sheet = XLSX.utils.aoa_to_sheet([[1]]);
  sheet.A1 = { t: 'n', f: 'UNKNOWN(1)', v: 42 };
  const book = XLSX.utils.book_new(sheet, 'Functions');
  const buffer = Buffer.from(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }));
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page
    .locator('#file')
    .setInputFiles({ name: 'function.xlsx', mimeType: 'application/octet-stream', buffer });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Formula uses a function that OpenSheet does not support');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
});

test('discloses external formula references before import without fetching them', async ({
  page,
}) => {
  const sheet = XLSX.utils.aoa_to_sheet([[1]]);
  sheet.A1 = { t: 'n', f: "'[external.invalid]Data'!A1", v: 42 };
  const book = XLSX.utils.book_new(sheet, 'External');
  const buffer = Buffer.from(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }));
  const requests: string[] = [];
  page.on('request', (request) => {
    if (request.url().includes('external.invalid')) requests.push(request.url());
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page
    .locator('#file')
    .setInputFiles({ name: 'external.xlsx', mimeType: 'application/octet-stream', buffer });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText(
    'External workbook and structured table references are not evaluated',
  );
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'External', exact: true })).toBeVisible();
  expect(requests).toEqual([]);
});

function fixture(relocated: boolean, mixedCase = false) {
  const source = XLSX.utils.book_new(XLSX.utils.aoa_to_sheet([[5]]), 'Rule data');
  const zip = XLSX.CFB.read(XLSX.write(source, { type: 'buffer', bookType: 'xlsx' }), {
    type: 'buffer',
  });
  const path = 'xl/worksheets/sheet1.xml';
  const part = XLSX.CFB.find(zip, `/${path}`);
  const xml = Buffer.from(part.content).toString('utf8');
  const rules = `<!-- <dataValidation/> <conditionalFormatting/> -->
  <conditionalFormatting sqref="A1"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>
  <dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="A1"><formula1>0</formula1></dataValidation></dataValidations>`;
  part.content = Buffer.from(xml.replace('</worksheet>', `${rules}</worksheet>`));
  part.size = part.content.length;
  if (relocated) {
    const replacement = 'xl/custom/rules.xml';
    const index = zip.FileIndex.indexOf(part);
    zip.FullPaths[index] = `Root Entry/${replacement}`;
    part.name = 'rules.xml';
    for (const name of ['/[Content_Types].xml', '/xl/_rels/workbook.xml.rels']) {
      const item = XLSX.CFB.find(zip, name);
      const text = Buffer.from(item.content).toString('utf8');
      item.content = Buffer.from(text.replaceAll('worksheets/sheet1.xml', 'custom/rules.xml'));
      item.size = item.content.length;
    }
  }
  if (mixedCase) {
    const manifest = XLSX.CFB.find(zip, '/[Content_Types].xml');
    manifest.content = Buffer.from(
      Buffer.from(manifest.content)
        .toString('utf8')
        .replaceAll('worksheets/sheet1.xml', 'worksheets/SHEET1.XML'),
    );
    manifest.size = manifest.content.length;
    const index = zip.FileIndex.indexOf(manifest);
    zip.FullPaths[index] = 'Root Entry/[content_types].xml';
    manifest.name = '[content_types].xml';
  }
  return XLSX.CFB.write(zip, { type: 'buffer', fileType: 'zip', compression: true }) as Buffer;
}

for (const source of ['conventional', 'declared custom', 'mixed case', 'openpyxl'] as const) {
  test(`discloses dropped worksheet rules in ${source} XLSX`, async ({ page }) => {
    const independent = source === 'openpyxl';
    const buffer = independent
      ? readFileSync(new URL('../../benchmarks/xlsx-rule-loss.openpyxl.xlsx', import.meta.url))
      : fixture(source === 'declared custom', source === 'mixed case');
    const workbook = XLSX.read(buffer, { bookFiles: true });
    const report = fromSheetJS(workbook).report;
    expect(
      report.issues.filter((issue) =>
        ['data-validation', 'conditional-formatting'].includes(issue.feature),
      ),
    ).toEqual([
      expect.objectContaining({ feature: 'data-validation', count: independent ? 3 : 1 }),
      expect.objectContaining({ feature: 'conditional-formatting', count: independent ? 2 : 1 }),
    ]);
    expect(() => fromSheetJS(workbook, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page
      .locator('#file')
      .setInputFiles({ name: 'rules.xlsx', mimeType: 'application/octet-stream', buffer });
    const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(dialog).toContainText('Data validation rules are not imported');
    await expect(dialog).toContainText('Conditional formatting is not imported');
    expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
    await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Rule data', exact: true })).toBeVisible();
    expect(
      await page.evaluate(async () =>
        window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
      ),
    ).toEqual([[5]]);
  });
}

test('publishes retained decimal validation after XLSX review and restores it on scene reopen', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL('../../benchmarks/xlsx-decimal-validation.openpyxl.xlsx', import.meta.url),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'decimal-validation.xlsx',
    mimeType: 'application/octet-stream',
    buffer,
  });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Numeric validation rules imported from XLSX decimal rules');
  await expect(dialog).toContainText('Custom input prompts and error messages were omitted');
  await expect(dialog).toContainText('Some data validation rules are not imported');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Decimal data', exact: true })).toBeVisible();
  const retained = await page.evaluate(async () => {
    const [data, other] = window.opensheet.getWorkbook().getSheets();
    const outcome = (position: string, input: number) =>
      data
        .range(position)
        .setValues([[input]])
        .then(
          () => 'published',
          (error: { code: string }) => error.code,
        );
    return {
      reject: await outcome('A102', -1),
      warning: await outcome('B1', -3),
      prompted: await outcome('E1', -3),
      unsupported: await outcome('C1', 1),
      cells: await data.range('A1:F1').getValues(),
      unrelated: await other.range('A1').getValues(),
    };
  });
  expect(retained).toEqual({
    reject: 'VALIDATION_REJECTED',
    warning: 'VALIDATION_WARNING',
    prompted: 'VALIDATION_REJECTED',
    unsupported: 'published',
    cells: [[5, -2, 1, 6, 9, 20]],
    unrelated: [['keep']],
  });
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Decimal data', exact: true })).toBeVisible();
  const reopened = await page.evaluate(async () => {
    const [data] = window.opensheet.getWorkbook().getSheets();
    return {
      policies: (await data.getValidationRules()).map(({ rule }) => rule.policy),
      values: await data.range('A1:C1').getValues(),
    };
  });
  expect(reopened).toEqual({
    policies: ['reject', 'reject', 'warn', 'reject'],
    values: [[5, -2, 1]],
  });
});

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`retains rules with validation presentation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(
        `../../benchmarks/xlsx-validation-presentation-2026-12-05/${fixture}`,
        import.meta.url,
      ),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    await expect(compatibility).toContainText(
      'Custom input prompts and error messages were omitted',
    );
    await expect(compatibility).toContainText(
      'List rules with hidden dropdowns use the OpenSheet choice control',
    );
    await expect(compatibility).toContainText(
      'Information alerts use the OpenSheet validation warning review',
    );
    await expect(compatibility).not.toContainText('Positive numbers only.');
    await compatibility.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Order entry', exact: true })).toBeVisible();
    const select = async (cell: string) => {
      const address = page.getByRole('textbox', { name: 'Cell address' });
      await address.fill(cell);
      await address.press('Enter');
      await expect(address).toHaveValue(cell);
    };
    await select('C2');
    const choice = page.getByRole('combobox', { name: 'Choose a value for C2' });
    await expect(choice.getByRole('option')).toHaveText(['Choose value', 'Open', 'Closed']);
    await choice.selectOption({ label: 'Closed' });
    await expect.poll(() => readForPoll(page, 'C2')).toEqual([['Closed']]);

    await select('D6');
    const formula = page.getByRole('combobox', { name: 'Formula bar' });
    const warning = page.getByRole('dialog', { name: 'Review validation warnings' });
    await formula.fill('-4');
    await formula.press('Enter');
    await expect(warning).toContainText('Order entry!D6');
    expect(await readForPoll(page, 'D6')).toEqual([[4]]);
    await warning.getByRole('button', { name: 'Cancel', exact: true }).click();
    expect(await readForPoll(page, 'D6')).toEqual([[4]]);
    await page.getByRole('button', { name: 'Dismiss draft from Order entry!D6' }).click();
    await formula.fill('-5');
    await formula.press('Enter');
    await warning.getByRole('button', { name: 'Save anyway' }).click();
    await expect.poll(() => readForPoll(page, 'D6')).toEqual([[-5]]);

    await page.locator('#export-xlsx').click();
    await expect(compatibility).toContainText(
      'Numeric validation rules written as XLSX decimal rules',
    );
    const save = page.waitForEvent('download');
    await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
    const download = await save;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'presentation-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await download.path())!),
    });
    await expect(compatibility).toContainText('Numeric validation rules imported');
    await expect(compatibility).not.toContainText(
      'Custom input prompts and error messages were omitted',
    );
    await compatibility.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Order entry', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'D6')).toEqual([[-5]]);
    expect(await readForPoll(page, 'C2')).toEqual([['Closed']]);
    expect(
      await page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        return (await sheet.getValidationRules()).map(({ rule }) => rule.policy);
      }),
    ).toEqual([
      'reject',
      'warn',
      'reject',
      'warn',
      'warn',
      ...(fixture === 'calc-saved.xlsx' ? ['reject'] : []),
      'reject',
    ]);
  });
}

for (const [filename, stopIfTrue] of [
  ['source.xlsx', true],
  ['calc-saved.xlsx', false],
] as const) {
  test(`imports guarded numeric conditional formatting from ${filename} through file review`, async ({
    page,
  }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-conditional-reader-2026-12-03/${filename}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page
      .locator('#file')
      .setInputFiles({ name: filename, mimeType: 'application/octet-stream', buffer });
    const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(dialog).toContainText('Guarded numeric conditional formatting imported from XLSX');
    const confirm = dialog.getByRole('button', { name: 'Import converted workbook' });
    if (filename === 'source.xlsx') {
      await expect(confirm).toHaveCount(0);
      await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, original);
      await dialog.getByRole('button', { name: 'Close dialog' }).click();
    } else {
      expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
      await confirm.click();
    }
    await expect(page.getByRole('tab', { name: 'Data', exact: true })).toBeVisible();
    const restored = await page.evaluate(async () => {
      const [data, rates] = window.opensheet.getWorkbook().getSheets();
      const style = await data.getConditionalStyles('B2');
      const textStyle = await data.getConditionalStyles('A2');
      const rejected = await data
        .range('B2')
        .setValues([[31]])
        .then(
          () => 'accepted',
          (error: { code: string }) => error.code,
        );
      const validationPreserved = await data.range('B2').getValues();
      await data.range('B2').setValues([[-3]]);
      return {
        style,
        textStyle,
        rejected,
        validationPreserved,
        edited: await data.getConditionalStyles('B2'),
        rates: await rates.getConditionalFormats(),
      };
    });
    expect(restored.style).toEqual([
      {
        bold: true,
        background: '#abcd12',
        color: '#123abc',
        ...(stopIfTrue ? {} : { italic: true }),
      },
    ]);
    expect(restored.textStyle).toEqual([{}]);
    expect(restored.rejected).toBe('VALIDATION_REJECTED');
    expect(restored.validationPreserved).toEqual([[-2]]);
    expect(restored.edited).toEqual([{ italic: true, color: '#ff0000' }]);
    expect(restored.rates).toMatchObject([{ stopIfTrue }]);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Data', exact: true })).toBeVisible();
    const reopened = await page.evaluate(async () => {
      const [data] = window.opensheet.getWorkbook().getSheets();
      return {
        rules: (await data.getConditionalFormats()).map((rule) => rule.stopIfTrue),
        value: await data.range('B2').getValues(),
        style: await data.getConditionalStyles('B2'),
      };
    });
    expect(reopened).toEqual({ rules: [stopIfTrue, false], value: [[-3]], style: restored.edited });
  });
}

for (const [system, fixture, first] of [
  ['1900', 'source-1900.xlsx', 45351],
  ['1904', 'calc-1904.xlsx', 43889],
] as const) {
  test(`round-trips date validation through the XLSX Workers in the ${system} date system`, async ({
    page,
  }) => {
    const buffer = readFileSync(
      new URL(
        `../../benchmarks/xlsx-date-validation-reader-2026-12-03/${fixture}`,
        import.meta.url,
      ),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
    const restore = async (name: string, buffer: Buffer, needsReview: boolean) => {
      const previous = await page.evaluate(() => window.opensheet.getWorkbook().id);
      await page
        .locator('#file')
        .setInputFiles({ name, mimeType: 'application/octet-stream', buffer });
      await expect(dialog).toContainText(
        'Date validation imported with serial bounds in the workbook date system',
      );
      const confirm = dialog.getByRole('button', { name: 'Import converted workbook' });
      if (needsReview) await confirm.click();
      else {
        await expect(confirm).toHaveCount(0);
        await dialog.getByRole('button', { name: 'Close dialog' }).click();
      }
      await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, previous);
      await expect(dialog).toBeHidden();
      await expect(page.getByRole('tab', { name: 'Dates', exact: true })).toBeVisible();
    };
    await restore(fixture, buffer, system === '1904');
    const checked = await page.evaluate(
      async ({ day }) => {
        const book = window.opensheet.getWorkbook();
        const [sheet] = book.getSheets();
        const value = await sheet.range('A2').getValues();
        const code = (cell: string, value: number) =>
          sheet
            .range(cell)
            .setValues([[value]])
            .then(
              () => 'accepted',
              (error: { code: string }) => error.code,
            );
        return {
          system: book.getMetadata().dateSystem,
          value,
          lower: await code('A2', day - 0.25),
          upper: await code('A3', day + 1.8),
          equal: await code('C2', day),
          warning: await code('B101', day - 1),
          inside: await code('A3', day + 1.75),
        };
      },
      { day: first },
    );
    expect(checked).toEqual({
      system,
      value: [[first + 0.5]],
      lower: 'VALIDATION_REJECTED',
      upper: 'VALIDATION_REJECTED',
      equal: 'VALIDATION_REJECTED',
      warning: 'VALIDATION_WARNING',
      inside: 'accepted',
    });
    await page.locator('#export-xlsx').click();
    await expect(dialog).toContainText(
      'Date validation written with serial bounds in the workbook date system',
    );
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
    const file = await download;
    const exported = readFileSync((await file.path())!);
    const xlsx = XLSX.read(exported, { type: 'buffer' });
    expect(Boolean(xlsx.Workbook?.WBProps?.date1904)).toBe(system === '1904');
    await restore(`roundtrip-${system}.xlsx`, exported, false);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Dates', exact: true })).toBeVisible();
    const restored = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      return {
        system: book.getMetadata().dateSystem,
        rules: (await sheet.getValidationRules()).map(({ rule }) => rule),
        changed: await sheet.range('A3').getValues(),
      };
    });
    expect(restored).toEqual({
      system,
      changed: [[first + 1.75]],
      rules: [
        {
          kind: 'date',
          operator: 'between',
          first,
          second: first + 1.75,
          policy: 'reject',
          allowBlank: false,
        },
        { kind: 'date', operator: 'gte', first, policy: 'warn', allowBlank: true },
        { kind: 'date', operator: 'gt', first, policy: 'reject', allowBlank: false },
      ],
    });
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`restores available list validation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(
        `../../benchmarks/xlsx-list-validation-reader-2026-12-03/${fixture}`,
        import.meta.url,
      ),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    await expect(review).toContainText('XLSX list options imported as text');
    await expect(review).toContainText('Some data validation rules are not imported');
    await expect(review).toContainText('Source edits will not update the options');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Choices', exact: true })).toBeVisible();
    const inline = ['Open', 'R&D', 'He said "Go"', 'Grün'];
    const verified = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return {
        options: (await sheet.getValidationRules()).map(
          ({ rule }) => rule.kind === 'list' && rule.values,
        ),
        boolean: await sheet.range('B4').getValues(),
        formula: await sheet.range('B4').getFormulas(),
      };
    });
    expect(verified.options).toEqual([inline, ['007', 7, true, 'Closed'], ['Approve', 'Review']]);
    expect(verified.boolean).toEqual([[true]]);
    expect(verified.formula).toEqual([[fixture === 'calc-saved.xlsx' ? 'TRUE()' : null]]);

    await page.evaluate(() => {
      const app = window.opensheet;
      const [sheet] = app.getWorkbook().getSheets();
      app.selection.set({ sheetId: sheet.id, ...sheet.range('B2').bounds });
    });
    const dropdown = page.getByRole('combobox', { name: 'Choose a value for B2' });
    await expect(dropdown.getByRole('option')).toHaveText([
      'Choose value',
      '007',
      '7',
      'TRUE',
      'Closed',
    ]);
    await dropdown.selectOption({ label: '7' });
    await expect.poll(() => readForPoll(page, 'B2')).toEqual([[7]]);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Text options written as XLSX drop-down lists');
    await expect(review).toContainText('Typed options use a hidden worksheet');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'list-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText('XLSX list options imported as text');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Choices', exact: true })).toBeVisible();
    const loaded = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return (await sheet.getValidationRules()).map(
        ({ rule }) => rule.kind === 'list' && rule.values,
      );
    });
    expect(loaded).toEqual([inline, ['007', 7, true, 'Closed'], ['Approve', 'Review']]);
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`restores scoped named list validation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-named-list-validation-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(review).toContainText('Source edits will not update the options');
    await expect(review).toContainText('Some data validation rules are not imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Orders', exact: true })).toBeVisible();
    const orders = ['007', '7', 'TRUE'];
    const returns = ['Return', 'Exchange'];
    const selectA2 = async () => {
      await page.evaluate(() => {
        const app = window.opensheet;
        const selected = app.selection.get();
        const sheet = app
          .getWorkbook()
          .getSheets()
          .find(({ id }) => id === selected?.sheetId)!;
        app.selection.set({ sheetId: sheet.id, ...sheet.range('A2').bounds });
      });
      return page.getByRole('combobox', { name: 'Choose a value for A2' });
    };
    const ordersDropdown = await selectA2();
    await expect(ordersDropdown.getByRole('option')).toHaveText(['Choose value', ...orders]);
    await ordersDropdown.selectOption({ label: '7' });
    await expect.poll(() => readForPoll(page, 'A2')).toEqual([[7]]);
    await page.getByRole('tab', { name: 'Returns', exact: true }).click();
    const returnsDropdown = await selectA2();
    await expect(returnsDropdown.getByRole('option')).toHaveText(['Choose value', ...returns]);
    await returnsDropdown.selectOption({ label: 'Exchange' });
    await expect.poll(() => readForPoll(page, 'A2', 1)).toEqual([['Exchange']]);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Orders', exact: true })).toBeVisible();
    await page.getByRole('tab', { name: 'Returns', exact: true }).click();
    const reopened = await selectA2();
    await expect(reopened.getByRole('option')).toHaveText(['Choose value', ...returns]);
    await expect.poll(() => readForPoll(page, 'A2', 1)).toEqual([['Exchange']]);
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips text-length validation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(
        `../../benchmarks/xlsx-text-length-validation-reader-2026-12-03/${fixture}`,
        import.meta.url,
      ),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    await expect(review).toContainText(
      'OpenSheet counts Unicode code points and checks text values only',
    );
    await expect(review).toContainText('Some data validation rules are not imported');
    if (fixture === 'source.xlsx')
      await expect(review).toContainText(
        'Supplementary Unicode text recovered from a verified XLSX cell',
      );
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Lengths', exact: true })).toBeVisible();
    const result = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      const values = await sheet.range('A2:A3').getValues();
      const unused = await sheet.range('C2').getValues();
      const code = (cell: string, value: string | number | null) =>
        sheet
          .range(cell)
          .setValues([[value]])
          .then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
      return {
        values,
        unused,
        tooLong: await code('A103', '😀😀😀'),
        numeric: await code('A103', 12),
        blank: await code('B4', null),
        accepted: await code('A103', '字😀'),
      };
    });
    expect(result).toEqual({
      values: [['😀😀'], ['e\u0301']],
      unused: [[12]],
      tooLong: 'VALIDATION_REJECTED',
      numeric: 'VALIDATION_REJECTED',
      blank: 'VALIDATION_WARNING',
      accepted: 'accepted',
    });
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Text length rules written to XLSX');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const converted = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'text-length-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await converted.path())!),
    });
    await expect(review).toContainText('Text length rules imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Lengths', exact: true })).toBeVisible();
    const restored = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return {
        value: await sheet.range('A103').getValues(),
        rules: (await sheet.getValidationRules()).map(({ rule }) => [rule.kind, rule.policy]),
      };
    });
    expect(restored).toEqual({
      value: [['字😀']],
      rules: [
        ['textLength', 'reject'],
        ['textLength', 'warn'],
      ],
    });
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips logical validation predicates from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-logical-validation-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    await expect(review).toContainText('Custom validation imported');
    await expect(review).toContainText('Some data validation rules are not imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Entries', exact: true })).toBeVisible();
    const edits = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      const write = (address: string, value: string | number | boolean) =>
        sheet
          .range(address)
          .setValues([[value]])
          .then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
      return [
        await write('A2', true),
        await write('A2', -2),
        await write('A5', -2),
        await write('B2', 7),
        await write('B2', 'memo'),
      ];
    });
    expect(edits).toEqual([
      'VALIDATION_REJECTED',
      'VALIDATION_REJECTED',
      'accepted',
      'VALIDATION_WARNING',
      'accepted',
    ]);
    expect(await readForPoll(page, 'A2')).toEqual([[2]]);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Other XLSX editors may compare mixed types');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const file = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'logical-validation-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await file.path())!),
    });
    await expect(review).toContainText('Custom validation imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Entries', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'A5')).toEqual([[-2]]);
    expect(await readForPoll(page, 'B2')).toEqual([['memo']]);
    const expressions = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return (await sheet.getValidationRules()).map(
        ({ rule }) => rule.kind === 'formula' && rule.expression,
      );
    });
    expect(expressions).toEqual([
      'AND(ISNUMBER(A2),NOT(ISLOGICAL(A2)),A2>=-2,A2<=9)',
      'OR(ISBLANK(B2),ISTEXT(B2))',
      'NOT(ISNUMBER($H$2))',
      'AND(ISNUMBER($A2),$A2>=0)',
      'AND(ISNUMBER($A2),$A2>=0)',
      ...(fixture === 'calc-saved.xlsx' ? ['AND(ISNUMBER(A2),A2>0.123456789012346)'] : []),
    ]);
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips whole-number validation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-whole-validation-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    await expect(review).toContainText('Whole-number validation imported as a formula');
    await expect(review).toContainText('Some data validation rules are not imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Quantities', exact: true })).toBeVisible();
    const edits = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      const write = (cell: string, value: number | string | boolean) =>
        sheet
          .range(cell)
          .setValues([[value]])
          .then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
      return [
        await write('A2', '2'),
        await write('A2', 2.5),
        await write('J12', true),
        await write('J12', -2),
        await write('C4', 3.5),
        await write('C4', 3),
      ];
    });
    expect(edits).toEqual([
      'VALIDATION_REJECTED',
      'VALIDATION_REJECTED',
      'VALIDATION_REJECTED',
      'accepted',
      'VALIDATION_WARNING',
      'accepted',
    ]);
    expect(await readForPoll(page, 'A2')).toEqual([[-2]]);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Whole-number validation uses XLSX whole rules');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'whole-validation-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText('Whole-number validation imported as a formula');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Quantities', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'C3:C4')).toEqual([[2.5], [3]]);
    expect(await readForPoll(page, 'J12')).toEqual([[-2]]);
    const restored = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      const rules = await sheet.getValidationRules();
      return { count: rules.length, split: rules[1].rule };
    });
    expect(restored).toEqual({
      count: 9,
      split: {
        kind: 'formula',
        expression: 'AND(ISNUMBER(J12),NOT(ISLOGICAL(J12)),J12=INT(J12),AND(J12>=-2,J12<=9))',
        allowBlank: false,
        policy: 'reject',
      },
    });
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips time validation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-time-validation-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    await expect(review).toContainText('Time validation imported as a formula');
    await expect(review).toContainText('Some data validation rules are not imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Schedule', exact: true })).toBeVisible();
    const edits = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      const write = (cell: string, value: number | string | boolean) =>
        sheet
          .range(cell)
          .setValues([[value]])
          .then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
      return [
        await write('A2', '12:00'),
        await write('A2', true),
        await write('A2', 8 / 24 - 1e-15),
        await write('A2', 8 / 24),
        await write('J13', 17 / 24),
        await write('H2', 1.25),
        await write('C4', 0.75),
        await write('C4', 0.5),
      ];
    });
    expect(edits).toEqual([
      'VALIDATION_REJECTED',
      'VALIDATION_REJECTED',
      'VALIDATION_REJECTED',
      'accepted',
      'accepted',
      'VALIDATION_REJECTED',
      'VALIDATION_WARNING',
      'accepted',
    ]);
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Time validation uses XLSX time rules');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'time-validation-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText('Time validation imported as a formula');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Schedule', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'A2')).toEqual([[8 / 24]]);
    expect(await readForPoll(page, 'J13')).toEqual([[17 / 24]]);
    expect(await readForPoll(page, 'C3:C4')).toEqual([[1.25], [0.5]]);
    const rules = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return sheet.getValidationRules();
    });
    expect(rules).toHaveLength(9);
    expect(rules[1].rule).toMatchObject({
      expression:
        'AND(ISNUMBER(J12),NOT(ISLOGICAL(J12)),J12>=0,J12<1,AND(J12>=TIME(8,0,0),J12<=TIME(17,0,0)))',
      allowBlank: false,
      policy: 'reject',
    });
  });
}

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips referenced decimal validation from ${fixture}`, async ({ page }) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-referenced-decimal-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page
      .locator('#file')
      .setInputFiles({ name: fixture, mimeType: 'application/octet-stream', buffer });
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(review).toContainText(
      'Decimal validation with cell references imported as formulas',
    );
    await expect(review).toContainText('Some data validation rules are not imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Limits', exact: true })).toBeVisible();
    const exercise = () =>
      page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        const [sheet] = book.getSheets();
        const before = book.revision;
        const attempt = (cell: string, value: number) =>
          sheet
            .range(cell)
            .setValues([[value]])
            .then(
              () => 'accepted',
              (error: { code: string }) => error.code,
            );
        const failures = [await attempt('H1', 5), await attempt('K1', 9), await attempt('H3', 6)];
        return { failures, unchanged: book.revision === before };
      });
    const rejected = {
      failures: ['VALIDATION_REJECTED', 'VALIDATION_REJECTED', 'VALIDATION_WARNING'],
      unchanged: true,
    };
    expect(await exercise()).toEqual(rejected);
    expect(await readForPoll(page, 'H1')).toEqual([[8]]);
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      await book.transaction({}, async (transaction) => {
        const [sheet] = transaction.getSheets();
        await sheet.range('H1').setValues([[6]]);
        await sheet.range('A2').setValues([[6]]);
      });
    });
    expect(await readForPoll(page, 'A2')).toEqual([[6]]);
    expect(await readForPoll(page, 'H1')).toEqual([[6]]);
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect(await readForPoll(page, 'A2')).toEqual([[7]]);
    expect(await readForPoll(page, 'H1')).toEqual([[8]]);
    await page.evaluate(() => window.opensheet.getWorkbook().redo());
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Referenced decimal validation retains cell references');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const saved = await download;
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles({
      name: 'referenced-validation-roundtrip.xlsx',
      mimeType: 'application/octet-stream',
      buffer: readFileSync((await saved.path())!),
    });
    await expect(review).toContainText(
      'Decimal validation with cell references imported as formulas',
    );
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Limits', exact: true })).toBeVisible();
    expect(await readForPoll(page, 'A2')).toEqual([[6]]);
    expect(await readForPoll(page, 'H1')).toEqual([[6]]);
    expect(await exercise()).toEqual(rejected);
  });
}

test('round-trips Calc custom validation through both XLSX workers', async ({ page }) => {
  const buffer = readFileSync(
    new URL(
      '../../benchmarks/xlsx-custom-validation-reader-2026-12-03/calc-saved.xlsx',
      import.meta.url,
    ),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await page
    .locator('#file')
    .setInputFiles({ name: 'custom.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(review).toContainText('Custom validation imported');
  await expect(review).toContainText('Some data validation rules are not imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Predicates', exact: true })).toBeVisible();
  const edits = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const write = (cell: string, value: string | number) =>
      sheet
        .range(cell)
        .setValues([[value]])
        .then(
          () => 'accepted',
          (error: { code: string }) => error.code,
        );
    return [
      await write('A3', -1),
      await write('A3', 8),
      await write('B3', 'changed'),
      await write('B4', 'allowed'),
      await write('C3', 'absolute'),
    ];
  });
  expect(edits).toEqual([
    'VALIDATION_REJECTED',
    'accepted',
    'VALIDATION_WARNING',
    'accepted',
    'accepted',
  ]);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Other XLSX editors may compare mixed types');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'custom-roundtrip.xlsx',
    mimeType: 'application/octet-stream',
    buffer: readFileSync((await converted.path())!),
  });
  await expect(review).toContainText('Custom validation imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Predicates', exact: true })).toBeVisible();
  const restored = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const entries = await sheet.getValidationRules();
    return {
      values: await sheet.range('A3:D3').getValues(),
      expressions: entries.map(({ rule }) => rule.kind === 'formula' && rule.expression),
    };
  });
  expect(restored).toEqual({
    values: [[8, 'warning', 'absolute', null]],
    expressions: ['A2>0', '$F2<10', '$F$2>=0', 'TRUE()'],
  });
});

test('round-trips Calc numeric and text conditional formatting through both XLSX workers', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL(
      '../../benchmarks/xlsx-conditional-text-reader-2026-12-03/calc-saved.xlsx',
      import.meta.url,
    ),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await page
    .locator('#file')
    .setInputFiles({ name: 'conditional.xlsx', mimeType: 'application/octet-stream', buffer });
  await expect(review).toContainText('Cell comparisons imported as numeric rules');
  await expect(review).toContainText('Text conditional formatting imported');
  await expect(review).toContainText('Some conditional formatting rules were omitted');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Formatting', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const initial = await sheet.getConditionalStyles('A2:B3');
    await sheet.range('A2:B2').setValues([['2', 'pre R&"D"XX tail']]);
    const removed = await sheet.getConditionalStyles('A2:B2');
    await sheet.range('D3').setValues([['now 😀']]);
    return { initial, removed, added: await sheet.getConditionalStyles('D3') };
  });
  const bold = { bold: true, color: '#123abc' };
  expect(result).toEqual({ initial: [bold, bold, {}, {}], removed: [{}, {}], added: [bold] });
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Text conditional formatting uses XLSX text functions');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'conditional-roundtrip.xlsx',
    mimeType: 'application/octet-stream',
    buffer: readFileSync((await converted.path())!),
  });
  await expect(review).toContainText('Guarded numeric conditional formatting imported from XLSX');
  await expect(review).toContainText('Text conditional formatting imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Formatting', exact: true })).toBeVisible();
  const reopened = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const entries = await sheet.getConditionalFormats();
    return {
      count: entries.length,
      styles: await sheet.getConditionalStyles('A3:D3'),
      value: await sheet.range('D3').getValues(),
    };
  });
  expect(reopened).toEqual({ count: 8, styles: [{}, {}, bold, bold], value: [['now 😀']] });
});

for (const reader of ['openpyxl', 'calc']) {
  test(`round-trips ${reader} scalar predicate rules through both XLSX workers`, async ({
    page,
  }, testInfo) => {
    const buffer = readFileSync(
      new URL(`../../benchmarks/xlsx-predicate-rules.${reader}.xlsx`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: 'typed-rules.xlsx', mimeType: 'application/octet-stream', buffer });
    await expect(review).toContainText('Custom validation imported');
    await expect(review).toContainText('Formula conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Typed rules', exact: true })).toBeVisible();
    const history = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const styles = () => sheet.getConditionalStyles('B1:B2');
      const initial = await styles();
      const invalid = await sheet
        .range('A2')
        .setValues([['7']])
        .then(
          () => 'accepted',
          (error: { code: string }) => error.code,
        );
      await sheet.range('B2').setValues([[7]]);
      const changed = await styles();
      await book.undo();
      const undone = await styles();
      await book.redo();
      return { initial, invalid, changed, undone };
    });
    expect(history).toEqual({
      initial: [{ bold: true }, { bold: true }],
      invalid: 'VALIDATION_REJECTED',
      changed: [{ bold: true }, {}],
      undone: [{ bold: true }, { bold: true }],
    });

    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Formula conditional formatting written to XLSX');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const path = testInfo.outputPath('typed-rules-roundtrip.xlsx');
    await (await download).saveAs(path);
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles(path);
    await expect(review).toContainText('Custom validation imported');
    await expect(review).toContainText('Formula conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Typed rules', exact: true })).toBeVisible();
    const restored = await page.evaluate(async () => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return {
        styles: await sheet.getConditionalStyles('B1:B2'),
        values: await sheet.range('A1:B2').getValues(),
        rules: (await sheet.getValidationRules()).map(
          ({ rule }) => rule.kind === 'formula' && rule.expression,
        ),
      };
    });
    expect(restored).toEqual({
      styles: [{ bold: true }, {}],
      values: [
        [5, '10'],
        [7, 7],
      ],
      rules: ['ISNUMBER(A1)', 'ISTEXT($D$1)'],
    });
  });
}

for (const reader of ['openpyxl', 'calc']) {
  test(`round-trips ${reader} XOR and IFNA formatting through both XLSX workers`, async ({
    page,
  }, testInfo) => {
    const fixture = readFileSync(
      new URL(`../../benchmarks/xlsx-logical-rules.${reader}.xlsx`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    await page
      .locator('#file')
      .setInputFiles({ name: 'logic.xlsx', mimeType: 'application/octet-stream', buffer: fixture });
    await expect(review).toContainText('Formula conditional formatting imported');
    await expect(review).toContainText('Some conditional formatting rules were omitted');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Logic rules', exact: true })).toBeVisible();
    const history = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const styles = async () => [
        await sheet.getConditionalStyles('C1:C2'),
        await sheet.getConditionalStyles('E1:E2'),
      ];
      const initial = await styles();
      await sheet.range('B1:D2').setValues([
        [9, 'parity', -3],
        ['text', 'parity', 3],
      ]);
      const edited = await styles();
      await book.undo();
      const undone = await styles();
      await book.redo();
      return { initial, edited, undone };
    });
    const initial = [
      [{ bold: true }, {}],
      [{ bold: true }, {}],
    ];
    const edited = [
      [{}, { bold: true }],
      [{}, { bold: true }],
    ];
    expect(history).toEqual({ initial, edited, undone: initial });
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Formula conditional formatting written to XLSX');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const path = testInfo.outputPath('logical-rules-roundtrip.xlsx');
    await (await download).saveAs(path);
    const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
    await page.locator('#file').setInputFiles(path);
    await expect(review).toContainText('Formula conditional formatting imported');
    await review.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Logic rules', exact: true })).toBeVisible();
    expect(
      await page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        return [
          await sheet.getConditionalStyles('C1:C2'),
          await sheet.getConditionalStyles('E1:E2'),
        ];
      }),
    ).toEqual(edited);
  });
}

test('round-trips formula conditional formatting after an edit to a relative dependency', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL(
      '../../benchmarks/xlsx-conditional-formula-reader-2026-12-03/source.xlsx',
      import.meta.url,
    ),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#file').setInputFiles({
    name: 'formula-conditional.xlsx',
    mimeType: 'application/octet-stream',
    buffer,
  });
  await expect(review).toContainText('Formula conditional formatting imported');
  await expect(review).toContainText('Some conditional formatting rules were omitted');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Formula styles', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const before = await sheet.getConditionalStyles('B2:B3');
    await sheet.range('A3').setValues([[4]]);
    return { before, after: await sheet.getConditionalStyles('B2:B3') };
  });
  const top = { bold: true, color: '#123abc' };
  expect(result).toEqual({ before: [top, { italic: true }], after: [top, top] });
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Formula conditional formatting written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'formula-conditional-roundtrip.xlsx',
    mimeType: 'application/octet-stream',
    buffer: readFileSync((await converted.path())!),
  });
  await expect(review).toContainText('Formula conditional formatting imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Formula styles', exact: true })).toBeVisible();
  const reopened = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const rules = await sheet.getConditionalFormats();
    return {
      ruleCount: rules.length,
      styles: await sheet.getConditionalStyles('B3:E3'),
      exponent: await sheet.getConditionalStyles('E4'),
    };
  });
  expect(reopened).toEqual({
    ruleCount: 5,
    styles: [top, {}, { italic: true }, {}],
    exponent: [{ bold: true }],
  });
});

test('reviews XLSX base-style and worksheet-protection losses before opening the workbook', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL('../../benchmarks/xlsx-base-style-reader-2026-12-03/source.xlsx', import.meta.url),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const current = await page.evaluate(() => window.opensheet.getWorkbook().id);
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  const upload = () =>
    page.locator('#file').setInputFiles({
      name: 'base-styles.xlsx',
      mimeType: 'application/octet-stream',
      buffer,
    });
  await upload();
  await expect(review).toContainText(
    'Base styles: A5: Some base cell style properties are not imported (2 occurrences',
  );
  await expect(review).toContainText(
    'Supported base cell style properties imported (4 occurrences',
  );
  await expect(review).toContainText(
    'Row and column styles, including their default number formats',
  );
  await expect(review).toContainText('Worksheet editing restrictions are not imported');
  await page.keyboard.press('Escape');
  await expect(review).toBeHidden();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(current);
  await upload();
  await expect(review).toContainText('Worksheet editing restrictions are not imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Base styles', exact: true })).toBeVisible();
  const imported = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet, plain] = book.getSheets();
    return {
      values: (await sheet.range('A1:A6').getValues()).flat(),
      formats: [
        (await book.getCell(sheet.id, 2, 0))?.numberFormat,
        (await book.getCell(plain.id, 0, 0))?.numberFormat,
      ],
      styles: await sheet.getConditionalStyles('A1:A4'),
      blank: await sheet.getConditionalStyles('B1'),
    };
  });
  expect(imported).toEqual({
    values: ['bold', 'wrapped', 1234.5, 'shaded', 'name', 'editable'],
    formats: ['#,##0.00', '0.00'],
    styles: [{ bold: true }, { align: 'center', wrap: true }, {}, { background: '#abcdef' }],
    blank: [{ italic: true }],
  });
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A3').setValues([[15]]);
  });
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Base styles', exact: true })).toBeVisible();
  expect(
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const cell = await book.getCell(sheet.id, 2, 0);
      return {
        value: await sheet.range('A3').getValues(),
        format: cell?.numberFormat,
        styles: await sheet.getConditionalStyles('A1:A2'),
      };
    }),
  ).toEqual({
    value: [[15]],
    format: '#,##0.00',
    styles: [{ bold: true }, { align: 'center', wrap: true }],
  });
});

test('round-trips base cell styles and number formats through both XLSX workers', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL('../../benchmarks/xlsx-direct-styles-reader-2026-12-03/source.xlsx', import.meta.url),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#file').setInputFiles({
    name: 'direct-styles.xlsx',
    mimeType: 'application/octet-stream',
    buffer,
  });
  await expect(review).toContainText('Supported base cell style properties imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Direct styles', exact: true })).toBeVisible();
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1').setValues([[128]]);
  });
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Supported base cell styles written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'direct-styles-roundtrip.xlsx',
    mimeType: 'application/octet-stream',
    buffer: readFileSync((await converted.path())!),
  });
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Direct styles', exact: true })).toBeVisible();
  const restored = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    return {
      values: await sheet.range('A1:B2').getValues(),
      styles: await sheet.getConditionalStyles('A1:B2'),
      numberFormat: (await book.getCell(sheet.id, 0, 0))?.numberFormat,
    };
  });
  const style = {
    bold: true,
    italic: true,
    underline: true,
    color: '#1a2b3c',
    background: '#abcdef',
    fontSize: 20,
    align: 'left',
    wrap: true,
  };
  expect(restored).toEqual({
    values: [
      [128, 46],
      [null, null],
    ],
    styles: [style, style, {}, { italic: true }],
    numberFormat: '0.00',
  });
});

test('renders and round-trips supported XLSX outlines after compatibility review', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL('../../benchmarks/xlsx-uniform-border-reader-2026-12-03/source.xlsx', import.meta.url),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  const upload = (bytes: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'outlines.xlsx',
      mimeType: 'application/octet-stream',
      buffer: bytes,
    });
  await upload(buffer);
  await expect(review).toContainText(
    'Automatic or non-opaque thin borders use the OpenSheet outline color',
  );
  await expect(review).toContainText('Some base cell style properties are not imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Border profiles', exact: true })).toBeVisible();
  const moveSelection = () =>
    page.evaluate(() => {
      const app = window.opensheet;
      const [sheet] = app.getWorkbook().getSheets();
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A3').bounds });
    });
  await moveSelection();
  const outlinePixel = () =>
    page
      .locator('.os-canvas')
      .evaluate((element) =>
        Array.from(
          (element as HTMLCanvasElement)
            .getContext('2d')!
            .getImageData(
              Math.round(58 * devicePixelRatio),
              Math.round(30 * devicePixelRatio),
              1,
              1,
            ).data,
        ).slice(0, 3),
      );
  await expect.poll(outlinePixel).toEqual([140, 160, 152]);
  const coloredOutline = () =>
    page.locator('.os-canvas').evaluate((element) => {
      const canvas = element as HTMLCanvasElement;
      const ctx = canvas.getContext('2d')!;
      const y = Math.round(30 * devicePixelRatio);
      const height = Math.round(30 * devicePixelRatio);
      const pixels = ctx.getImageData(0, y, canvas.width, height).data;
      const colored = (x: number, row: number) => {
        const offset = (row * canvas.width + x) * 4;
        return pixels[offset] === 34 && pixels[offset + 1] === 34 && pixels[offset + 2] === 34;
      };
      const top = Array.from({ length: canvas.width }, (_, x) => x).filter((x) => colored(x, 0));
      if (top.length < 20) return false;
      const left = top[0],
        right = top[top.length - 1];
      const middle = Math.round(8 * devicePixelRatio);
      const center = Math.floor((left + right) / 2);
      return colored(left, middle) && colored(right, middle) && colored(center, height - 1);
    });
  await expect.poll(coloredOutline).toBe(true);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Supported base cell styles written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload(readFileSync((await converted.path())!));
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Border profiles', exact: true })).toBeVisible();
  await moveSelection();
  await expect.poll(outlinePixel).toEqual([140, 160, 152]);
  await expect.poll(coloredOutline).toBe(true);
  const restored = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    return {
      borders: (await sheet.getConditionalStyles('A1:H1')).map((style) => style.border === true),
      borderColor: (await sheet.getConditionalStyles('B1'))[0].borderColor,
      blank: (await sheet.getConditionalStyles('B2'))[0].border,
      numberFormat: (await book.getCell(sheet.id, 0, 0))?.numberFormat,
    };
  });
  expect(restored).toEqual({
    borders: [true, true, true, false, false, false, false, false],
    borderColor: '#222222',
    blank: true,
    numberFormat: '0.00',
  });
});

test('keeps theme and tinted cell colors after exporting fixed RGB and reopening', async ({
  page,
}) => {
  const buffer = readFileSync(
    new URL('../../benchmarks/xlsx-theme-colors-reader-2026-12-03/source.xlsx', import.meta.url),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  const upload = (bytes: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'theme-colors.xlsx',
      mimeType: 'application/octet-stream',
      buffer: bytes,
    });
  await upload(buffer);
  await expect(review).toContainText(
    'Theme, indexed, and tinted cell colors were stored as fixed RGB',
  );
  await expect(review).toContainText(
    'Theme, indexed, and tinted conditional-format colors were stored as fixed RGB',
  );
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Theme colors', exact: true })).toBeVisible();
  const moveSelection = () =>
    page.evaluate(() => {
      const app = window.opensheet;
      const [sheet] = app.getWorkbook().getSheets();
      app.selection.set({ sheetId: sheet.id, ...sheet.range('D4').bounds });
    });
  await moveSelection();
  const pixels = () =>
    page.locator('.os-canvas').evaluate((element) => {
      const ctx = (element as HTMLCanvasElement).getContext('2d')!;
      return Array.from(
        ctx.getImageData(Math.round(58 * devicePixelRatio), Math.round(39 * devicePixelRatio), 1, 1)
          .data,
      ).slice(0, 3);
    });
  await expect.poll(pixels).toEqual([160, 160, 160]);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Supported base cell styles written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload(readFileSync((await converted.path())!));
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Theme colors', exact: true })).toBeVisible();
  await moveSelection();
  await expect.poll(pixels).toEqual([160, 160, 160]);
  const restored = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    return {
      styles: await sheet.getConditionalStyles('A1:B1'),
      fmt: (await book.getCell(sheet.id, 0, 0))?.numberFormat,
    };
  });
  expect(restored).toEqual({
    styles: [
      { bold: true, color: '#24a0d1', background: '#a0a0a0' },
      { italic: true, color: '#a12470', background: '#a0a0a0' },
    ],
    fmt: '0.00',
  });
});

test('keeps custom indexed colors in cell styles and conditional formatting after XLSX reimport', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const bytes = readFileSync(
    new URL('../../benchmarks/xlsx-indexed-colors-reader-2026-12-03/custom.xlsx', import.meta.url),
  );
  const upload = (buffer: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'palette.xlsx',
      mimeType: 'application/octet-stream',
      buffer,
    });
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await upload(bytes);
  await expect(review).toContainText(
    'Theme, indexed, and tinted cell colors were stored as fixed RGB',
  );
  await expect(review).toContainText(
    'Theme, indexed, and tinted conditional-format colors were stored as fixed RGB',
  );
  await expect(review).not.toContainText('thin borders use the OpenSheet outline color');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  const sheetTab = page.getByRole('tab', { name: 'Palette', exact: true });
  await expect(sheetTab).toBeVisible();
  const readStyles = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      return {
        styles: await sheet.getConditionalStyles('A1:B2'),
        format: (await book.getCell(sheet.id, 0, 0))?.numberFormat,
      };
    });
  const expected = {
    styles: [
      { bold: true, color: '#123456', background: '#8899aa' },
      { italic: true, color: '#8899aa', background: '#123456' },
      { border: true },
      {},
    ],
    format: '0.00',
  };
  await expect.poll(readStyles).toEqual(expected);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Supported base cell styles written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload(readFileSync((await converted.path())!));
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(sheetTab).toBeVisible();
  await expect.poll(readStyles).toEqual(expected);
});

test('round-trips flattened named cell styles and direct overrides', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const upload = (buffer: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'named-styles.xlsx',
      mimeType: 'application/octet-stream',
      buffer,
    });
  await upload(
    readFileSync(
      new URL('../../benchmarks/xlsx-named-styles-reader-2026-12-03/source.xlsx', import.meta.url),
    ),
  );
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText(
    'Named cell styles were imported as individual cell formatting',
  );
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  const sheetTab = page.getByRole('tab', { name: 'Named styles', exact: true });
  await expect(sheetTab).toBeVisible();
  const styles = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      return {
        styles: await sheet.getConditionalStyles('A1:A2'),
        formats: await Promise.all(
          [0, 1].map(async (row) => (await book.getCell(sheet.id, row, 0))?.numberFormat),
        ),
      };
    });
  const expected = {
    styles: [
      {
        bold: true,
        color: '#123456',
        background: '#ddeeff',
        border: true,
        align: 'right',
        wrap: true,
      },
      {
        italic: true,
        color: '#654321',
        background: '#ddeeff',
        border: true,
        align: 'right',
        wrap: true,
      },
    ],
    formats: ['0.00', '0.0%'],
  };
  await expect.poll(styles).toEqual(expected);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Supported base cell styles written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload(readFileSync((await converted.path())!));
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await page.reload();
  await expect(sheetTab).toBeVisible();
  await expect.poll(styles).toEqual(expected);
});

test('reports table and sort losses and restores the worksheet filter before XLSX conversion', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const upload = (buffer: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'structures.xlsx',
      mimeType: 'application/octet-stream',
      buffer,
    });
  const source = readFileSync(
    new URL(
      '../../benchmarks/xlsx-workbook-structures-reader-2026-12-03/source.xlsx',
      import.meta.url,
    ),
  );
  const workbookId = () => page.evaluate(() => window.opensheet.getWorkbook().id);
  const previous = await workbookId();
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await upload(source);
  const tableMessage = 'Structured table definitions in the XLSX package are not imported';
  const filterMessage =
    'Worksheet filter imported. Matching uses typed cell values, and hidden rows stay hidden when the filter is cleared';
  const sortMessage = 'Worksheet sort settings are not imported';
  await expect(review).toContainText(tableMessage);
  await expect(review).toContainText(filterMessage);
  await expect(review).toContainText(sortMessage);
  await expect(review).toContainText(`Region & Month: B3: ${filterMessage}`);
  await expect(review).toContainText(`Region & Month: B3: ${sortMessage}`);
  expect(await workbookId()).toBe(previous);
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  const sheetTab = page.getByRole('tab', { name: 'Region & Month', exact: true });
  await expect(sheetTab).toBeVisible();
  const values = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [orders, regions, plain] = book.getSheets();
      return Promise.all([
        orders.range('B2:B4').getValues(),
        regions.range('B4:D6').getValues(),
        plain.range('A1:A2').getValues(),
      ]);
    });
  const expected = [
    [[42], [25], [10]],
    [
      ['North', 'Jan', 30],
      ['South', 'Jan', 20],
      ['North', 'Feb', 10],
    ],
    [['Unfiltered'], [9]],
  ];
  await expect.poll(values).toEqual(expected);
  await page.reload();
  await expect(sheetTab).toBeVisible();
  await expect.poll(values).toEqual(expected);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText(tableMessage);
  await expect(review).toContainText(filterMessage);
  await expect(review).toContainText(sortMessage);
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const imported = await workbookId();
  await upload(readFileSync((await converted.path())!));
  await expect(review).not.toContainText('Rich text flattened to plain text');
  await expect(review).toContainText(filterMessage);
  for (const message of [tableMessage, sortMessage])
    await expect(review).not.toContainText(message);
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, imported);
  await expect.poll(values).toEqual(expected);
});

test('round-trips XLSX filter conditions and retains the stored hidden rows', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const upload = (buffer: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'worksheet-filter.xlsx',
      mimeType: 'application/octet-stream',
      buffer,
    });
  await upload(
    readFileSync(
      new URL(
        '../../benchmarks/xlsx-worksheet-filter-reader-2026-12-03/source.xlsx',
        import.meta.url,
      ),
    ),
  );
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Orders: B3: Worksheet filter imported');
  await expect(review).toContainText('Options: A1: Worksheet filter imported');
  await expect(review).toContainText(
    'Mixed: A1: Worksheet filter range and criteria are not imported',
  );
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Options', exact: true })).toBeVisible();
  const read = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      const [orders, options] = book.getSheets();
      const sheet = book.sheetData(orders.id);
      return {
        orders: book.filteredRows(orders.id),
        options: book.filteredRows(options.id),
        manuallyHidden: sheet.rows[sheet.rowOrder[3]]?.hidden,
      };
    });
  await expect.poll(read).toEqual({ orders: [4, 5], options: [2], manuallyHidden: true });
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('C6')
      .setValues([[12]]);
  });
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Options', exact: true })).toBeVisible();
  await expect.poll(read).toEqual({ orders: [4], options: [2], manuallyHidden: true });
  await page.evaluate(async () => {
    await window.opensheet.getWorkbook().getSheets()[0].setFilter(null);
  });
  await expect.poll(read).toEqual({ orders: [], options: [2], manuallyHidden: true });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect.poll(read).toEqual({ orders: [4], options: [2], manuallyHidden: true });
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet filter written with hidden row flags');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const converted = await download;
  const prior = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload(readFileSync((await converted.path())!));
  await expect(review).toContainText('Orders: B3: Worksheet filter imported');
  await expect(review).toContainText('Options: A1: Worksheet filter imported');
  await expect(review).not.toContainText(
    'Mixed: A1: Worksheet filter range and criteria are not imported',
  );
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, prior);
  await expect.poll(read).toEqual({ orders: [4], options: [2], manuallyHidden: true });
  const savedVisibility = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const [orders] = book.getSheets();
    const sheet = book.sheetData(orders.id);
    return [3, 4, 5, 7].map((index) => sheet.rows[sheet.rowOrder[index]]?.hidden === true);
  });
  expect(savedVisibility).toEqual([true, true, false, false]);
});

test('paints and round-trips explicit vertical alignment through the XLSX Workers', async ({
  page,
}) => {
  await page.addInitScript(() => {
    const baselines = new Map<string, number>();
    Object.defineProperty(window, 'cellBaselines', { value: baselines });
    const fill = CanvasRenderingContext2D.prototype.fillText;
    CanvasRenderingContext2D.prototype.fillText = function (...args: Parameters<typeof fill>) {
      if (
        this.canvas.classList.contains('os-canvas') &&
        ['12.50', 'One', 'Two', 'Low'].includes(args[0])
      )
        baselines.set(args[0], args[2]);
      return Reflect.apply(fill, this, args);
    };
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const upload = (buffer: Buffer) =>
    page.locator('#file').setInputFiles({
      name: 'vertical-alignment.xlsx',
      mimeType: 'application/octet-stream',
      buffer,
    });
  await upload(
    readFileSync(
      new URL(
        '../../benchmarks/xlsx-vertical-alignment-reader-2026-12-03/source.xlsx',
        import.meta.url,
      ),
    ),
  );
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText(
    'Vertical: D1: Some base cell style properties are not imported',
  );
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  const sheetTab = page.getByRole('tab', { name: 'Vertical', exact: true });
  await expect(sheetTab).toBeVisible();
  const compareCanvasRows = () =>
    page.evaluate(() => {
      const { cellBaselines } = window as Window & { cellBaselines?: Map<string, number> };
      const top = cellBaselines?.get('12.50');
      const one = cellBaselines?.get('One');
      const two = cellBaselines?.get('Two');
      const low = cellBaselines?.get('Low');
      return top !== undefined && one !== undefined && two !== undefined && low !== undefined
        ? [one > top, two > one, low - top > 30, Math.abs(low - top) < 1]
        : null;
    });
  await expect.poll(compareCanvasRows).toEqual([true, true, true, false]);
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('C1').bounds });
  });
  const top = page.getByRole('button', { name: 'Align top', exact: true });
  if (!(await top.isVisible()))
    await page.getByRole('button', { name: 'More tools', exact: true }).click();
  await top.click();
  await expect.poll(compareCanvasRows).toEqual([true, true, false, true]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect.poll(compareCanvasRows).toEqual([true, true, true, false]);
  await page.evaluate(() => window.opensheet.getWorkbook().redo());
  await page.reload();
  await expect(sheetTab).toBeVisible();
  await expect.poll(compareCanvasRows).toEqual([true, true, false, true]);
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Supported base cell styles written to XLSX');
  const download = page.waitForEvent('download');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const file = await download;
  const before = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await upload(readFileSync((await file.path())!));
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, before);
  await expect(review).toContainText('Supported base cell style properties imported');
  await expect(review).not.toContainText('Rich text flattened to plain text');
  await expect(review).not.toContainText('Some base cell style properties are not imported');
  await expect(review.getByRole('button', { name: 'Import converted workbook' })).toHaveCount(0);
  await expect.poll(compareCanvasRows).toEqual([true, true, false, true]);
});
