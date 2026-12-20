import { expect, test } from '@playwright/test';
import { createWorkbookFile, LIMITS } from '@opensheetjs/core';
import { workbookTool } from './workbook-tools.js';

test('workbook Find replaces visible text across sheets at one revision after validation review', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const file = createWorkbookFile({
    sheets: [
      { name: 'Source', rows: 65, columns: 1 },
      { name: 'Report', rows: 65, columns: 2 },
      { name: 'Archive', rows: 2, columns: 1 },
      { name: 'Internal', rows: 2, columns: 1 },
    ],
  });
  const seed = await page.evaluate(async (file) => {
    const app = window.opensheet;
    await app.loadJSON(file);
    const book = app.getWorkbook();
    await book.transaction({}, async (tx) => {
      const [source, report, archive, internal] = tx.getSheets();
      await source.range('A1').setValues([['old']]);
      await source.range('A65').setValues([['old']]);
      await source.setRowHidden(64, true);
      await report.range('A1:A3').setValues([['Label'], ['old'], ['old']]);
      await report
        .range('B2:B3')
        .setFormulas([['IF(Source!A1="old",1,0)'], ['IF(Source!A1="old",0,1)']]);
      await report.setFilter({
        mode: 'all',
        headerRows: 1,
        range: report.range('A1:B3').bounds,
        criteria: [{ column: 1, operator: 'eq', value: 1 }],
      });
      await report.setValidationRules([
        {
          id: 'report-label',
          range: report.range('A2').bounds,
          rule: { kind: 'list', policy: 'warn', values: ['old'], allowBlank: false },
        },
      ]);
      await archive.range('A1').setValues([['old']]);
      await archive.setHidden(true);
      await internal.range('A1').setValues([['old']]);
      await internal.setHidden('veryHidden');
    });
    const [source, report] = book.getSheets();
    const changes: string[][] = [];
    book.onCommit((commit) => changes.push(commit.changedRanges.map(({ sheetId }) => sheetId)));
    Object.assign(window, { workbookReplaceChanges: changes });
    return { revision: book.revision, source: source.id, report: report.id };
  }, JSON.stringify(file));
  await page.getByRole('button', { name: 'Search workbook', exact: true }).click();
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  await find.fill('old');
  await find.press('Enter');
  await expect(page.locator('#notice')).toHaveText('2 matching cells');
  await workbookTool(page, 'replace');

  const form = page.getByRole('dialog', { name: 'Replace text' });
  const status = form.getByRole('alert');
  const preview = form.getByRole('button', { name: 'Preview', exact: true });
  const replace = form.getByRole('button', { name: 'Replace in visible worksheets' });
  const includeHidden = form.getByRole('checkbox', { name: 'Include hidden cells' });
  await expect(form.getByLabel('Find text')).toHaveValue('old');
  await form.getByLabel('Replace with').fill('new');
  await preview.click();
  await expect(status).toHaveText('2 cells will change.');
  await includeHidden.check();
  await preview.click();
  await expect(status).toHaveText('4 cells will change.');
  await includeHidden.uncheck();
  await preview.click();
  await expect(status).toHaveText('2 cells will change.');

  const review = page.getByRole('dialog', { name: 'Review validation warnings' });
  await replace.click();
  await expect(review).toContainText('Report!A2 · report-label');
  await review.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(status).toHaveText('Replacement cancelled.');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(seed.revision);
  await replace.click();
  await review.getByRole('button', { name: 'Save anyway' }).click();
  await expect(form).toBeHidden();
  await expect(page.locator('#notice')).toHaveText('Text replaced');

  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const read = async () => {
      const current = app.getWorkbook();
      const [source, report, archive, internal] = current.getSheets();
      return {
        source: [await source.range('A1').getValues(), await source.range('A65').getValues()],
        report: await report.range('A2:B3').getValues(),
        archive: await archive.range('A1').getValues(),
        internal: await internal.range('A1').getValues(),
      };
    };
    const revision = book.revision;
    const changes = structuredClone(
      (window as Window & { workbookReplaceChanges?: string[][] }).workbookReplaceChanges,
    );
    const replaced = await read();
    const undo = await book.undo();
    const undone = await read();
    const redo = await book.redo();
    await app.open(book.id);
    return { revision, changes, replaced, undo, undone, redo, reopened: await read() };
  });
  const original = {
    source: [[['old']], [['old']]],
    report: [
      ['old', 1],
      ['old', 0],
    ],
    archive: [['old']],
    internal: [['old']],
  };
  const replaced = {
    ...original,
    source: [[['new']], [['old']]],
    report: [
      ['new', 0],
      ['old', 1],
    ],
  };
  expect(history).toEqual({
    revision: seed.revision + 1,
    changes: [[seed.source, seed.report]],
    replaced,
    undo: true,
    undone: original,
    redo: true,
    reopened: replaced,
  });
});

test('a replacement overflow on a later worksheet rolls back earlier staged edits', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const file = createWorkbookFile({
    sheets: [{ name: 'First', rows: 70 }, { name: 'Last' }],
  });
  const result = await page.evaluate(
    async ({ file, limit }) => {
      const app = window.opensheet;
      await app.loadJSON(file);
      let book = app.getWorkbook();
      const [first, last] = book.getSheets();
      await first.range('A1').setValues([['x']]);
      await first.range('A65').setValues([['x']]);
      const tooLong = 'x'.repeat(limit);
      await last.range('A1').setValues([[tooLong]]);
      await last.range('A2').setValues([['redo sentinel']]);
      await book.undo();
      const revision = book.revision;
      const bytes = (await book.storageStats()).bytes;
      const options = { scope: 'visibleWorksheets' as const };
      const failure = (error: { code: string }) => error.code;
      const preview = await book
        .previewReplaceText(first.id, 'x', 'xx', options)
        .then(() => null, failure);
      const write = await book
        .replaceText(first.id, 'x', 'xx', undefined, options)
        .then(() => null, failure);
      const noOp = await book.replaceText(first.id, 'missing', 'new', undefined, options);
      await app.open(book.id);
      book = app.getWorkbook();
      const [reopened, later] = book.getSheets();
      const recovered = {
        revision: book.revision,
        bytes: (await book.storageStats()).bytes,
        early: [await reopened.range('A1').getValues(), await reopened.range('A65').getValues()],
        lateUnchanged: (await later.range('A1').getValues())[0][0] === tooLong,
      };
      const redo = await book.redo();
      return {
        revision,
        bytes,
        preview,
        write,
        noOp: noOp === undefined,
        recovered,
        redo,
        sentinel: await later.range('A2').getValues(),
      };
    },
    { file: JSON.stringify(file), limit: LIMITS.text },
  );
  expect(result.preview).toBe('LIMIT_EXCEEDED');
  expect(result.write).toBe('LIMIT_EXCEEDED');
  expect(result.noOp).toBe(true);
  expect(result.recovered).toEqual({
    revision: result.revision,
    bytes: result.bytes,
    early: [[['x']], [['x']]],
    lateUnchanged: true,
  });
  expect(result.redo).toBe(true);
  expect(result.sentinel).toEqual([['redo sentinel']]);
});
