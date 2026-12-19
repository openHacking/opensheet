import { workbookTool } from './workbook-tools.js';
import { expect, test, type Page } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1:A2')
      .setValues([['Alpha'], ['alpha']]);
  });
});

test('composition confirmation and cancellation stay inside the replacement field', async ({
  page,
}) => {
  await workbookTool(page, 'replace');
  const dialog = page.getByRole('dialog', { name: 'Replace text' });
  const query = dialog.getByLabel('Find text');
  const replacement = dialog.getByLabel('Replace with');
  const preview = dialog.getByRole('button', { name: 'Preview' });
  const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);

  await query.fill('Alpha');
  await replacement.fill('预');
  await preview.click();
  await expect(dialog.getByRole('alert')).toHaveText('1 cell will change.');
  await replacement.focus();
  await replacement.dispatchEvent('compositionstart');
  await replacement.press('Enter');
  await expect(dialog).toBeVisible();
  await expect(replacement).toBeFocused();
  await preview.evaluate((button: HTMLButtonElement) => button.click());
  await expect(dialog.getByRole('alert')).toBeEmpty();
  await replacement.press('Escape');
  await expect(dialog).toBeVisible();
  await expect(replacement).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);

  await replacement.fill('预算');
  await replacement.dispatchEvent('keydown', { key: 'Enter', isComposing: true });
  await replacement.dispatchEvent('compositionend', { data: '预算' });
  await replacement.evaluate((input: HTMLInputElement) => input.form!.requestSubmit());
  await expect(dialog.getByRole('alert')).toBeEmpty();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  await replacement.dispatchEvent('keyup', { key: 'Enter' });
  await replacement.press('Enter');
  await expect(dialog).toBeHidden();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision + 1);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([['预算'], ['alpha']]);

  await workbookTool(page, 'replace');
  // Switching fields clears an interrupted composition with no end event.
  await query.dispatchEvent('compositionstart');
  await replacement.focus();
  await replacement.press('Escape');
  await expect(dialog).toBeHidden();
});

test('cancel and validation preserve data, then one replacement is undoable and persistent', async ({
  page,
}) => {
  await workbookTool(page, 'replace');
  await page.getByRole('button', { name: 'Replace all' }).click();
  await expect(page.getByLabel('Find text')).toBeFocused();
  await page.getByLabel('Find text').fill('Alpha');
  await page.getByLabel('Replace with').fill('Omega');
  await page.locator('#dialog-close').click();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([['Alpha'], ['alpha']]);
  await workbookTool(page, 'replace');
  await page.getByLabel('Find text').fill('Alpha');
  await page.getByLabel('Replace with').fill('Omega');
  await page.getByRole('button', { name: 'Replace all' }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  const values = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    const replaced = await sheet.range('A1:A2').getValues();
    await book.undo();
    const undone = await sheet.range('A1:A2').getValues();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    return { replaced, undone, reopened: await book.getSheets()[0].range('A1:A2').getValues() };
  });
  expect(values).toEqual({
    replaced: [['Omega'], ['alpha']],
    undone: [['Alpha'], ['alpha']],
    reopened: [['Omega'], ['alpha']],
  });
});

test('keyboard users can identify, navigate and dismiss the dialog', async ({ page }) => {
  const actions = page.getByRole('button', { name: 'Replace literal text' });
  await actions.focus();
  await actions.press('Enter');
  await expect(page.getByRole('dialog', { name: 'Replace text' })).toBeVisible();
  await expect(page.getByLabel('Find text')).toBeFocused();
  await page.keyboard.press('Shift+Tab');
  await expect(page.getByRole('button', { name: 'Close dialog' })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByLabel('Find text')).toBeFocused();
  await page.getByLabel('Find text').fill('Alpha');
  await page.keyboard.press('Tab');
  await expect(page.getByLabel('Replace with')).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('checkbox', { name: /^Within selection/ })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('checkbox', { name: 'Match whole cell' })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('checkbox', { name: 'Match case' })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('checkbox', { name: 'Include hidden cells' })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('button', { name: 'Preview', exact: true })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('button', { name: 'Replace all' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.getByRole('dialog', { name: 'Replace text' })).not.toBeVisible();
  await expect(actions).toBeFocused();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([['Alpha'], ['alpha']]);
});

test('Replace follows the whole-cell setting captured by Find', async ({ page }) => {
  const before = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A5').setValues([['Alpha'], ['Alpha beta'], ['alpha'], [null], [17]]);
    await sheet.range('A4').setFormulas([['"Alpha"']]);
    await sheet.range('A1').setNote('Keep this note');
    await sheet.range('A65:A66').setValues([['Alpha'], ['Alpha']]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:A65').bounds });
    return book.revision;
  });
  await page.getByRole('button', { name: 'Find within selection' }).click();
  await page.getByRole('button', { name: 'Match whole cell' }).click();
  await page.getByRole('button', { name: 'Match case' }).click();
  await page.getByRole('textbox', { name: 'Find in sheet' }).fill('Alpha');
  await workbookTool(page, 'replace');

  const dialog = page.getByRole('dialog', { name: 'Replace text' });
  const wholeCell = dialog.getByRole('checkbox', { name: 'Match whole cell' });
  const status = dialog.getByRole('alert');
  const preview = dialog.getByRole('button', { name: 'Preview', exact: true });
  await expect(dialog.getByRole('checkbox', { name: 'Within selection (A1:A65)' })).toBeChecked();
  await expect(wholeCell).toBeChecked();
  await expect(dialog.getByLabel('Find text')).toHaveValue('Alpha');
  await dialog.getByLabel('Replace with').fill('$&');
  await preview.click();
  await expect(status).toHaveText('2 cells will change.');
  await wholeCell.uncheck();
  await expect(status).toBeEmpty();
  await preview.click();
  await expect(status).toHaveText('3 cells will change.');
  await wholeCell.check();
  await expect(status).toBeEmpty();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before);
  await dialog.getByRole('button', { name: 'Replace in selection' }).click();
  await expect(dialog).toBeHidden();

  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const state = async () => {
      const [sheet] = book.getSheets();
      return {
        values: await sheet.range('A1:A5').getValues(),
        far: await sheet.range('A65:A66').getValues(),
        formula: await sheet.range('A4').getFormulas(),
        note: await sheet.range('A1').getNotes(),
      };
    };
    const revision = book.revision;
    const committed = await state();
    const undo = await book.undo();
    const original = await state();
    const redo = await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    return { revision, committed, undo, original, redo, reopened: await state() };
  });
  const original = {
    values: [['Alpha'], ['Alpha beta'], ['alpha'], ['Alpha'], [17]],
    far: [['Alpha'], ['Alpha']],
    formula: [['"Alpha"']],
    note: [['Keep this note']],
  };
  const committed = {
    ...original,
    values: [['$&'], ...original.values.slice(1)],
    far: [['$&'], ['Alpha']],
  };
  expect(history).toEqual({
    revision: before + 1,
    committed,
    undo: true,
    original,
    redo: true,
    reopened: committed,
  });
});

test('Replace inherits Find case matching and previews only cells that actually change', async ({
  page,
}) => {
  const initial = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A4').setValues([['Alpha alpha'], ['alpha'], ['alpha beta'], [null]]);
    await sheet.range('A4').setFormulas([['"Alpha"']]);
    await sheet.range('A65:A66').setValues([['ALPHA'], ['ALPHA']]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:A65').bounds });
    return book.revision;
  });
  await page.getByRole('button', { name: 'Find within selection' }).click();
  await page.getByRole('textbox', { name: 'Find in sheet' }).fill('alpha');
  await workbookTool(page, 'replace');
  const dialog = page.getByRole('dialog', { name: 'Replace text' });
  const matchCase = dialog.getByRole('checkbox', { name: 'Match case' });
  const preview = dialog.getByRole('button', { name: 'Preview', exact: true });
  const status = dialog.getByRole('alert');
  await expect(matchCase).not.toBeChecked();
  await expect(dialog.getByLabel('Find text')).toHaveValue('alpha');
  await dialog.getByLabel('Replace with').fill('alpha');
  await preview.click();
  await expect(status).toHaveText('2 cells will change.');
  await matchCase.check();
  await expect(status).toBeEmpty();
  await preview.click();
  await expect(status).toHaveText('No text would change.');
  await matchCase.uncheck();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(initial);
  await dialog.getByRole('button', { name: 'Replace in selection' }).click();
  await expect(dialog).toBeHidden();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const revision = book.revision;
    const state = async () => {
      const [sheet] = book.getSheets();
      return {
        first: await sheet.range('A1:A4').getValues(),
        last: await sheet.range('A65:A66').getValues(),
      };
    };
    const replaced = await state();
    const undo = await book.undo();
    const restored = await state();
    const redo = await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    return { revision, replaced, undo, restored, redo, reopened: await state() };
  });
  const restored = {
    first: [['Alpha alpha'], ['alpha'], ['alpha beta'], ['Alpha']],
    last: [['ALPHA'], ['ALPHA']],
  };
  const replaced = {
    first: [['alpha alpha'], ...restored.first.slice(1)],
    last: [['alpha'], ['ALPHA']],
  };
  expect(result).toEqual({
    revision: initial + 1,
    replaced,
    undo: true,
    restored,
    redo: true,
    reopened: replaced,
  });
});

test('stale revision and read-only mode cannot replace text', async ({ page }) => {
  await workbookTool(page, 'replace');
  await page.getByLabel('Find text').fill('Alpha');
  await page.getByLabel('Replace with').fill('Omega');
  const revision = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A2')
      .setValues([['new edit']]);
    return book.revision;
  });
  await page.getByRole('button', { name: 'Replace all' }).click();
  await expect(page.getByRole('alert')).toHaveText(
    'Workbook changed. Close this dialog and try again.',
  );
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([['Alpha'], ['new edit']]);
  await page.locator('#dialog-close').click();
  await page.getByLabel('Read only', { exact: true }).check();
  await workbookTool(page, 'replace');
  await expect(page.getByRole('button', { name: 'Replace all' })).toBeDisabled();
  await expect(page.getByRole('alert')).toHaveText('Read only. Replacement is disabled.');
});

test('replacement metacharacters remain literal text', async ({ page }) => {
  await workbookTool(page, 'replace');
  await page.getByLabel('Find text').fill('Alpha');
  await page.getByLabel('Replace with').fill('$&');
  await page.getByRole('button', { name: 'Replace all' }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([['$&'], ['alpha']]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A2').getValues(),
    ),
  ).toEqual([['Alpha'], ['alpha']]);
});

async function setupValidatedReplacement(page: Page, hard = false) {
  return page.evaluate(async (hard) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A3').setValues([['Alpha'], ['Alpha'], ['Alpha']]);
    await sheet.setValidationRules([
      {
        id: 'review-name',
        range: sheet.range('A1').bounds,
        rule: { kind: 'list', values: ['Alpha'], allowBlank: false, policy: 'warn' },
      },
      ...(hard
        ? [
            {
              id: 'locked-name',
              range: sheet.range('A2').bounds,
              rule: {
                kind: 'list' as const,
                values: ['Alpha'],
                allowBlank: false,
                policy: 'reject' as const,
              },
            },
          ]
        : []),
    ]);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:A2').bounds });
    return { sheet: sheet.name, revision: book.revision };
  }, hard);
}

async function openValidatedReplacement(page: Page) {
  await workbookTool(page, 'replace');
  const form = page.getByRole('dialog', { name: 'Replace text' });
  const query = form.getByLabel('Find text');
  const replacement = form.getByLabel('Replace with');
  const scope = form.getByRole('checkbox', { name: 'Within selection (A1:A2)' });
  await query.fill('Alpha');
  await replacement.fill('Beta');
  await scope.check();
  return {
    form,
    query,
    replacement,
    scope,
    submit: form.getByRole('button', { name: 'Replace in selection' }),
    review: page.getByRole('dialog', { name: 'Review validation warnings' }),
  };
}

function readValidatedReplacement(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return { revision: book.revision, cells: await book.getSheets()[0].range('A1:A3').getValues() };
  });
}

test('scoped replacement reuses the reviewed query and keeps history atomic', async ({ page }) => {
  const { sheet, revision } = await setupValidatedReplacement(page);
  const { form, query, replacement, scope, submit, review } = await openValidatedReplacement(page);
  const unchanged = { revision, cells: [['Alpha'], ['Alpha'], ['Alpha']] };
  await form.getByRole('button', { name: 'Preview' }).click();
  await expect(form.getByRole('alert')).toHaveText('2 cells will change.');
  await submit.click();
  await expect(review).toContainText(`${sheet}!A1 · review-name`);
  expect(await readValidatedReplacement(page)).toEqual(unchanged);
  await review.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(form.getByRole('alert')).toHaveText('Replacement cancelled.');
  await expect(query).toHaveValue('Alpha');
  await expect(replacement).toHaveValue('Beta');
  await expect(scope).toBeChecked();
  expect(await readValidatedReplacement(page)).toEqual(unchanged);
  await submit.click();
  await expect(review).toBeVisible();
  await replacement.evaluate((input: HTMLInputElement) => {
    input.value = 'Changed after review';
    input.form!.requestSubmit();
  });
  await scope.evaluate((input: HTMLInputElement) => {
    input.checked = false;
  });
  await review.getByRole('button', { name: 'Save anyway' }).click();
  await expect(form).toBeHidden();
  await expect(page.locator('#notice')).toHaveText('Text replaced');
  const committed = { revision: revision + 1, cells: [['Beta'], ['Beta'], ['Alpha']] };
  expect(await readValidatedReplacement(page)).toEqual(committed);
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  expect(await readValidatedReplacement(page)).toEqual(committed);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await readValidatedReplacement(page)).cells).toEqual(unchanged.cells);
});

for (const caseName of ['hard rejection', 'stale review', 'closed form'] as const) {
  test(`${caseName} cannot publish a replacement with validation warnings`, async ({ page }) => {
    const { revision } = await setupValidatedReplacement(page, caseName === 'hard rejection');
    const { form, submit, review } = await openValidatedReplacement(page);
    await submit.click();
    if (caseName === 'hard rejection') {
      await expect(form.getByRole('alert')).toContainText('violate data validation');
      await expect(review).toBeHidden();
    } else {
      await expect(review).toBeVisible();
      if (caseName === 'stale review') {
        await page.evaluate(() =>
          window.opensheet
            .getWorkbook()
            .getSheets()[0]
            .range('B1')
            .setValues([[15]]),
        );
        await review.getByRole('button', { name: 'Save anyway' }).click();
        await expect(form.getByRole('alert')).toHaveText(
          'Workbook changed. Close this dialog and try again.',
        );
        await expect(submit).toBeDisabled();
      } else {
        await form.evaluate((dialog: HTMLDialogElement) => dialog.close());
        await expect(review).toBeHidden();
      }
    }
    expect(await readValidatedReplacement(page)).toEqual({
      revision: revision + Number(caseName === 'stale review'),
      cells: [['Alpha'], ['Alpha'], ['Alpha']],
    });
  });
}

test('preview counts changed text cells in scope and reports overflow before a write', async ({
  page,
}) => {
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([['Alpha Alpha']]);
    await sheet.range('B1').setFormulas([['"Alpha"']]);
    await sheet.range('A65').setValues([['Alpha']]);
    await sheet.range('A66').setValues([['redo value']]);
    await book.undo();
    app.selection.set({
      sheetId: sheet.id,
      startRow: 0,
      endRow: 2,
      startColumn: 0,
      endColumn: 2,
    });
    return book.revision;
  });
  await workbookTool(page, 'replace');
  const dialog = page.getByRole('dialog', { name: 'Replace text' });
  const preview = dialog.getByRole('button', { name: 'Preview', exact: true });
  const status = dialog.getByRole('alert');
  await dialog.getByLabel('Find text').fill('Alpha');
  await dialog.getByLabel('Replace with').fill('Omega');
  await preview.click();
  await expect(status).toHaveText('2 cells will change.');
  await dialog.getByRole('checkbox', { name: 'Within selection (A1:B2)' }).check();
  await expect(status).toBeEmpty();
  await preview.click();
  await expect(status).toHaveText('1 cell will change.');
  await dialog.getByLabel('Replace with').fill('Alpha');
  await preview.click();
  await expect(status).toHaveText('No text would change.');
  await dialog.getByLabel('Replace with').fill('x'.repeat(20000));
  await preview.click();
  await expect(status).toHaveText('Replacement exceeds the text limit');
  const read = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      return {
        revision: book.revision,
        canRedo: book.canRedo,
        first: await sheet.range('A1:A2').getValues(),
        outside: await sheet.range('A65').getValues(),
      };
    });
  expect(await read()).toEqual({
    revision,
    canRedo: true,
    first: [['Alpha Alpha'], ['alpha']],
    outside: [['Alpha']],
  });
  await dialog.getByLabel('Replace with').fill('Omega');
  await dialog.getByRole('button', { name: 'Replace in selection', exact: true }).click();
  await expect(dialog).toBeHidden();
  expect(await read()).toEqual({
    revision: revision + 1,
    canRedo: false,
    first: [['Omega Omega'], ['alpha']],
    outside: [['Alpha']],
  });
});

test('changing the replacement cancels a pending preview and discards its reply', async ({
  page,
}) => {
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    book.previewReplaceText = (_sheet, _query, _replacement, options) =>
      new Promise((resolve) => {
        Object.assign(window, {
          replacementPreview: { signal: options?.signal, resolve, revision: book.revision },
        });
      });
  });
  await workbookTool(page, 'replace');
  const dialog = page.getByRole('dialog', { name: 'Replace text' });
  await dialog.getByLabel('Find text').fill('Alpha');
  await dialog.getByLabel('Replace with').fill('Omega');
  await dialog.getByRole('button', { name: 'Preview', exact: true }).click();
  await expect(dialog.getByRole('alert')).toHaveText('Checking replacements…');
  await dialog.getByLabel('Replace with').fill('Changed');
  expect(
    await page.evaluate(() => {
      const held = (
        window as Window & {
          replacementPreview?: {
            signal?: AbortSignal;
            resolve: (result: { revision: number; cells: number }) => void;
            revision: number;
          };
        }
      ).replacementPreview;
      if (!held) throw new Error('The preview request was not observed');
      const { signal, resolve, revision } = held;
      resolve({ revision, cells: 99 });
      return signal?.aborted;
    }),
  ).toBe(true);
  await expect(dialog.getByRole('alert')).toBeEmpty();
});

for (const phase of ['shown', 'pending', 'reattached'] as const) {
  test(`a workbook change invalidates a ${phase} replacement preview`, async ({ page }) => {
    if (phase === 'pending') {
      await page.evaluate(() => {
        const book = window.opensheet.getWorkbook();
        book.previewReplaceText = (_sheet, _query, _replacement, options) =>
          new Promise((resolve) => {
            Object.assign(window, {
              finishPreview: () => {
                resolve({ revision: book.revision, cells: 99 });
                return options?.signal?.aborted;
              },
            });
          });
      });
    }
    await workbookTool(page, 'replace');
    const dialog = page.getByRole('dialog', { name: 'Replace text' });
    const preview = dialog.getByRole('button', { name: 'Preview', exact: true });
    const submit = dialog.getByRole('button', { name: 'Replace all', exact: true });
    const status = dialog.getByRole('alert');
    await dialog.getByLabel('Find text').fill('Alpha');
    await dialog.getByLabel('Replace with').fill('Omega');
    await preview.click();
    await expect(status).toHaveText(
      phase === 'pending' ? 'Checking replacements…' : '1 cell will change.',
    );

    const revision = await page.evaluate(async (reattach) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      if (reattach) await app.attachWorkbook(book);
      else
        await book
          .getSheets()[0]
          .range('A1')
          .setValues([['edited']]);
      return book.revision;
    }, phase === 'reattached');
    const stale =
      phase === 'reattached'
        ? 'Workbook changed. Check the previous operation before trying again.'
        : 'Workbook changed. Close this dialog and try again.';
    await expect(status).toHaveText(stale);
    await expect(preview).toBeDisabled();
    await expect(submit).toBeDisabled();
    if (phase === 'pending') {
      expect(
        await page.evaluate(() =>
          (window as Window & { finishPreview?: () => boolean }).finishPreview?.(),
        ),
      ).toBe(true);
      await expect(status).toHaveText(stale);
    }
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  });
}

test('replacement with no changes preserves redo across reopen', async ({ page }) => {
  const before = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A3')
      .setValues([['redo value']]);
    await book.undo();
    return { id: book.id, revision: book.revision, canRedo: book.canRedo };
  });
  expect(before.canRedo).toBe(true);
  await workbookTool(page, 'replace');
  await page.getByLabel('Find text').fill('not-present');
  await page.getByLabel('Replace with').fill('new');
  await page.getByRole('button', { name: 'Replace all' }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  await expect(page.locator('#notice')).toContainText('No text changed');
  const after = await page.evaluate(async (id) => {
    const app = window.opensheet;
    const revision = app.getWorkbook().revision;
    await app.open(id);
    const book = app.getWorkbook();
    const canRedo = book.canRedo;
    const redo = await book.redo();
    return { revision, canRedo, redo, value: await book.getSheets()[0].range('A3').getValues() };
  }, before.id);
  expect(after).toEqual({
    revision: before.revision,
    canRedo: true,
    redo: true,
    value: [['redo value']],
  });
});

test('replacement accepts the exact text limit and rejects one unit above it', async ({ page }) => {
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([['a'.repeat(16384)]]);
    await book.replaceText(sheet.id, 'a', 'aa');
    const exactLength = ((await sheet.range('A1').getValues())[0][0] as string).length;
    await book.undo();
    await sheet.range('A1').setValues([['a'.repeat(16385)]]);
    const revision = book.revision;
    let error = '';
    try {
      await book.replaceText(sheet.id, 'a', 'aa');
    } catch (reason) {
      error = (reason as { code?: string }).code ?? '';
    }
    const afterRevision = book.revision;
    const id = book.id;
    await app.open(id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    const lengthAfterReopen = ((await sheet.range('A1').getValues())[0][0] as string).length;
    await book.undo();
    const lengthAfterUndo = ((await sheet.range('A1').getValues())[0][0] as string).length;
    return { exactLength, error, revision, afterRevision, lengthAfterReopen, lengthAfterUndo };
  });
  expect(result).toEqual({
    exactLength: 32768,
    error: 'LIMIT_EXCEEDED',
    revision: result.revision,
    afterRevision: result.revision,
    lengthAfterReopen: 16385,
    lengthAfterUndo: 16384,
  });
});
