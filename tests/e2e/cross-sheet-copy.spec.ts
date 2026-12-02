import { expect, test, type Page } from '@playwright/test';
import { toolbarTool } from './workbook-tools.js';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;

async function openCopyDialog(page: Page, warning = false) {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(
    async ({ core, warning }) => {
      const { createWorkbookFile } = await import(/* @vite-ignore */ core);
      const app = window.opensheet;
      await app.load(
        createWorkbookFile({
          sheets: [
            { name: 'Source', rows: 4, columns: 4 },
            { name: 'Destination', rows: 3, columns: 4 },
          ],
        }),
      );
      const book = app.getWorkbook();
      const [source, target] = book.getSheets();
      await source.range('A1:A2').setValues([[8], [9]]);
      await target.range('B2:B3').setValues([[99], [88]]);
      if (warning)
        await target.setValidationRules([
          {
            id: 'minimum',
            range: target.range('B2').bounds,
            rule: { kind: 'number', operator: 'gte', first: 10, allowBlank: true, policy: 'warn' },
          },
        ]);
      const selection = { sheetId: source.id, ...source.range('A1:A2').bounds };
      app.selection.set(selection);
      return { id: book.id, destinationId: target.id, selection, revision: book.revision };
    },
    { core, warning },
  );
  await (await toolbarTool(page, 'Cell actions')).press('Enter');
  await page.getByRole('menuitem', { name: 'Copy to sheet…', exact: true }).press('Enter');
  const dialog = page.getByRole('dialog', { name: 'Copy to sheet' });
  await expect(dialog.getByLabel('Destination sheet')).toBeFocused();
  await expect(dialog.getByLabel('Destination sheet')).toHaveValue(fixture.destinationId);
  const start = dialog.getByLabel('Start cell');
  const mode = dialog.getByLabel('Copy mode');
  const submit = dialog.getByRole('button', { name: 'Copy range' });
  return { fixture, dialog, start, mode, submit };
}

function copiedValues(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return {
      revision: book.revision,
      values: await book.getSheets()[1].range('B2:B3').getValues(),
    };
  });
}

test('copy to sheet validates the destination and copies without switching sheets', async ({
  page,
}) => {
  const { fixture, dialog, start, mode, submit } = await openCopyDialog(page);
  await mode.selectOption('values');
  await start.fill('B3');
  await submit.press('Enter');
  await expect(dialog.getByRole('alert')).toContainText('extend past the destination sheet');
  await expect(start).toBeFocused();
  expect(await copiedValues(page)).toEqual({ revision: fixture.revision, values: [[99], [88]] });
  await start.fill('B2');
  await submit.press('Enter');
  await expect(dialog).toBeHidden();
  await expect(page.locator('.os-toast')).toHaveText('Copied to Destination!B2:B3');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(fixture.selection);
  await page.evaluate((id) => window.opensheet.open(id), fixture.id);
  expect(await copiedValues(page)).toEqual({ revision: fixture.revision + 1, values: [[8], [9]] });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await copiedValues(page)).values).toEqual([[99], [88]]);
});

test('copy to sheet reviews validation before changing either destination value', async ({
  page,
}) => {
  const { fixture, dialog, start, mode, submit } = await openCopyDialog(page, true);
  await mode.selectOption('values');
  await start.fill('B2');
  await submit.click();
  const review = page.getByRole('dialog', { name: 'Review validation warnings' });
  await expect(review).toContainText('Destination!B2 · minimum');
  const unchanged = { revision: fixture.revision, values: [[99], [88]] };
  expect(await copiedValues(page)).toEqual(unchanged);
  await review.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(dialog.getByRole('alert')).toHaveText('Copy cancelled.');
  await expect(start).toHaveValue('B2');
  await expect(mode).toHaveValue('values');
  expect(await copiedValues(page)).toEqual(unchanged);
  await submit.click();
  await review.getByRole('button', { name: 'Save anyway' }).click();
  await expect(dialog).toBeHidden();
  expect(await copiedValues(page)).toEqual({ revision: fixture.revision + 1, values: [[8], [9]] });
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(fixture.selection);
});

test('copy to sheet refuses to overwrite cells after the workbook changes', async ({ page }) => {
  const { fixture, dialog, start, submit } = await openCopyDialog(page);
  await start.fill('B2');
  await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[1]
      .range('B2')
      .setValues([[17]]),
  );
  await submit.press('Enter');
  await expect(dialog.getByRole('alert')).toContainText('Workbook changed');
  await expect(submit).toBeDisabled();
  expect(await copiedValues(page)).toEqual({
    revision: fixture.revision + 1,
    values: [[17], [88]],
  });
});

test('copy to sheet can cancel a selective read and retry without changing its settings', async ({
  page,
}) => {
  const { fixture, dialog, start, mode, submit } = await openCopyDialog(page);
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const read = book.readCells.bind(book);
    book.readCells = async (...args) => {
      const data = await read(...args);
      if (!args[2]?.signal) return data;
      book.readCells = read;
      await new Promise<void>((resolve) =>
        Object.assign(window, {
          releaseCopyRead: () => {
            resolve();
            return args[2]?.signal?.aborted;
          },
        }),
      );
      return data;
    };
  });
  await start.fill('B2');
  await mode.selectOption('values');
  await submit.press('Enter');
  await page.waitForFunction(() => 'releaseCopyRead' in window);
  const cancel = dialog.getByRole('button', { name: 'Cancel copy' });
  await expect(cancel).toBeFocused();
  await cancel.press('Enter');
  expect(await page.evaluate(() => Reflect.get(window, 'releaseCopyRead')())).toBe(true);
  await expect(dialog.getByRole('alert')).toHaveText('Copy cancelled.');
  await expect(submit).toBeFocused();
  await expect(start).toHaveValue('B2');
  await expect(mode).toHaveValue('values');
  expect(await copiedValues(page)).toEqual({ revision: fixture.revision, values: [[99], [88]] });
  await submit.press('Enter');
  await expect(dialog).toBeHidden();
  expect(await copiedValues(page)).toEqual({ revision: fixture.revision + 1, values: [[8], [9]] });
});

for (const mode of ['all', 'values', 'formulas', 'formats'] as const) {
  test(`copies ${mode} between sheets with its own reference and metadata semantics`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const result = await page.evaluate(
      async ({ core, mode }) => {
        const { createWorkbookFile } = await import(/* @vite-ignore */ core);
        const app = window.opensheet;
        await app.load(
          createWorkbookFile({
            sheets: [
              { name: 'Source Data', rows: 5, columns: 2 },
              { name: 'Destination', rows: 7, columns: 4 },
            ],
          }),
        );
        let book = app.getWorkbook();
        const [source, target] = book.getSheets();
        await source.range('A1').setValues([[2]]);
        await source.range('B1').setFormulas([["A1+$A$1+'Source Data'!$A$1"]]);
        await source.range('B1').setStyle({ italic: true });
        await source.range('B1').setNote('source');
        await source.range('B1').setLink({ target: 'https://example.com/source' });
        await target.range('A1').setValues([[10]]);
        await target.range('B2').setValues([[20]]);
        await target.range('C2:C3').setValues([[99], [88]]);
        await target.range('C2:C3').setStyle({ bold: true });
        await target.range('C2:C3').setNote('destination');
        await target.setRowsHidden(2, 1, true);
        const read = async () => {
          const [source, target] = book.getSheets();
          const cells = await Promise.all([
            book.getCell(target.id, 1, 2),
            book.getCell(target.id, 2, 2),
          ]);
          return {
            sourceValues: await source.range('B1:B2').getValues(),
            sourceInputs: await source.range('B1:B2').getInputs(),
            sourceNotes: await source.range('B1:B2').getNotes(),
            values: await target.range('C2:C3').getValues(),
            notes: await target.range('C2:C3').getNotes(),
            links: await target.range('C2:C3').getLinks(),
            styles: cells.map((cell) => book.getStyle(cell?.styleId)),
          };
        };
        const before = await read();
        const revision = book.revision;
        const targetRange = target.range('C2:C3');
        const change = await source.range('B1:B2').copyTo(targetRange, { mode });
        const copied = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        book = await app.open(book.id);
        return {
          before,
          copied,
          undone,
          reopened: await read(),
          revision,
          change,
          destination: { sheetId: target.id, ...targetRange.bounds },
        };
      },
      { core, mode },
    );
    expect(result.copied.sourceValues).toEqual([[6], [null]]);
    expect(result.copied.sourceInputs).toEqual(result.before.sourceInputs);
    expect(result.copied.sourceNotes).toEqual(result.before.sourceNotes);
    expect(result.copied.values).toEqual(
      mode === 'formats' ? [[99], [88]] : [[mode === 'values' ? 6 : 32], [null]],
    );
    expect(result.copied.notes).toEqual(
      mode === 'all' ? [['source'], [null]] : [['destination'], ['destination']],
    );
    expect(result.copied.links).toEqual([
      [mode === 'all' ? { target: 'https://example.com/source' } : null],
      [null],
    ]);
    expect(result.copied.styles).toEqual(
      mode === 'all' || mode === 'formats'
        ? [{ italic: true }, {}]
        : [{ bold: true }, { bold: true }],
    );
    expect(result.change?.revision).toBe(result.revision + 1);
    expect(result.change?.changedRanges).toContainEqual(result.destination);
    expect(result.undone).toEqual(result.before);
    expect(result.reopened).toEqual(result.copied);
  });
}

test('cross-sheet copy composes with staged edits and a destination sheet created in the transaction', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1:B1').setValues([[2, 0]]);
    const revision = book.revision;
    const targetId = await book.transaction({}, async (tx) => {
      const source = tx.getSheetById(sheet.id)!;
      const target = await tx.addSheet('Copied in transaction');
      await source.range('A1').setValues([[9]]);
      await source.range('B1').setFormulas([['A1*2']]);
      await source.range('A1').copyTo(target.range('A1'));
      await source.range('B1').copyTo(target.range('B1'), { mode: 'values' });
      await source.range('B1').copyTo(target.range('B2'), { mode: 'formulas' });
      await target.range('A2').setValues([[6]]);
      return target.id;
    });
    const committed = book.revision;
    const copied = await book.getSheetById(targetId)!.range('A1:B2').getValues();
    await book.undo();
    const removed = !book.getSheetById(targetId);
    const sourceUndo = await sheet.range('A1:B1').getValues();
    await book.redo();
    book = await app.open(book.id);
    return {
      revision,
      committed,
      copied,
      removed,
      sourceUndo,
      reopened: await book.getSheetById(targetId)!.range('A1:B2').getValues(),
    };
  });
  expect(result.committed).toBe(result.revision + 1);
  expect(result.copied).toEqual([
    [9, 18],
    [6, 12],
  ]);
  expect(result.removed).toBe(true);
  expect(result.sourceUndo).toEqual([[2, 0]]);
  expect(result.reopened).toEqual(result.copied);
});

test('a cross-sheet values copy rejects if the destination moves after the source read', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [source, target] = book.getSheets();
    await source.range('A1').setValues([[2]]);
    await target.range('B1').setValues([[99]]);
    const readCells = book.readCells.bind(book);
    let captured!: () => void;
    let release!: () => void;
    const ready = new Promise<void>((resolve) => {
      captured = resolve;
    });
    const gate = new Promise<void>((resolve) => {
      release = resolve;
    });
    book.readCells = async (...args) => {
      const data = await readCells(...args);
      captured();
      await gate;
      return data;
    };
    const pending = source
      .range('A1')
      .copyTo(target.range('B1'), { mode: 'values' })
      .then(
        () => 'success',
        (error) => error.code,
      );
    await ready;
    await target.insertRows(0);
    const revision = book.revision;
    release();
    const outcome = await pending;
    const saved = await app.open(book.id);
    return {
      outcome,
      revision,
      reopened: saved.revision,
      values: await saved.getSheetById(target.id)!.range('B1:B2').getValues(),
    };
  });
  expect(result.outcome).toBe('REVISION_CONFLICT');
  expect(result.reopened).toBe(result.revision);
  expect(result.values).toEqual([[null], [99]]);
});

test('invalid cross-sheet destinations leave the workbook intact', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async (core) => {
    const { createWorkbook, createWorkbookFile } = await import(/* @vite-ignore */ core);
    const app = window.opensheet;
    await app.load(
      createWorkbookFile({
        sheets: [
          { name: 'Source', rows: 4, columns: 3 },
          { name: 'Destination', rows: 3, columns: 2 },
        ],
      }),
    );
    const book = app.getWorkbook();
    const [source, target] = book.getSheets();
    await source.range('A1').setValues([['keep']]);
    await target.range('A1:B1').merge();
    const revision = book.revision;
    const code = async (operation: () => unknown) => {
      try {
        await operation();
        return 'success';
      } catch (error) {
        return (error as { code: string }).code;
      }
    };
    const merged = await code(() => source.range('A1').copyTo(target.range('B1')));
    const outside = await code(() =>
      source.range('A1').copyTo(target.range('C1'), { mode: 'formats' }),
    );
    const mismatch = await code(() => source.range('A1').copyTo(target.range('A2:B2')));
    const other = await createWorkbook();
    try {
      const foreign = await code(() => source.range('A1').copyTo(other.getSheets()[0].range('A1')));
      return {
        merged,
        outside,
        mismatch,
        foreign,
        revision,
        final: book.revision,
        values: await source.range('A1').getValues(),
      };
    } finally {
      await other.deleteStorage();
    }
  }, core);
  expect(result).toMatchObject({
    merged: 'INVALID_RANGE',
    outside: 'INVALID_RANGE',
    mismatch: 'INVALID_RANGE',
    foreign: 'INVALID_ARGUMENT',
    values: [['keep']],
  });
  expect(result.final).toBe(result.revision);
});
