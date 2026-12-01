import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;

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
