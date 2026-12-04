import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test('imports and reopens maximum merge metadata and rejects overlaps without replacement', async ({
  page,
}) => {
  test.setTimeout(60_000);
  const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 10000, columns: 2 }] });
  file.sheets[0].merges = Array.from({ length: 10000 }, (_, row) => ({
    startRow: row,
    endRow: row + 1,
    startColumn: 0,
    endColumn: 2,
  })).reverse();
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async (fileJSON) => {
    const file = JSON.parse(fileJSON);
    const app = window.opensheet;
    await app.load(file);
    let book = app.getWorkbook();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[42]]);
    const id = book.id,
      revision = book.revision;
    const invalid = structuredClone(file);
    invalid.sheets[0].merges[9999] = invalid.sheets[0].merges[0];
    let rejected = false;
    try {
      await app.load(invalid);
    } catch {
      rejected = true;
    }
    const retained = app.getWorkbook().id === id && app.getWorkbook().revision === revision;
    await app.open(id);
    book = app.getWorkbook();
    const exported = await book.toJSON();
    const merges = exported.sheets[0].merges;
    const allValid =
      merges.length === 10000 &&
      merges.every(
        (m, index) =>
          m.startRow === 9999 - index &&
          m.endRow === 10000 - index &&
          m.startColumn === 0 &&
          m.endColumn === 2,
      );
    return {
      rejected,
      retained,
      revision: book.revision,
      expectedRevision: revision,
      allValid,
      value: await book.getSheets()[0].range('A1').getValues(),
    };
  }, JSON.stringify(file));
  expect(result).toEqual({
    rejected: true,
    retained: true,
    revision: result.expectedRevision,
    expectedRevision: result.expectedRevision,
    allValid: true,
    value: [[42]],
  });
});

test('rejects merge count overflow without publishing staged values or losing redo', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (root) => {
    const core: typeof import('@opensheetjs/core') = await import(
      /* @vite-ignore */ root + '/packages/core/src/index.ts'
    );
    const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
      /* @vite-ignore */ root + '/tests/e2e/compaction-storage.ts'
    );
    const database = 'merge-count-limit';
    const file = core.createWorkbookFile({
      sheets: [{ name: 'Data', rows: 10001, columns: 3 }],
    });
    const merge = (row: number) => ({
      startRow: row - 1,
      endRow: row,
      startColumn: 0,
      endColumn: 2,
    });
    const original = Array.from({ length: 9999 }, (_, index) => merge(index + 1));
    file.sheets[0].merges = original;
    let book = await core.createWorkbook({}, { database });
    const id = book.id;
    const sheet = () => book.getSheets()[0];
    const snapshot = async () => {
      const merges = (await book.toJSON()).sheets[0].merges;
      return {
        count: merges.length,
        prefixMatches: original.every((expected, index) => {
          const actual = merges[index];
          return (
            actual?.startRow === expected.startRow &&
            actual.endRow === expected.endRow &&
            actual.startColumn === expected.startColumn &&
            actual.endColumn === expected.endColumn
          );
        }),
        tail: merges.slice(9999),
        values: await sheet().range('B10000:B10001').getValues(),
        marker: await sheet().range('C1').getValues(),
      };
    };
    const stored = async () => {
      const raw = await readWorkbookStorage(database, id);
      const { bytes } = await book.storageStats();
      if (bytes !== raw.charged || raw.scratch.length)
        throw new Error('Invalid storage accounting');
      return JSON.stringify({ raw, revision: book.revision });
    };
    const code = (promise: Promise<unknown>) =>
      promise.then(
        () => 'accepted',
        (error: { code?: string }) => error.code ?? String(error),
      );
    try {
      await book.importJSON(file);
      await sheet()
        .range('B10000:B10001')
        .setValues([[12], [13]]);
      await sheet()
        .range('C1')
        .setValues([[7]]);
      await sheet().range('A10000:B10000').merge({ discardCoveredValues: true });
      await sheet()
        .range('C1')
        .setValues([[8]]);
      const initialUndo = await book.undo();
      const atLimit = await snapshot();
      const before = await stored();
      const transactionOverflow = await code(
        book.transaction({}, async (tx) => {
          const staged = tx.getSheetById(sheet().id)!;
          await staged.range('C1').setValues([[99]]);
          await staged.range('A10001:B10001').merge({ discardCoveredValues: true });
        }),
      );
      const unchangedAfterTransaction = (await stored()) === before;
      if (!unchangedAfterTransaction) {
        await book.close();
        const reopen = await code(
          core.openWorkbook(id, { database }).then((reopened) => {
            book = reopened;
          }),
        );
        return { transactionOverflow, unchangedAfterTransaction, reopen };
      }
      const directOverflow = await code(
        sheet().range('A10001:B10001').merge({ discardCoveredValues: true }),
      );
      const unchangedAfterDirect = (await stored()) === before;
      await book.close();
      book = await core.openWorkbook(id, { database });
      const unchangedAfterReopen = (await stored()) === before;
      const reopened = await snapshot();
      const redo = await book.redo();
      const redone = await snapshot();
      await book.transaction({}, async (tx) => {
        const staged = tx.getSheetById(sheet().id)!;
        await staged.range('A10000:B10000').unmerge();
        await staged.range('A10001:B10001').merge({ discardCoveredValues: true });
      });
      const undo = await book.undo();
      const restored = await snapshot();
      const redoReplacement = await book.redo();
      await book.close();
      book = await core.openWorkbook(id, { database });
      const replaced = await snapshot();
      return {
        initialUndo,
        atLimit,
        transactionOverflow,
        unchangedAfterTransaction,
        directOverflow,
        unchangedAfterDirect,
        unchangedAfterReopen,
        reopened,
        redo,
        redone,
        undo,
        restored,
        redoReplacement,
        replaced,
      };
    } finally {
      await book.close();
      await core.Workbook.deleteStorage(id, { database });
    }
  }, `/@fs${process.cwd()}`);
  const atLimit = {
    count: 10000,
    prefixMatches: true,
    tail: [{ startRow: 9999, endRow: 10000, startColumn: 0, endColumn: 2 }],
    values: [[null], [13]],
    marker: [[7]],
  };
  const redone = { ...atLimit, marker: [[8]] };
  expect(result).toEqual({
    initialUndo: true,
    atLimit,
    transactionOverflow: 'LIMIT_EXCEEDED',
    unchangedAfterTransaction: true,
    directOverflow: 'LIMIT_EXCEEDED',
    unchangedAfterDirect: true,
    unchangedAfterReopen: true,
    reopened: atLimit,
    redo: true,
    redone,
    undo: true,
    restored: redone,
    redoReplacement: true,
    replaced: {
      ...redone,
      tail: [{ startRow: 10000, endRow: 10001, startColumn: 0, endColumn: 2 }],
      values: [[null], [null]],
    },
  });
});
