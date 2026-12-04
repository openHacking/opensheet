import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

test('inserts the maximum row count and preserves the original row through history', async ({
  page,
}) => {
  test.setTimeout(90_000);
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(createWorkbookFile({ sheets: [{ name: 'Sheet', rows: 1, columns: 1 }] }));
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([[7]]);
    await sheet.setRowHeight(0, 30);
    const original = book.sheetData(sheet.id).rowOrder[0];
    await sheet.insertRows(0, 99999);
    const verify = () => {
      const data = book.sheetData(sheet.id);
      const order = data.rowOrder;
      return {
        count: order.length,
        idsCorrect: order.every((id, i) => id === (i === 99999 ? original : i + 1)),
        height: data.rows[original]?.size,
      };
    };
    const inserted = verify();
    const value = await sheet.range('A100000').getValues();
    await book.undo();
    const undone = {
      count: book.sheetData(sheet.id).rowOrder.length,
      value: await sheet.range('A1').getValues(),
    };
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return {
      inserted,
      value,
      undone,
      reopened: verify(),
      reopenedValue: await sheet.range('A100000').getValues(),
    };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.inserted).toEqual({ count: 100000, idsCorrect: true, height: 30 });
  expect(result.value).toEqual([[7]]);
  expect(result.undone).toEqual({ count: 1, value: [[7]] });
  expect(result.reopened).toEqual(result.inserted);
  expect(result.reopenedValue).toEqual([[7]]);
});

test('rolls back insertions past either sheet dimension limit', async ({ page }) => {
  test.setTimeout(90_000);
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      let book = app.getWorkbook();
      let sheet = book.getSheets()[0];
      const initial = 'ALK99999';
      const corner = 'ALL100000';
      await sheet.range(initial).setValues([[7]]);
      const keepsIdentity = (order: readonly number[], insertedAtFront: boolean) => {
        if (!insertedAtFront) return order.every((id, index) => id === index);
        return (
          order[0] === order.length - 1 &&
          order.every((id, index) => index === 0 || id === index - 1)
        );
      };
      const read = async (address: string, atLimit: boolean) => {
        const data = book.sheetData(sheet.id);
        return {
          rows: sheet.rowCount,
          columns: sheet.columnCount,
          nextRow: data.nextRowId,
          nextColumn: data.nextColumnId,
          rowsInOrder: keepsIdentity(data.rowOrder, atLimit),
          columnsInOrder: keepsIdentity(data.columnOrder, atLimit),
          first: (await sheet.range('A1').getValues())[0][0],
          edge: (await sheet.range(address).getValues())[0][0],
        };
      };
      const baseline = await read(initial, false);
      await book.transaction({}, async (tx) => {
        const staged = tx.getSheets()[0];
        await staged.insertRows(0);
        await staged.insertColumns(0);
      });
      const full = await read(corner, true);
      const fingerprint = async () => ({
        ...(await read(corner, true)),
        revision: book.revision,
        bytes: (await book.storageStats()).bytes,
      });
      const before = await fingerprint();
      const outcome = (promise: Promise<unknown>) =>
        promise.then(
          () => 'committed',
          (error: { code?: string }) => error.code ?? String(error),
        );
      const rejections = [];
      for (const axis of ['row', 'column'] as const) {
        const insert = (target: typeof sheet) =>
          axis === 'row' ? target.insertRows(100000) : target.insertColumns(1000);
        const direct = await outcome(insert(sheet));
        const afterDirect = await fingerprint();
        let stagedFailure: string | undefined;
        const transaction = await outcome(
          book.transaction({}, async (tx) => {
            const staged = tx.getSheets()[0];
            await staged.range('A1').setValues([[99]]);
            stagedFailure = await outcome(insert(staged));
          }),
        );
        rejections.push({
          axis,
          direct,
          afterDirect,
          stagedFailure,
          transaction,
          afterTransaction: await fingerprint(),
        });
      }
      await app.open(book.id);
      book = app.getWorkbook();
      sheet = book.getSheets()[0];
      const reopened = await fingerprint();
      const undo = await book.undo();
      const undone = await read(initial, false);
      const redo = await book.redo();
      return {
        baseline,
        full,
        before,
        rejections,
        reopened,
        undo,
        undone,
        redo,
        redone: await read(corner, true),
      };
    },
    JSON.stringify(
      createWorkbookFile({ sheets: [{ name: 'Dimensions', rows: 99999, columns: 999 }] }),
    ),
  );
  expect(result.baseline).toEqual({
    rows: 99999,
    columns: 999,
    nextRow: 99999,
    nextColumn: 999,
    rowsInOrder: true,
    columnsInOrder: true,
    first: null,
    edge: 7,
  });
  expect(result.full).toEqual({
    ...result.baseline,
    rows: 100000,
    columns: 1000,
    nextRow: 100000,
    nextColumn: 1000,
  });
  for (const rejection of result.rejections) {
    expect(rejection, rejection.axis).toEqual({
      axis: rejection.axis,
      direct: 'LIMIT_EXCEEDED',
      afterDirect: result.before,
      stagedFailure: 'LIMIT_EXCEEDED',
      transaction: 'INVALID_ARGUMENT',
      afterTransaction: result.before,
    });
  }
  expect(result.reopened).toEqual(result.before);
  expect(result.undo).toBe(true);
  expect(result.undone).toEqual(result.baseline);
  expect(result.redo).toBe(true);
  expect(result.redone).toEqual(result.full);
});
