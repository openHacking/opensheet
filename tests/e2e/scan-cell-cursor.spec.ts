import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import type { CellCursor } from '@opensheetjs/core';

const seed = JSON.stringify(
  createWorkbookFile({ sheets: [{ name: 'Data', rows: 705, columns: 33 }] }),
);
const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('an occupied cell cursor cannot resume in a separate stored workbook with matching IDs', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ seed, coreUrl }) => {
      const { Workbook } = await import(/* @vite-ignore */ coreUrl);
      const first = await new Workbook(JSON.parse(seed), { database: 'scan-cursor-first' }).ready();
      const second = await new Workbook(JSON.parse(seed), {
        database: 'scan-cursor-second',
      }).ready();
      try {
        const [firstSheet] = first.getSheets();
        const [secondSheet] = second.getSheets();
        await firstSheet.range('A1:B1').setValues([[1, 2]]);
        await secondSheet.range('A1:B1').setValues([[3, 4]]);
        const cursor = (await first.scanCells(firstSheet.id, { limit: 1 })).cursor;
        const conflict = await second.scanCells(secondSheet.id, { cursor }).then(
          () => 'accepted',
          (error: { code: string }) => error.code,
        );
        return {
          sameIdentity:
            first.id === second.id &&
            firstSheet.id === secondSheet.id &&
            first.revision === second.revision,
          hadCursor: !!cursor,
          conflict,
          first: (await first.scanCells(firstSheet.id, { cursor, fields: ['value'] })).cells,
          second: (await second.scanCells(secondSheet.id, { fields: ['value'] })).cells,
        };
      } finally {
        first.dispose();
        second.dispose();
      }
    },
    { seed, coreUrl },
  );
  expect(result).toEqual({
    sameIdentity: true,
    hadCursor: true,
    conflict: 'REVISION_CONFLICT',
    first: [{ row: 0, column: 1, value: 2 }],
    second: [
      { row: 0, column: 0, value: 3 },
      { row: 0, column: 1, value: 4 },
    ],
  });
});

test('an occupied cell cursor survives reopen and expires across structural edits and undo', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ seed, coreUrl }) => {
      const { Workbook, openWorkbook } = await import(/* @vite-ignore */ coreUrl);
      const storage = { database: 'scan-cursor-history' };
      let book = await new Workbook(JSON.parse(seed), storage).ready();
      try {
        let [sheet] = book.getSheets();
        const scan = (cursor?: CellCursor, limit = 1) =>
          book.scanCells(sheet.id, { cursor, limit, fields: ['value'] });
        const errorCode = (read: Promise<unknown>) =>
          read.then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
        async function allAfter(cursor?: CellCursor) {
          const result = [];
          for (let batch = 0; batch < 5; batch++) {
            const next = await scan(cursor);
            result.push(...next.cells);
            if (!next.cursor) return result;
            cursor = next.cursor;
          }
          throw new Error('Occupied-cell scan did not finish in five batches');
        }

        await sheet.range('A1:B1').setValues([[0, false]]);
        await sheet.range('AG1').setValues([[32]]);
        await sheet.range('A129').setValues([[128]]);
        await sheet.range('A641').setValues([[640]]);
        const first = await scan();
        if (!first.cursor) throw new Error('Missing initial cursor');
        const id = book.id;
        book.dispose();
        book = await openWorkbook(id, storage);
        [sheet] = book.getSheets();
        const reopened = await allAfter(first.cursor);
        const { revision, sheetId, address, offset } = first.cursor;
        const legacy = { revision, sheetId, address, offset } as CellCursor;
        const staleLegacy = await errorCode(scan(legacy));

        await sheet.insertRows(0);
        const afterInsert = await allAfter();
        const staleAfterInsert = await errorCode(scan(first.cursor));
        const inserted = await scan();
        if (!inserted.cursor) throw new Error('Missing cursor after row insertion');
        await book.undo();
        const staleAfterUndo = await errorCode(scan(inserted.cursor));
        const afterUndo = await allAfter();
        await book.redo();
        const afterRedo = await allAfter();
        return {
          first: first.cells,
          reopened,
          staleLegacy,
          staleAfterInsert,
          staleAfterUndo,
          afterInsert,
          afterUndo,
          afterRedo,
        };
      } finally {
        book.dispose();
      }
    },
    { seed, coreUrl },
  );
  const original = [
    { row: 0, column: 0, value: 0 },
    { row: 0, column: 1, value: false },
    { row: 0, column: 32, value: 32 },
    { row: 128, column: 0, value: 128 },
    { row: 640, column: 0, value: 640 },
  ];
  const shifted = original.map((cell) => ({ ...cell, row: cell.row + 1 }));
  expect(result).toEqual({
    first: original.slice(0, 1),
    reopened: original.slice(1),
    staleLegacy: 'REVISION_CONFLICT',
    staleAfterInsert: 'REVISION_CONFLICT',
    staleAfterUndo: 'REVISION_CONFLICT',
    afterInsert: shifted,
    afterUndo: original,
    afterRedo: shifted,
  });
});

test('an occupied cell scan returns a full 2,048-cell page and resumes at the next page', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ seed, coreUrl }) => {
      const { Workbook } = await import(/* @vite-ignore */ coreUrl);
      const book = await new Workbook(JSON.parse(seed), { database: 'scan-cursor-limit' }).ready();
      try {
        const [sheet] = book.getSheets();
        await sheet
          .range('A1:AF64')
          .setValues(
            Array.from({ length: 64 }, (_, row) =>
              Array.from({ length: 32 }, (_, column) => row * 32 + column),
            ),
          );
        await sheet.range('A65').setValues([[2048]]);
        const oversize = await book.scanCells(sheet.id, { limit: 2049 }).then(
          () => 'accepted',
          (error: { code: string }) => error.code,
        );
        const first = await book.scanCells(sheet.id, { limit: 2048, fields: ['value'] });
        if (!first.cursor) throw new Error('Missing cursor after a full page');
        const second = await book.scanCells(sheet.id, {
          cursor: first.cursor,
          limit: 2048,
          fields: ['value'],
        });
        return { first: first.cells, second: second.cells, complete: !second.cursor, oversize };
      } finally {
        book.dispose();
      }
    },
    { seed, coreUrl },
  );
  expect(result).toEqual({
    first: Array.from({ length: 2048 }, (_, value) => ({
      row: Math.floor(value / 32),
      column: value % 32,
      value,
    })),
    second: [{ row: 64, column: 0, value: 2048 }],
    complete: true,
    oversize: 'INVALID_ARGUMENT',
  });
});
