import { expect, test } from '@playwright/test';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

test('edit sizing rejects two large pages and reclaims an earlier staged edit', async ({
  page,
}) => {
  const core = `/@fs${process.cwd()}/packages/core/src`;
  await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
  await page.goto('/');
  const result = await page.evaluate(
    async ({ core, inspector, workerPath }) => {
      const {
        BLOCK_COLUMNS,
        BLOCK_ROWS,
        Workbook,
        createWorkbookFile,
      }: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ `${core}/index.ts`);
      const { readHistoryBytes }: typeof import('./history-byte-storage.js') = await import(
        /* @vite-ignore */ inspector
      );
      const database = `edit-planning-budget-${crypto.randomUUID()}`;
      const file = createWorkbookFile({
        sheets: [{ name: 'Data', rows: BLOCK_ROWS * 2, columns: 2 }],
      });
      for (let row = 0; row < 2; row++) {
        file.sheets[0].blocks.push({
          row,
          column: 0,
          data: {
            strings: {
              positions: Array.from({ length: 32 }, (_, i) => i * BLOCK_COLUMNS),
              values: Array.from({ length: 32 }, (_, i) => `row-${row}-${i}:`.padEnd(12_000, 'x')),
            },
          },
        });
      }
      const book = await new Workbook(file, {
        database,
        workerFactory: () => new Worker(workerPath, { type: 'module' }),
      }).ready();
      try {
        const sheet = book.getSheets()[0];
        const before = await readHistoryBytes(database, book.id);
        const revision = book.revision;
        const overflow = await book
          .transaction({}, async (tx) => {
            const data = tx.getSheets()[0];
            await data.range('B1').setValues([[99]]);
            await data
              .range(`B1:B${BLOCK_ROWS + 1}`)
              .setValues(Array.from({ length: BLOCK_ROWS + 1 }, () => [12]));
          })
          .then(
            () => 'accepted',
            (error: { code?: string; message: string }) => ({
              code: error.code,
              message: error.message,
            }),
          );
        const after = await readHistoryBytes(database, book.id);
        const preserved =
          book.revision === revision && JSON.stringify(before) === JSON.stringify(after);
        const initial = await sheet.range('B1').getValues();
        await sheet.range('B1').setValues([[99]]);
        const undo = await book.undo();
        const undone = await sheet.range('B1').getValues();
        const redo = await book.redo();
        return {
          overflow,
          preserved,
          initial,
          undo,
          undone,
          redo,
          redone: await sheet.range('B1').getValues(),
        };
      } finally {
        await book.deleteStorage();
      }
    },
    {
      core,
      inspector: `/@fs${process.cwd()}/tests/e2e/history-byte-storage.ts`,
      workerPath: headCrashWorker,
    },
  );
  expect(result).toEqual({
    overflow: { code: 'LIMIT_EXCEEDED', message: expect.stringContaining('Command working set') },
    preserved: true,
    initial: [[null]],
    undo: true,
    undone: [[null]],
    redo: true,
    redone: [[99]],
  });
});

test('large original-input preconditions reject without publishing or changing history', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook } = await import(/* @vite-ignore */ url);
    const book = await createWorkbook({ sheets: [{ name: 'Sheet', rows: 600, columns: 1 }] });
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A1').setValues([[42]]);
      const revision = book.revision;
      const bytes = (await book.storageStats()).bytes;
      const data = book.sheetData(sheet.id);
      const text = 'x'.repeat(32_768);
      const command = {
        type: 'core.cells.set',
        payload: {
          sheetId: sheet.id,
          cells: Array.from({ length: 512 }, (_, row) => ({
            row,
            column: 0,
            input: { type: 'number', value: 1 },
            expected: {
              rowId: data.rowOrder[row],
              columnId: data.columnOrder[0],
              input: { type: 'string', value: text },
            },
          })),
        },
      };
      const code = await book.execute(command).then(
        () => 'success',
        (error: { code?: string }) => error.code,
      );
      const unchanged = {
        revision: book.revision,
        bytes: (await book.storageStats()).bytes,
        value: await sheet.range('A1').getValues(),
      };
      await book.undo();
      const undone = await sheet.range('A1').getValues();
      await book.redo();
      return {
        code,
        revision,
        bytes,
        unchanged,
        undone,
        redone: await sheet.range('A1').getValues(),
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.code).toBe('LIMIT_EXCEEDED');
  expect(result.unchanged).toEqual({
    revision: result.revision,
    bytes: result.bytes,
    value: [[42]],
  });
  expect(result.undone).toEqual([[null]]);
  expect(result.redone).toEqual([[42]]);
});
