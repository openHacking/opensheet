import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import { createSheet } from '../../packages/core/src/model.js';

test('sheet limit rejection rolls back staged pages and preserves redo', async ({ page }) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let watchSheetLimit = false;
addEventListener('message', ({data}) => { if (data.watchSheetLimit) watchSheetLimit = true; });
const putSheetLimit = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function(...args) {
  const request = putSheetLimit.apply(this, args);
  if (watchSheetLimit && this.name === 'records') {
    this.transaction.addEventListener('complete', () => postMessage({ sheetLimitRecordCommitted: true }));
  }
  return request;
};`,
    });
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const seed = createWorkbookFile({
    sheets: ['Summary', 'Source', ...Array.from({ length: 17 }, (_, i) => `Other ${i + 1}`)].map(
      (name) => ({ name, rows: 1, columns: 1 }),
    ),
  });
  const staged = createSheet('Staged', 65, 1);
  staged.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'number', value: 100 } };
  staged.cells['64:0'] = { rowId: 64, columnId: 0, input: { type: 'number', value: 200 } };
  const result = await page.evaluate(
    async ({ coreUrl, storageUrl, seedJSON, stagedJSON }) => {
      const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
      const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
        /* @vite-ignore */ storageUrl
      );
      const database = 'sheet-limit-history';
      let book = await new core.Workbook(JSON.parse(seedJSON), { database }).ready();
      const [summary, source] = book.getSheets();
      const id = book.id;
      const errorCode = (operation: Promise<unknown>) =>
        operation.then(
          () => 'accepted',
          (error: { code?: string }) => error.code,
        );
      const inspect = async () => {
        const currentSummary = book.getSheetById(summary.id)!;
        const currentSource = book.getSheetByName('Source')!;
        return {
          sheets: book.getSheets().map(({ id, name }) => ({ id, name })),
          source: (await currentSource.range('A1').getValues())[0][0],
          formula: (await currentSummary.range('A1').getFormulas())[0][0],
          total: (await currentSummary.range('A1').getValues())[0][0],
        };
      };
      const stored = async () => {
        const raw = await readWorkbookStorage(database, id);
        const { bytes } = await book.storageStats();
        if (bytes !== raw.charged)
          throw new Error(`Charged ${bytes} bytes for ${raw.charged} stored bytes`);
        return JSON.stringify({ raw, revision: book.revision });
      };
      const reopen = async () => {
        await book.close();
        book = await core.openWorkbook(id, { database });
      };
      try {
        await source.range('A1').setValues([[7]]);
        await summary.range('A1').setFormulas([['Source!A1*2']]);
        const initial = await inspect();
        const twentieth = await book.addSheet('Twentieth', { rows: 1, columns: 1 });
        const full = await inspect();
        const undoAddition = await book.undo();
        const before = await stored();
        const worker = (book as unknown as { worker: Worker }).worker;
        let landedPages = 0;
        worker.addEventListener('message', ({ data }) => {
          if (data.sheetLimitRecordCommitted) landedPages++;
        });
        worker.postMessage({ watchSheetLimit: true, method: 'cancelRequest', args: [-1] });
        const rejected = await errorCode(
          book.transaction({}, async (tx) => {
            await tx
              .getSheetById(source.id)!
              .range('A1')
              .setValues([[9]]);
            await tx.execute({
              type: 'core.sheet.add',
              payload: { sheet: JSON.parse(stagedJSON) },
            });
            await tx.addSheet('Overflow', { rows: 1, columns: 1 });
          }),
        );
        const after = { view: await inspect(), sameStorage: (await stored()) === before };
        const stagedWrites = landedPages;
        await reopen();
        const recovered = {
          view: await inspect(),
          sameStorage: (await stored()) === before,
        };
        const redoAddition = await book.redo();
        const redone = await inspect();
        const beforeDirect = await stored();
        const direct = await errorCode(book.addSheet('Overflow', { rows: 1, columns: 1 }));
        const directPreserved = (await stored()) === beforeDirect;

        let replacementId = '';
        await book.transaction({}, async (tx) => {
          await tx.removeSheet(source.id);
          const replacement = await tx.addSheet('Source', { rows: 1, columns: 1 });
          replacementId = replacement.id;
          await tx.moveSheet(replacement.id, 1);
          await replacement.range('A1').setValues([[31]]);
        });
        const replacement = await inspect();
        const undoReplacement = await book.undo();
        const restored = await inspect();
        await reopen();
        const redoReplacement = await book.redo();
        const replacedAgain = await inspect();
        return {
          initial,
          full,
          twentieth: twentieth.id,
          undoAddition,
          rejected,
          after,
          stagedWrites,
          recovered,
          redoAddition,
          redone,
          direct,
          directPreserved,
          replacement,
          replacementId,
          undoReplacement,
          restored,
          redoReplacement,
          replacedAgain,
        };
      } finally {
        await book.deleteStorage();
      }
    },
    {
      coreUrl: `/@fs${process.cwd()}/packages/core/src/index.ts`,
      storageUrl: `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`,
      seedJSON: JSON.stringify(seed),
      stagedJSON: JSON.stringify(staged),
    },
  );
  expect(result.initial.sheets.map(({ name }) => name)).toEqual([
    'Summary',
    'Source',
    ...Array.from({ length: 17 }, (_, i) => `Other ${i + 1}`),
  ]);
  expect(result.initial).toMatchObject({ source: 7, formula: 'Source!A1*2', total: 14 });
  expect(result.full).toEqual({
    ...result.initial,
    sheets: [...result.initial.sheets, { id: result.twentieth, name: 'Twentieth' }],
  });
  expect(result.undoAddition).toBe(true);
  expect(result.stagedWrites).toBeGreaterThanOrEqual(3);
  expect(result.rejected).toBe('LIMIT_EXCEEDED');
  expect(result.after).toEqual({ view: result.initial, sameStorage: true });
  expect(result.recovered).toEqual(result.after);
  expect(result.redoAddition).toBe(true);
  expect(result.redone).toEqual(result.full);
  expect(result.direct).toBe('LIMIT_EXCEEDED');
  expect(result.directPreserved).toBe(true);
  const expectedSheets = [...result.full.sheets];
  expect(result.replacementId).not.toBe(expectedSheets[1].id);
  expectedSheets[1] = { name: 'Source', id: result.replacementId };
  expect(result.replacement).toEqual({
    sheets: expectedSheets,
    source: 31,
    formula: '(#REF!*2)',
    total: { error: '#REF!' },
  });
  expect(result.undoReplacement).toBe(true);
  expect(result.restored).toEqual(result.full);
  expect(result.redoReplacement).toBe(true);
  expect(result.replacedAgain).toEqual(result.replacement);
});
