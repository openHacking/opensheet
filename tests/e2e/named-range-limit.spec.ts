import { expect, test } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch({ maxRetries: 2 });
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let watchNamedRangeLimit = false;
addEventListener('message', ({ data }) => { if (data.watchNamedRangeLimit) watchNamedRangeLimit = true; });
const putNamedRangeLimit = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function(...args) {
  const request = putNamedRangeLimit.apply(this, args);
  if (watchNamedRangeLimit && this.name === 'records') {
    this.transaction.addEventListener('complete', () => postMessage({ namedRangeRecordCommitted: true }));
  }
  return request;
};`,
    });
  });
});

function workerUrl(name: string) {
  return `/@fs${process.cwd()}/${name}`;
}

test('named ranges reach both limits and reject overflow without losing redo', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ coreUrl, storageUrl }) => {
      const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
      const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
        /* @vite-ignore */ storageUrl
      );
      const database = 'named-range-limit';
      let book = await core.createWorkbook(
        { sheets: [{ name: 'Data', rows: 65, columns: 2 }] },
        { database },
      );
      const id = book.id;
      const sheet = () => book.getSheets()[0];
      const names = Array.from({ length: 8192 }, (_, index) => ({
        id: `name-${index}`,
        name: `Name_${index}_`.padEnd(index < 576 ? 123 : 122, 'x'),
        scopeSheetId: null,
        target:
          index === 0
            ? {
                sheetId: sheet().id,
                range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
              }
            : null,
      }));
      const original = names[0].name;
      const renamed = original.slice(0, -1) + 'y';
      const errorCode = (operation: Promise<unknown>) =>
        operation.then(
          () => 'accepted',
          (error: { code?: string }) => error.code,
        );
      const read = async () => ({
        formula: (await sheet().range('B1').getFormulas())[0][0],
        value: (await sheet().range('B1').getValues())[0][0],
        distant: (await sheet().range('A65').getValues())[0][0],
      });
      const stored = async () => {
        const raw = await readWorkbookStorage(database, id);
        const { bytes } = await book.storageStats();
        if (bytes !== raw.charged || raw.scratch.length)
          throw new Error('Unexpected storage charge or scratch data');
        return JSON.stringify({ raw, revision: book.revision });
      };
      const metadataMatches = async (name: string) => {
        const actual = await book.getNamedRanges();
        const resolved = await book.resolveNamedRange(name.toUpperCase(), sheet().id);
        const previous = await book.resolveNamedRange(
          name === original ? renamed : original,
          sheet().id,
        );
        return (
          resolved?.id === names[0].id &&
          resolved.target?.sheetId === sheet().id &&
          previous === undefined &&
          actual.length === names.length &&
          actual.every((entry, index) => {
            const expected = names[index];
            return (
              entry.id === expected.id &&
              entry.name === (index === 0 ? name : expected.name) &&
              entry.scopeSheetId === expected.scopeSheetId &&
              entry.target?.sheetId === expected.target?.sheetId &&
              ['startRow', 'endRow', 'startColumn', 'endColumn'].every((key) => {
                const axis = key as keyof NonNullable<typeof entry.target>['range'];
                return entry.target?.range[axis] === expected.target?.range[axis];
              })
            );
          })
        );
      };
      try {
        await book.setNamedRanges(names);
        await sheet()
          .range('A1')
          .setValues([[7]]);
        await sheet()
          .range('B1')
          .setFormulas([[original]]);
        await book.renameNamedRange(names[0].id, renamed);
        const atCapacity = await read();
        const undo = await book.undo();
        const before = await stored();

        const extra = { id: 'extra', name: 'Extra', scopeSheetId: null, target: null };
        const last = names[names.length - 1];
        const overflowCount = await errorCode(
          book.setNamedRanges([
            ...names.slice(0, -1),
            { ...last, name: last.name.slice(0, -extra.name.length) },
            extra,
          ]),
        );
        const countPreservedStorage = (await stored()) === before;
        const worker = (book as unknown as { worker: Worker }).worker;
        let stagedRecords = 0;
        worker.addEventListener('message', ({ data }) => {
          if (data.namedRangeRecordCommitted) stagedRecords++;
        });
        worker.postMessage({ watchNamedRangeLimit: true, method: 'cancelRequest', args: [-1] });
        const overflowText = await errorCode(
          book.transaction({}, async (tx) => {
            const data = tx.getSheetById(sheet().id)!;
            await data.range('A1').setValues([[99]]);
            await data.range('A65').setValues([[100]]);
            await tx.execute({
              type: 'core.workbook.renameNamedRange',
              payload: { id: names[0].id, name: original + 'x' },
            });
          }),
        );
        const after = await read();
        const textPreservedStorage = (await stored()) === before;
        await book.close();
        book = await core.openWorkbook(id, { database });
        const reopened = await read();
        const sameStorageAfterReopen = (await stored()) === before;
        const originalMetadata = await metadataMatches(original);
        const reader = await core.openWorkbook(id, { database });
        let readOnlyLookup;
        try {
          const found = await reader.resolveNamedRange(original, sheet().id);
          const localOnly = await reader.resolveNamedRange(original, sheet().id, {
            localOnly: true,
          });
          if (found?.target) found.target.range.startRow = 10;
          const repeated = await reader.resolveNamedRange(original, sheet().id);
          readOnlyLookup = {
            isReadOnly: reader.isReadOnly,
            found: found?.id,
            localOnly,
            row: repeated?.target?.range.startRow,
          };
        } finally {
          await reader.close();
        }
        const staleLookup = await errorCode(
          book['rpc']('resolveNamedRange', [original, sheet().id, false, book.revision - 1]),
        );
        const redo = await book.redo();
        const redone = await read();
        const renamedMetadata = await metadataMatches(renamed);
        return {
          original,
          renamed,
          count: names.length,
          text: names.reduce((length, { name }) => length + name.length, 0),
          atCapacity,
          undo,
          overflowCount,
          countPreservedStorage,
          overflowText,
          stagedRecords,
          textPreservedStorage,
          after,
          reopened,
          sameStorageAfterReopen,
          originalMetadata,
          readOnlyLookup,
          staleLookup,
          redo,
          redone,
          renamedMetadata,
        };
      } finally {
        await book.deleteStorage();
      }
    },
    {
      coreUrl: workerUrl('packages/core/src/index.ts'),
      storageUrl: workerUrl('tests/e2e/compaction-storage.ts'),
    },
  );
  expect(result).toMatchObject({
    count: 8192,
    text: 1_000_000,
    atCapacity: { formula: result.renamed, value: 7, distant: null },
    undo: true,
    overflowCount: 'INVALID_ARGUMENT',
    countPreservedStorage: true,
    overflowText: 'LIMIT_EXCEEDED',
    textPreservedStorage: true,
    after: { formula: result.original, value: 7, distant: null },
    reopened: { formula: result.original, value: 7, distant: null },
    sameStorageAfterReopen: true,
    originalMetadata: true,
    readOnlyLookup: { isReadOnly: true, found: 'name-0', localOnly: undefined, row: 0 },
    staleLookup: 'REVISION_CONFLICT',
    redo: true,
    redone: { formula: result.renamed, value: 7, distant: null },
    renamedMetadata: true,
  });
  expect(result.stagedRecords).toBeGreaterThanOrEqual(2);
});

test('an oversized formula rewrite rolls back an earlier named-range rewrite', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ coreUrl, storageUrl }) => {
      const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
      const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
        /* @vite-ignore */ storageUrl
      );
      const database = 'named-formula-limit';
      let book = await core.createWorkbook(
        { sheets: [{ name: 'Data', rows: 65, columns: 2 }] },
        { database },
      );
      const id = book.id;
      const sheet = () => book.getSheets()[0];
      const tail = 'x'.repeat(32768 - '(Units&"")'.length);
      const expression = (name: string) => `(${name}&"${tail}")`;
      const read = async (name: string) => ({
        name: (await book.getNamedRanges())[0].name,
        firstFormula: (await sheet().range('B1').getFormulas())[0][0],
        firstValue: (await sheet().range('B1').getValues())[0][0],
        lastFormulaMatches: (await sheet().range('B65').getFormulas())[0][0] === expression(name),
        lastValueMatches: (await sheet().range('B65').getValues())[0][0] === '7' + tail,
      });
      try {
        await book.setNamedRanges([
          {
            id: 'units',
            name: 'Units',
            scopeSheetId: null,
            target: {
              sheetId: sheet().id,
              range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
            },
          },
        ]);
        await sheet()
          .range('A1')
          .setValues([[7]]);
        await sheet()
          .range('B1')
          .setFormulas([['Units']]);
        await sheet()
          .range('B65')
          .setFormulas([[expression('Units')]]);
        await book.renameNamedRange('units', 'Count');
        const exact = await read('Count');
        const revision = book.revision;
        const before = JSON.stringify(await readWorkbookStorage(database, id));
        const worker = (book as unknown as { worker: Worker }).worker;
        let stagedRecords = 0;
        worker.addEventListener('message', ({ data }) => {
          if (data.namedRangeRecordCommitted) stagedRecords++;
        });
        worker.postMessage({ watchNamedRangeLimit: true, method: 'cancelRequest', args: [-1] });
        const overflow = await book.renameNamedRange('units', 'Counts').then(
          () => 'accepted',
          (error: { code?: string; message: string }) => ({
            code: error.code,
            message: error.message,
          }),
        );
        const stagedRewrites = stagedRecords;
        const storageMatches = JSON.stringify(await readWorkbookStorage(database, id)) === before;
        const revisionMatches = book.revision === revision;
        await book.close();
        book = await core.openWorkbook(id, { database });
        const reopened = await read('Count');
        const undo = await book.undo();
        const undone = await read('Units');
        const redo = await book.redo();
        const redone = await read('Count');
        return {
          exact,
          overflow,
          stagedRewrites,
          storageMatches,
          revisionMatches,
          reopened,
          undo,
          undone,
          redo,
          redone,
        };
      } finally {
        await book.deleteStorage();
      }
    },
    {
      coreUrl: workerUrl('packages/core/src/index.ts'),
      storageUrl: workerUrl('tests/e2e/compaction-storage.ts'),
    },
  );
  const expected = (name: string) => ({
    name,
    firstFormula: name,
    firstValue: 7,
    lastFormulaMatches: true,
    lastValueMatches: true,
  });
  expect(result.exact).toEqual(expected('Count'));
  expect(result.overflow).toEqual({
    code: 'LIMIT_EXCEEDED',
    message: 'Rewritten formula exceeds the text limit',
  });
  expect(result.stagedRewrites).toBeGreaterThan(0);
  expect(result.storageMatches).toBe(true);
  expect(result.revisionMatches).toBe(true);
  expect(result.reopened).toEqual(expected('Count'));
  expect(result.undo).toBe(true);
  expect(result.undone).toEqual(expected('Units'));
  expect(result.redo).toBe(true);
  expect(result.redone).toEqual(expected('Count'));
});
