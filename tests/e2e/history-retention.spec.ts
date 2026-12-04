import { expect, test } from '@playwright/test';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

test('the 101st edit prunes the oldest undo entry only after head publication', async ({
  page,
}) => {
  await holdHeadPublication(page, core, 'execute');
  await page.goto('/');
  const result = await page.evaluate(
    async ({ core, storageModule, workerPath }) => {
      const { createWorkbook, openWorkbook }: typeof import('@opensheetjs/core') = await import(
        /* @vite-ignore */ `${core}/index.ts`
      );
      const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
        /* @vite-ignore */ storageModule
      );
      const database = 'history-entry-retention';
      const worker = new Worker(workerPath, { type: 'module' });
      let book = await createWorkbook({}, { database, workerFactory: () => worker });
      const id = book.id;
      const value = () => book.getSheets()[0].range('A1');
      const read = async () => (await value().getValues())[0][0];
      const inspect = async () => {
        const raw = await readCompactionStorage(database, id);
        const [, head]: [string, { past: string[]; future: string[] }] = JSON.parse(
          new TextDecoder().decode(Uint8Array.from(raw.head.slice(1))),
        );
        return { raw, head, sizes: await book.storageStats() };
      };
      const reopen = async () => {
        await book.close();
        book = await openWorkbook(id, { database });
      };
      try {
        for (let i = 1; i <= 100; i++) await value().setValues([[i]]);
        const before = await inspect();
        const revision = book.revision;
        worker.postMessage({ headCrashPhase: 'head-quota', workbookId: id });
        const fault = await value()
          .setValues([[101]])
          .then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
        const afterFault = await inspect();
        const faultValue = await read();
        const revisionPreserved = book.revision === revision;
        await value().setValues([[101]]);
        const retried = await inspect();
        const oldHistoryKeys = before.head.past.slice(1);
        const oldestRemoved = !retried.raw.records.some(([key]) => key === before.head.past[0]);
        const retainedSuffix = oldHistoryKeys.every(
          (key, index) => key === retried.head.past[index],
        );
        const exactCharge = [before, afterFault, retried].every(
          ({ raw, sizes }) => raw.charged === sizes.bytes && raw.scratch.length === 0,
        );

        await reopen();
        const audit = await book.verifyHistory();
        const newest = await read();
        const undone = [];
        for (let i = 0; i < 100; i++) {
          if (!(await book.undo())) throw new Error(`Missing undo step ${i + 1}`);
          undone.push(await read());
          if (i === 49) await reopen();
        }
        const undoExhausted = !(await book.undo());
        const earliest = await book.verifyHistory();
        await reopen();
        const redone = [];
        for (let i = 0; i < 100; i++) {
          if (!(await book.redo())) throw new Error(`Missing redo step ${i + 1}`);
          redone.push(await read());
        }
        const redoExhausted = !(await book.redo());
        return {
          fault,
          faultValue,
          revisionPreserved,
          beforeEntries: before.head.past.length,
          recordsPreserved: JSON.stringify(afterFault.raw) === JSON.stringify(before.raw),
          retryEntries: retried.head.past.length,
          oldestRemoved,
          retainedSuffix,
          exactCharge,
          audit,
          newest,
          undone,
          undoExhausted,
          earliest,
          redone,
          redoExhausted,
        };
      } finally {
        await book.deleteStorage();
      }
    },
    { core, storageModule, workerPath: headCrashWorker },
  );
  expect(result).toMatchObject({
    fault: 'QuotaExceededError',
    faultValue: 100,
    revisionPreserved: true,
    beforeEntries: 100,
    recordsPreserved: true,
    retryEntries: 100,
    oldestRemoved: true,
    retainedSuffix: true,
    exactCharge: true,
    audit: { undoEntries: 100, redoEntries: 0 },
    newest: 101,
    undone: Array.from({ length: 100 }, (_, index) => 100 - index),
    undoExhausted: true,
    earliest: { undoEntries: 0, redoEntries: 100 },
    redone: Array.from({ length: 100 }, (_, index) => index + 2),
    redoExhausted: true,
  });
});

test('retained history drops only the prefix that exceeds the 32 MiB byte budget', async ({
  page,
}) => {
  test.setTimeout(60_000);
  await page.goto('/');
  const result = await page.evaluate(async (core) => {
    const { createWorkbook, openWorkbook }: typeof import('@opensheetjs/core') = await import(
      /* @vite-ignore */ `${core}/index.ts`
    );
    const { Database }: typeof import('../../packages/core/src/storage.js') = await import(
      /* @vite-ignore */ `${core}/storage.ts`
    );
    const database = 'history-byte-retention';
    let book = await createWorkbook(
      { sheets: [{ name: 'History', rows: 32, columns: 2 }] },
      { database },
    );
    const db = await Database.open(database);
    const id = book.id;
    const limit = 32 * 1024 * 1024;
    const marker = () => book.getSheets()[0].range('B1');
    const read = async () => (await marker().getValues())[0][0];
    const head = async () => {
      const value = await db.get<{ past: string[]; historyBytes: number }>('heads', id);
      if (!value) throw new Error('Expected a stored history head');
      return value;
    };
    const cost = async (key: string) => {
      const value = await db.get<{ bytes: number }>('records', key);
      if (!value) throw new Error(`Missing history entry ${key}`);
      return value.bytes;
    };
    try {
      const large = Array.from({ length: 32 }, (_, index) => [`row-${index}:`.padEnd(12_000, 'x')]);
      await book.getSheets()[0].range('A1:A32').setValues(large);
      let pruned;
      for (let next = 1; next <= 80 && !pruned; next++) {
        const before = await head();
        const oldCosts = await Promise.all(before.past.map(cost));
        await marker().setValues([[next]]);
        const after = await head();
        const removed = before.past.length + 1 - after.past.length;
        if (removed > 0) pruned = { before, oldCosts, after, removed, next };
      }
      if (!pruned) throw new Error('The fixture did not reach the history byte limit');
      const { before, oldCosts, after, removed, next } = pruned;
      const removedKeys = before.past.slice(0, removed);
      const removedRecords = await Promise.all(removedKeys.map((key) => db.get('records', key)));
      const removedSizes = await Promise.all(removedKeys.map((key) => db.get('sizes', key)));
      const afterCosts = await Promise.all(after.past.map(cost));
      const verify = await book.verifyHistory();
      await book.close();
      book = await openWorkbook(id, { database });
      const recoveredHead = await head();
      const newest = await read();
      const undone = [];
      for (let i = 0; i < after.past.length; i++) {
        if (!(await book.undo())) throw new Error(`Missing retained step ${i + 1}`);
        undone.push(await read());
      }
      const exhausted = !(await book.undo());
      const originalText = await book.getSheets()[0].range('A1:A32').getValues();
      await book.close();
      book = await openWorkbook(id, { database });
      const redo = await book.redo();
      return {
        limit,
        newest,
        next,
        removed,
        afterLength: after.past.length,
        belowCountLimit: before.past.length + 1 < 100,
        crossed: before.historyBytes + afterCosts.at(-1)! > limit,
        within: after.historyBytes <= limit,
        minimal: after.historyBytes + oldCosts[removed - 1] > limit,
        preservedSuffix: before.past
          .slice(removed)
          .every((key, index) => key === after.past[index]),
        bytesAgree: after.historyBytes === afterCosts.reduce((sum, bytes) => sum + bytes, 0),
        reclaimed: [...removedRecords, ...removedSizes].every((entry) => entry === undefined),
        consistent: JSON.stringify(recoveredHead) === JSON.stringify(after),
        auditCount: verify.undoEntries,
        undone,
        exhausted,
        redo,
        redone: await read(),
        textPreserved: JSON.stringify(originalText) === JSON.stringify(large),
      };
    } finally {
      db.close();
      await book.deleteStorage();
    }
  }, core);
  const retained = result.afterLength;
  const oldest = result.next - retained;
  expect(result).toMatchObject({
    limit: 32 * 1024 * 1024,
    newest: result.next,
    belowCountLimit: true,
    crossed: true,
    within: true,
    minimal: true,
    preservedSuffix: true,
    bytesAgree: true,
    reclaimed: true,
    consistent: true,
    auditCount: retained,
    exhausted: true,
    redo: true,
    redone: oldest + 1,
    textPreserved: true,
    undone: Array.from({ length: retained }, (_, index) => result.next - index - 1 || null),
  });
  expect(result.removed).toBeGreaterThan(0);
});

test('an individual oversized history entry rolls back all of its staged pages', async ({
  page,
}) => {
  test.setTimeout(90_000);
  await page.goto('/');
  const result = await page.evaluate(async (core) => {
    const { BLOCK_ROWS, createWorkbook, openWorkbook }: typeof import('@opensheetjs/core') =
      await import(/* @vite-ignore */ `${core}/index.ts`);
    const { Database }: typeof import('../../packages/core/src/storage.js') = await import(
      /* @vite-ignore */ `${core}/storage.ts`
    );
    const database = 'history-oversized-entry';
    const pageCount = 44;
    let book = await createWorkbook(
      {
        sheets: [
          { name: 'Data', rows: pageCount * BLOCK_ROWS, columns: 2 },
          { name: 'Summary', rows: 1, columns: 1 },
        ],
      },
      { database },
    );
    const id = book.id;
    const db = await Database.open(database);
    const request = <T>(read: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        read.onsuccess = () => resolve(read.result);
        read.onerror = () => reject(read.error);
      });
    const inspect = async () => {
      const tx = db.db.transaction(['heads', 'records', 'sizes', 'scratch']);
      const keys = IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);
      const [head, records, ledger, scratch] = await Promise.all([
        request(tx.objectStore('heads').get(id)),
        request(tx.objectStore('records').getAllKeys(keys)),
        request(tx.objectStore('sizes').getAllKeys(keys)),
        request(tx.objectStore('scratch').getAllKeys(keys)),
      ]);
      if (JSON.stringify(records) !== JSON.stringify(ledger) || scratch.length)
        throw new Error('Storage inventory and size ledger disagree');
      return JSON.stringify({ head: Array.from(head), records, ledger, scratch });
    };
    const [data, summary] = book.getSheets();
    const address = (page: number) => 1 + page * BLOCK_ROWS;
    const range = (page: number) => `A${address(page)}:A${address(page) + 31}`;
    const payload = Array.from({ length: 32 }, (_, index) => [`row-${index}:`.padEnd(12_000, 'x')]);
    const totals = () => book.getSheetById(summary.id)!.range('A1');
    const verify = async (changed: number) => {
      const sheet = book.getSheetById(data.id)!;
      for (let page = 0; page < pageCount; page++) {
        const value = (await sheet.range(`B${address(page)}`).getValues())[0][0];
        if (value !== (page < changed ? page + 1 : null)) return false;
        if (JSON.stringify(await sheet.range(range(page)).getValues()) !== JSON.stringify(payload))
          return false;
      }
      return true;
    };
    const writeMarkers = (length: number) =>
      book.transaction({}, async (tx) => {
        const sheet = tx.getSheetById(data.id)!;
        for (let page = 0; page < length; page++)
          await sheet.range(`B${address(page)}`).setValues([[page + 1]]);
      });
    try {
      await book.transaction({}, async (tx) => {
        const sheet = tx.getSheetById(data.id)!;
        for (let page = 0; page < pageCount; page++)
          await sheet.range(range(page)).setValues(payload);
      });
      await totals().setValues([[211]]);
      if (!(await book.undo())) throw new Error('Missing independent redo entry');
      const before = await inspect();
      const revision = book.revision;
      const error = await writeMarkers(pageCount).then(
        () => 'accepted',
        (error: { code: string; message: string }) => ({
          code: error.code,
          message: error.message,
        }),
      );
      const revisionPreserved = book.revision === revision;
      const sameAfterRejection = (await inspect()) === before;
      await book.close();
      book = await openWorkbook(id, { database });
      const sameAfterReopen = (await inspect()) === before;
      const dataPreserved = await verify(0);
      const recovered = await book.verifyHistory();
      const redo = await book.redo();
      const summaryRestored = await totals().getValues();
      const undo = await book.undo();
      await writeMarkers(pageCount - 1);
      const smallerAccepted = await verify(pageCount - 1);
      const undoSmaller = await book.undo();
      const smallerUndone = await verify(0);
      return {
        error,
        revisionPreserved,
        sameAfterRejection,
        sameAfterReopen,
        dataPreserved,
        recovered,
        redo,
        summaryRestored,
        undo,
        smallerAccepted,
        undoSmaller,
        smallerUndone,
      };
    } finally {
      db.close();
      await book.deleteStorage();
    }
  }, core);
  expect(result).toMatchObject({
    error: {
      code: 'LIMIT_EXCEEDED',
      message: 'Change exceeds the 32 MiB undo budget; import as a new workbook',
    },
    revisionPreserved: true,
    sameAfterRejection: true,
    sameAfterReopen: true,
    dataPreserved: true,
    recovered: { undoEntries: 1, redoEntries: 1 },
    redo: true,
    summaryRestored: [[211]],
    undo: true,
    smallerAccepted: true,
    undoSmaller: true,
    smallerUndone: true,
  });
});
