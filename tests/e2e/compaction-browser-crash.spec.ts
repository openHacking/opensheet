import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { holdCompactionWorker } from './compaction-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

for (const phase of ['before-commit', 'after-commit'] as const) {
  test(`whole-browser crash ${phase} of compaction recovers the page and ledger`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdCompactionWorker(page, core);
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, phase }) => {
        const { Workbook, createWorkbookFile } = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = 'compaction-browser-crash-' + crypto.randomUUID();
        const worker = new Worker(`/compaction-test.worker.js?fault=${phase}`, { type: 'module' });
        const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 64, columns: 2 }] });
        const book = await new Workbook(file, {
          database,
          workerFactory: () => worker,
          onCompactionTiming: () => {},
        }).ready();
        const sheet = book.getSheets()[0];
        const values = Array.from({ length: 64 }, (_, row) => [`row-${row}-${'x'.repeat(1024)}`]);
        await sheet.range('A1:A64').setValues(values);
        await sheet.range('B1').setValues([[9]]);
        if (!(await book.undo())) throw new Error('Could not seed redo history');
        const saved = await readCompactionStorage(database, book.id);

        const boundary = await new Promise<{ phase: string; key: string }>((resolve, reject) => {
          let released = 0;
          const release = () => {
            if (++released > 16) {
              reject(new Error('No compaction publication boundary reached'));
              return;
            }
            worker.postMessage({ compactionTest: 'release' });
          };
          worker.addEventListener('message', ({ data }) => {
            if (data.compactionBoundary) {
              resolve(data.compactionBoundary);
            } else if (data.compactionTest === 'release' && !data.released) {
              reject(new Error('No pending compaction'));
            } else if (data.compactionTiming) {
              if (data.compactionTiming.failed || data.compactionTiming.recordsRewritten)
                reject(new Error('Compaction settled before the crash boundary'));
              else release();
            }
          });
          release();
        });
        return { database, id: book.id, revision: book.revision, saved, boundary };
      },
      { core, storageModule, phase },
    );
    expect(checkpoint.boundary.phase).toBe(phase);
    expect(
      checkpoint.saved.records.find(([key]) => key === checkpoint.boundary.key)?.[1].slice(0, 4),
    ).toEqual([1, 79, 83, 80]);
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await holdCompactionWorker(reopened, core);
    await reopened.goto('/');
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id }) => {
        const { openWorkbook } = await import(/* @vite-ignore */ `${core}/index.ts`);
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const raw = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, {
          database,
          workerFactory: () => new Worker('/compaction-test.worker.js', { type: 'module' }),
        });
        try {
          const sheet = book.getSheets()[0];
          const values = await sheet.range('A1:A64').getValues();
          const validValues =
            values.length === 64 &&
            values.every(
              (row: unknown[], i: number) =>
                row.length === 1 && row[0] === `row-${i}-${'x'.repeat(1024)}`,
            );
          const view = {
            revision: book.revision,
            bytes: (await book.storageStats()).bytes,
            canUndo: book.canUndo,
            canRedo: book.canRedo,
            readOnly: book.isReadOnly,
          };
          const beforeRedo = (await sheet.range('B1').getValues())[0][0];
          const redo = await book.redo();
          const afterRedo = (await sheet.range('B1').getValues())[0][0];
          const undo = await book.undo();
          const afterUndo = (await sheet.range('B1').getValues())[0][0];
          return { raw, view, validValues, beforeRedo, redo, afterRedo, undo, afterUndo };
        } finally {
          await book.close();
        }
      },
      { core, storageModule, database: checkpoint.database, id: checkpoint.id },
    );
    expect(recovered.view).toEqual({
      revision: checkpoint.revision,
      bytes: recovered.raw.charged,
      canUndo: true,
      canRedo: true,
      readOnly: false,
    });
    expect(recovered).toMatchObject({
      validValues: true,
      beforeRedo: null,
      redo: true,
      afterRedo: 9,
      undo: true,
      afterUndo: null,
    });
    expect(recovered.raw.head).toEqual(checkpoint.saved.head);
    expect(recovered.raw.scratch).toEqual(checkpoint.saved.scratch);
    if (phase === 'before-commit') {
      expect(JSON.stringify(recovered.raw) === JSON.stringify(checkpoint.saved)).toBe(true);
    } else {
      type Entries = typeof recovered.raw.records;
      const keys = (entries: Entries) => entries.map(([key]) => key);
      expect(keys(recovered.raw.records)).toEqual(keys(checkpoint.saved.records));
      expect(keys(recovered.raw.sizes)).toEqual(keys(checkpoint.saved.sizes));
      const changed = (entries: Entries, saved: Entries) =>
        entries.filter(([, bytes], i) => JSON.stringify(bytes) !== JSON.stringify(saved[i][1]));
      expect(
        changed(recovered.raw.records, checkpoint.saved.records).map(([key, bytes]) => [
          key,
          bytes.slice(0, 4),
        ]),
      ).toEqual([[checkpoint.boundary.key, [1, 79, 83, 71]]]);
      expect(keys(changed(recovered.raw.sizes, checkpoint.saved.sizes))).toEqual([
        checkpoint.boundary.key,
      ]);
      expect(recovered.raw.charged).toBeLessThan(checkpoint.saved.charged);
    }
  });
}
