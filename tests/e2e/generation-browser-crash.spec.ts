import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { BLOCK_ROWS } from '../../packages/core/src/block-layout.js';
import { fixtureValue } from '../../packages/core/src/engine.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const count = BLOCK_ROWS * 100 + 7;
const last = BLOCK_ROWS + 1;

for (const phase of [
  'page-committed',
  'before-commit',
  'head-committed',
  'before-ack',
  'after-ack',
] as const) {
  test(`a browser crash ${phase} of generation recovers a complete workbook`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'generate');
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, storageModule, workerPath, phase, count }) => {
        const { createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `generation-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Input', rows: 2, columns: 2 },
              { name: 'Totals', rows: 1, columns: 1 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [input, totals] = book.getSheets();
        await input.range('A1').setValues([[21]]);
        await input.range('A1').setNote('Original input');
        await book.setNamedRanges([
          {
            id: 'source-value',
            name: 'SourceValue',
            scopeSheetId: null,
            target: { sheetId: input.id, range: input.range('A1').bounds },
          },
        ]);
        await totals.range('A1').setFormulas([['SourceValue*2']]);
        await input.range('A2').setValues([[99]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await book.generate(count, undefined, { sheetName: 'Generated' });
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          const generation = book
            .generate(count, undefined, { sheetName: 'Generated' })
            .then(() => 'acknowledged');
          if ((await Promise.race([generation, boundary])) !== phase)
            throw new Error('Generation acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          sheetIds: [input.id, totals.id],
          prior,
          revision,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, workerPath: headCrashWorker, phase, count },
    );
    expect(saved.observed).toBe(saved.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'head-committed' || phase === 'before-ack' || phase === 'after-ack';
    const result = await reopened.evaluate(
      async ({ core, storageModule, database, id, count, last, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const readOnly = book.isReadOnly;
          let previous;
          if (!committed) {
            const [input, totals] = book.getSheets();
            const marker = input.range('A2');
            previous = {
              sheets: book.getSheets().map(({ id, name }) => ({ id, name })),
              names: (await book.getNamedRanges()).map(({ id }) => id),
              formula: await totals.range('A1').getFormulas(),
              total: await totals.range('A1').getValues(),
              note: await input.range('A1').getNotes(),
              beforeRedo: await marker.getValues(),
              redo: await book.redo(),
              afterRedo: await marker.getValues(),
              undo: await book.undo(),
              afterUndo: await marker.getValues(),
            };
            await book.generate(count, undefined, { sheetName: 'Generated' });
          }
          const [generated] = book.getSheets();
          return {
            staged,
            raw,
            bytes,
            audit,
            readOnly,
            previous,
            sheetIds: book.getSheets().map(({ id }) => id),
            sheetName: generated.name,
            names: await book.getNamedRanges(),
            values: (await generated.range(`A1:CV${last}`).getValues()).flat(),
            undo: await book.undo(),
            redo: await book.redo(),
          };
        } finally {
          await book.close();
        }
      },
      { core, storageModule, database: saved.database, id: saved.id, count, last, committed },
    );
    expect(result.readOnly).toBe(false);
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      undoEntries: committed ? 0 : 4,
      redoEntries: Number(!committed),
    });
    expect(result.sheetIds).toHaveLength(1);
    expect(saved.sheetIds).not.toContain(result.sheetIds[0]);
    expect(result.sheetName).toBe('Generated');
    expect(result.names).toEqual([]);
    expect(result.values).toEqual(
      Array.from({ length: last * 100 }, (_, n) => (n < count ? fixtureValue(n) : null)),
    );
    expect(result.undo).toBe(false);
    expect(result.redo).toBe(false);

    const priorKeys = new Set(saved.prior.records.map(([key]) => key));
    if (committed) {
      expect(result.audit.pageChecks).toBe(5);
      expect(result.raw.head).not.toEqual(saved.prior.head);
      expect(result.raw.records.some(([key]) => priorKeys.has(key))).toBe(false);
      if (phase === 'head-committed') {
        expect(result.staged.head).toEqual(result.raw.head);
        expect(result.staged.records.filter(([key]) => priorKeys.has(key))).toEqual(
          saved.prior.records,
        );
        expect(result.staged.records.length).toBe(result.raw.records.length + priorKeys.size);
      }
      if (phase === 'after-ack') {
        expect(result.raw.head).toEqual(saved.acknowledged?.head);
        expect(result.raw.records.map(([key]) => key)).toEqual(
          saved.acknowledged?.records.map(([key]) => key),
        );
      }
    } else {
      expect(result.staged.head).toEqual(saved.prior.head);
      const stagedPages = result.staged.records
        .filter(([key, bytes]) => bytes[0] === 1 && !priorKeys.has(key))
        .map(([, bytes]) => decodeBlock(Uint8Array.from(bytes.slice(1))));
      expect(stagedPages.map(({ row, column }) => [row, column]).sort()).toEqual(
        phase === 'page-committed'
          ? [
              [0, 0],
              [0, 1],
            ]
          : [
              [0, 0],
              [0, 1],
              [0, 2],
              [0, 3],
              [1, 0],
            ],
      );
      expect(result.raw).toEqual(saved.prior);
      expect(result.previous).toEqual({
        sheets: [
          { id: saved.sheetIds[0], name: 'Input' },
          { id: saved.sheetIds[1], name: 'Totals' },
        ],
        names: ['source-value'],
        formula: [['SourceValue*2']],
        total: [[42]],
        note: [['Original input']],
        beforeRedo: [[null]],
        redo: true,
        afterRedo: [[99]],
        undo: true,
        afterUndo: [[null]],
      });
    }
  });
}
