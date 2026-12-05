import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const selection = 'AF64:AG65';
const formula = `SUM(Data!${selection})`;

const cases = [
  ['merge', 'page-committed'],
  ['merge', 'before-commit'],
  ['merge', 'before-ack'],
  ['merge', 'after-ack'],
  ['unmerge', 'before-commit'],
  ['unmerge', 'before-ack'],
  ['unmerge', 'after-ack'],
] as const;

for (const [operation, phase] of cases) {
  test(`a browser crash ${phase} of a cross-page ${operation} recovers geometry and data`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, storageModule, workerPath, phase, selection, formula, operation }) => {
        const { BLOCK_ROWS, BLOCK_COLUMNS, createWorkbook }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${core}/index.ts`);
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `merge-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows: BLOCK_ROWS + 1, columns: BLOCK_COLUMNS + 1 },
              { name: 'Totals', rows: 1, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, totals] = book.getSheets();
        const target = data.range(selection);
        await target.setValues([
          [7, 11],
          [13, 0],
        ]);
        await target.setStyle({ bold: true });
        await data.range('AG65').setFormulas([['AF65+4']]);
        await data.range('AG65').setNote('Keep this note');
        await data.range('AE64').setValues([['neighbor']]);
        await totals.range('A1').setFormulas([[formula]]);
        if (operation === 'unmerge') await target.merge({ discardCoveredValues: true });
        await totals.range('B1').setValues([[99]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        const change = () =>
          operation === 'merge' ? target.merge({ discardCoveredValues: true }) : target.unmerge();
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await change();
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          if ((await Promise.race([change().then(() => 'acknowledged'), boundary])) !== phase)
            throw new Error(`${operation} acknowledged before the crash boundary`);
        }
        return {
          database,
          id: book.id,
          bounds: target.bounds,
          prior,
          revision,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, workerPath: headCrashWorker, phase, selection, formula, operation },
    );
    expect(saved.observed).toBe(saved.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const result = await reopened.evaluate(
      async ({ core, storageModule, database, id, selection, committed, operation }) => {
        const { openWorkbook, BLOCK_ROWS, BLOCK_COLUMNS }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${core}/index.ts`);
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const [data, totals] = book.getSheets();
          const target = data.range(selection);
          const marker = totals.range('B1');
          const read = async () => ({
            merges: book.sheetData(data.id).merges,
            values: await target.getValues(),
            note: await data.range('AG65').getNotes(),
            coveredFormula: await data.range('AG65').getFormulas(),
            neighbor: await data.range('AE64').getValues(),
            summaryFormula: await totals.range('A1').getFormulas(),
            total: await totals.range('A1').getValues(),
            coveredStyle: book.getStyle(
              (await book.getCell(data.id, BLOCK_ROWS, BLOCK_COLUMNS))?.styleId,
            ),
          });
          const initial = await read();
          let branch;
          if (!committed) {
            const redo = await book.redo();
            const value = await marker.getValues();
            const undo = await book.undo();
            branch = { redo, value, undo };
            if (operation === 'merge') await target.merge({ discardCoveredValues: true });
            else await target.unmerge();
          }
          const changed = await read();
          const undo = await book.undo();
          const undone = await read();
          const redo = await book.redo();
          const redone = await read();
          const oldBranch = await book.redo();
          if (operation === 'merge') await target.unmerge();
          return {
            raw,
            staged,
            bytes,
            audit,
            readOnly: book.isReadOnly,
            initial,
            branch,
            changed,
            undo,
            undone,
            redo,
            redone,
            oldBranch,
            unmerged: await read(),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        database: saved.database,
        id: saved.id,
        selection,
        committed,
        operation,
      },
    );
    const original = {
      merges: [],
      values: [
        [7, 11],
        [13, 17],
      ],
      note: [['Keep this note']],
      coveredFormula: [['AF65+4']],
      neighbor: [['neighbor']],
      summaryFormula: [[formula]],
      total: [[48]],
      coveredStyle: { bold: true },
    };
    const merged = {
      ...original,
      merges: [saved.bounds],
      values: [
        [7, null],
        [null, null],
      ],
      coveredFormula: [[null]],
      total: [[7]],
    };
    const unmerged = { ...merged, merges: [] };
    const before = operation === 'merge' ? original : merged;
    const after = operation === 'merge' ? merged : unmerged;
    expect(result.initial).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      undoEntries: 6 + Number(operation === 'unmerge') + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.readOnly).toBe(false);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.raw.scratch).toEqual([]);
    expect(result.changed).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.oldBranch).toBe(false);
    expect(result.unmerged).toEqual(unmerged);
    if (operation === 'unmerge') {
      const pageRecords = (records: typeof result.raw.records) =>
        records.filter(([, bytes]) => bytes[0] === 1);
      const previousPages = pageRecords(saved.prior.records);
      const branchPages = previousPages.filter(([, bytes]) => {
        const marker = decodeBlock(Uint8Array.from(bytes.slice(1))).cell(1)?.input;
        return marker?.type === 'number' && marker.value === 99;
      });
      expect(branchPages).toHaveLength(1);
      const [branchPage] = branchPages;
      const withoutBranch = (pages: typeof previousPages) =>
        pages.filter(([key]) => key !== branchPage[0]);
      const stagedPages = pageRecords(result.staged.records);
      expect(committed ? withoutBranch(stagedPages) : stagedPages).toEqual(
        committed ? withoutBranch(previousPages) : previousPages,
      );
      expect(pageRecords(result.raw.records)).toEqual(
        committed ? withoutBranch(previousPages) : previousPages,
      );
    }
    if (committed) {
      expect(result.raw.head).not.toEqual(saved.prior.head);
      if (phase === 'after-ack') expect(result.raw).toEqual(saved.acknowledged);
    } else {
      expect(result.branch).toEqual({ redo: true, value: [[99]], undo: true });
      expect(result.staged.head).toEqual(saved.prior.head);
      const priorKeys = new Set(saved.prior.records.map(([key]) => key));
      const pages = result.staged.records
        .filter(([key, bytes]) => bytes[0] === 1 && !priorKeys.has(key))
        .map(([, bytes]) => decodeBlock(Uint8Array.from(bytes.slice(1))));
      const coordinates = pages.map(({ row, column }) => `${row}/${column}`).sort();
      expect(coordinates).toHaveLength(
        operation === 'unmerge' ? 0 : phase === 'page-committed' ? 2 : 3,
      );
      const coveredCoordinates = ['0/1', '1/0', '1/1'];
      expect(new Set(coordinates).size).toBe(coordinates.length);
      for (const coordinate of coordinates) expect(coveredCoordinates).toContain(coordinate);
      for (const page of pages) {
        const records = [...page.records()];
        expect(records).toHaveLength(1);
        expect(records[0]).toMatchObject({ input: { type: 'blank' }, styleId: expect.any(String) });
        if (page.row === 1 && page.column === 1) expect(records[0].note).toBe('Keep this note');
      }
      expect(result.raw).toEqual(saved.prior);
    }
  });
}
