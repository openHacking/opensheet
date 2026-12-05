import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const references = ['Data!A64', 'Data!A66', 'SUM(Data!A65:A67)', 'SUM(Data!A63:A67)'];
const phases = ['page-committed', 'before-commit', 'before-ack', 'after-ack'] as const;
const cases = (['deleteRows', 'insertRows'] as const).flatMap((operation) =>
  phases.map((phase) => ({ operation, phase })),
);

for (const { operation, phase } of cases) {
  test(`${operation} across a storage boundary recovers from a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, phase, workerPath, references, operation }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `row-axis-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows: BLOCK_ROWS + 3, columns: 3 },
              { name: 'Summary', rows: BLOCK_ROWS + 1, columns: 4 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, summary] = book.getSheets();
        const editAt = BLOCK_ROWS - 1;
        await data.range('A63:A67').setValues([[3], [5], [7], [11], [17]]);
        await data.range('A66').setNote('Keep this note');
        await data.range('B67').setFormulas([['A66']]);
        await data.range('B66:C66').merge();
        await data.setRowHeight(65, 36);
        await data.setRowHidden(66, true);
        await book.setNamedRanges([
          {
            id: 'tail',
            name: 'Tail',
            scopeSheetId: null,
            target: { sheetId: data.id, range: data.range('A65:A67').bounds },
          },
        ]);
        await summary.range('A1:D1').setFormulas([references]);
        await summary.range('A65').setFormulas([['Data!A67']]);
        await summary.range('A2').setValues([[91]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const prior = await readCompactionStorage(database, book.id);
        const revision = book.revision;
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await data[operation](editAt, 2);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          const edit = data[operation](editAt, 2).then(() => 'acknowledged');
          if ((await Promise.race([edit, boundary])) !== phase)
            throw new Error(`${operation} acknowledged before the crash boundary`);
        }
        return {
          database,
          id: book.id,
          sheetId: data.id,
          revision,
          prior,
          acknowledged,
          observed: book.revision,
          editAt,
        };
      },
      { core, storageModule, phase, workerPath: headCrashWorker, references, operation },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const { database, id, editAt } = checkpoint;
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, editAt, committed, operation }) => {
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
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          const [data, summary] = book.getSheets();
          const state = async () => {
            const { rowOrder, nextRowId, rows, merges } = book.sheetData(data.id);
            const end = rowOrder.length;
            const tail = data.range(`B${end}`);
            return {
              rowOrder,
              nextRowId,
              rows,
              merges,
              names: await book.getNamedRanges(),
              inputs: (await data.range(`A63:A${end}`).getValues()).flat(),
              note: await data.range(`A${end - 1}`).getNotes(),
              local: { formula: await tail.getFormulas(), value: await tail.getValues() },
              first: {
                formulas: (await summary.range('A1:D1').getFormulas())[0],
                values: (await summary.range('A1:D1').getValues())[0],
              },
              last: {
                formula: await summary.range('A65').getFormulas(),
                value: await summary.range('A65').getValues(),
              },
            };
          };
          const initial = await state();
          let branch;
          if (!committed) {
            const redo = await book.redo();
            const marker = await summary.range('A2').getValues();
            const undo = await book.undo();
            branch = { redo, marker, undo };
            await data[operation](editAt, 2);
          }
          const edited = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          return {
            staged,
            raw,
            audit,
            bytes,
            readOnly: book.isReadOnly,
            initial,
            branch,
            edited,
            undo,
            undone,
            redo,
            redone: await state(),
            extraRedo: await book.redo(),
          };
        } finally {
          await book.close();
        }
      },
      { core, storageModule, database, id, editAt, committed, operation },
    );
    const name = {
      id: 'tail',
      name: 'Tail',
      scopeSheetId: null,
      target: {
        sheetId: checkpoint.sheetId,
        range: { startRow: 64, endRow: 67, startColumn: 0, endColumn: 1 },
      },
    };
    const before = {
      rowOrder: Array.from({ length: 67 }, (_, i) => i),
      nextRowId: 67,
      rows: { 65: { size: 36 }, 66: { hidden: true } },
      merges: [{ startRow: 65, endRow: 66, startColumn: 1, endColumn: 3 }],
      names: [name],
      inputs: [3, 5, 7, 11, 17],
      note: [['Keep this note']],
      local: { formula: [['A66']], value: [[11]] },
      first: { formulas: references, values: [5, 11, 35, 43] },
      last: { formula: [['Data!A67']], value: [[17]] },
    };
    const deleted = {
      ...before,
      rowOrder: before.rowOrder.filter((id) => id !== editAt && id !== editAt + 1),
      merges: [{ startRow: 63, endRow: 64, startColumn: 1, endColumn: 3 }],
      names: [
        {
          ...name,
          target: {
            ...name.target,
            range: {
              ...name.target.range,
              startRow: 63,
              endRow: 65,
            },
          },
        },
      ],
      inputs: [3, 11, 17],
      local: { formula: [['A64']], value: [[11]] },
      first: {
        formulas: ['#REF!', "'Data'!A64", "SUM('Data'!A64:A65)", "SUM('Data'!A63:A65)"],
        values: [{ error: '#REF!' }, 11, 28, 31],
      },
      last: { formula: [["'Data'!A65"]], value: [[17]] },
    };
    const inserted = {
      ...before,
      rowOrder: [...before.rowOrder.slice(0, editAt), 67, 68, ...before.rowOrder.slice(editAt)],
      nextRowId: 69,
      merges: [{ startRow: 67, endRow: 68, startColumn: 1, endColumn: 3 }],
      names: [
        {
          ...name,
          target: { ...name.target, range: { ...name.target.range, startRow: 66, endRow: 69 } },
        },
      ],
      inputs: [3, null, null, 5, 7, 11, 17],
      local: { formula: [['A68']], value: [[11]] },
      first: {
        formulas: ["'Data'!A66", "'Data'!A68", "SUM('Data'!A67:A69)", "SUM('Data'!A63:A69)"],
        values: [5, 11, 35, 43],
      },
      last: { formula: [["'Data'!A69"]], value: [[17]] },
    };
    const deleting = operation === 'deleteRows';
    const after = deleting ? deleted : inserted;
    expect(recovered.initial).toEqual(committed ? after : before);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: 9 + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.readOnly).toBe(false);
    expect(recovered.edited).toEqual(after);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(before);
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(after);
    expect(recovered.extraRedo).toBe(false);
    if (committed) {
      expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
      if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
    } else {
      expect(recovered.staged.head).toEqual(checkpoint.prior.head);
      const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
      const pages = recovered.staged.records
        .filter(([key, bytes]) => bytes[0] === 1 && !priorKeys.has(key))
        .map(([, bytes]) => decodeBlock(Uint8Array.from(bytes.slice(1))));
      expect(pages).toHaveLength(phase === 'page-committed' ? 2 : deleting ? 4 : 3);
      const cells = pages.flatMap((page) => [...page.records()]);
      const scalarIds = cells
        .filter(({ input }) => input.type === 'number')
        .map(({ rowId }) => rowId);
      expect(scalarIds.sort((a, b) => a - b)).toEqual(deleting ? [62, 65, 66] : [64, 65, 66]);
      if (phase === 'before-commit') {
        const formulas = cells.flatMap(({ input }) =>
          input.type === 'formula' ? [input.expression] : [],
        );
        expect(formulas.sort()).toEqual(
          [...after.local.formula[0], ...after.first.formulas, ...after.last.formula[0]].sort(),
        );
      }
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.branch).toEqual({ redo: true, marker: [[91]], undo: true });
    }
  });
}
