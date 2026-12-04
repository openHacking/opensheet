import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

for (const phase of ['before-commit', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash ${phase} of a name rewrite recovers formulas and rules`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, phase, workerPath }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = 'name-browser-crash-' + crypto.randomUUID();
        const worker = new Worker(workerPath, { type: 'module' });
        const last = 2 * BLOCK_ROWS + 1;
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows: last, columns: 2 },
              { name: 'Summary', rows: 1, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, summary] = book.getSheets();
        await data.range('A1:A2').setValues([[7], [3]]);
        await book.setNamedRanges([
          {
            id: 'global-units',
            name: 'Units',
            scopeSheetId: null,
            target: { sheetId: data.id, range: data.range('A1').bounds },
          },
          {
            id: 'local-units',
            name: 'Units',
            scopeSheetId: summary.id,
            target: { sheetId: data.id, range: data.range('A2').bounds },
          },
        ]);
        await book.transaction({}, async (tx) => {
          const staged = tx.getSheetById(data.id)!;
          for (const row of [1, BLOCK_ROWS + 1, last])
            await staged.range(`B${row}`).setFormulas([['Units']]);
          await tx
            .getSheetById(summary.id)!
            .range('A1')
            .setFormulas([[`(Data!B${last}+Units)`]]);
        });
        await data.setValidationRules([
          {
            id: 'under-limit',
            range: data.range('A2').bounds,
            rule: {
              kind: 'formula',
              expression: '(A2<Units)',
              policy: 'reject',
              allowBlank: false,
            },
          },
        ]);
        await data.setConditionalFormats([
          {
            id: 'under-limit-style',
            range: data.range('A2').bounds,
            condition: { kind: 'formula', expression: '(A2<Units)' },
            style: { bold: true },
            stopIfTrue: false,
          },
        ]);
        await summary.range('B1').setValues([[11]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await book.renameNamedRange('global-units', 'Quantity');
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const early = book
            .renameNamedRange('global-units', 'Quantity')
            .then(() => 'acknowledged');
          if ((await Promise.race([early, boundary])) !== phase)
            throw new Error('Rename acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          last,
          revision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, phase, workerPath: headCrashWorker },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const pageAfter = (await crashableBrowser.launch()).pages()[0];
    await pageAfter.goto('/');
    const committed = phase !== 'before-commit';
    const recovered = await pageAfter.evaluate(
      async ({ core, storageModule, database, id, last, committed }) => {
        const { BLOCK_ROWS, openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const rawBeforeOpen = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [data, summary] = book.getSheets();
          const respectRules = () =>
            data
              .range('A2')
              .setValues([[8]])
              .then(
                () => 'accepted',
                (error: { code?: string }) => error.code,
              );
          const state = async () => ({
            names: await book.getNamedRanges(),
            formulas: await data.range(`B1:B${last}`).getFormulas(),
            values: await data.range(`B1:B${last}`).getValues(),
            summaryFormula: await summary.range('A1').getFormulas(),
            summary: await summary.range('A1:B1').getValues(),
            validation: (await data.getValidationRules())[0].rule,
            condition: (await data.getConditionalFormats())[0].condition,
            style: (await data.getConditionalStyles('A2'))[0],
          });
          const raw = await readCompactionStorage(database, id);
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          const initial = await state();
          const rejected = await respectRules();
          let recoveredBranch;
          if (!committed) {
            const redo = await book.redo();
            const marker = await summary.range('B1').getValues();
            const undo = await book.undo();
            recoveredBranch = { redo, marker, undo };
            await book.renameNamedRange('global-units', 'Quantity');
          }
          const renamed = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          return {
            rawBeforeOpen,
            raw,
            audit,
            bytes,
            blockRows: BLOCK_ROWS,
            sheets: [data.id, summary.id],
            initial,
            rejected,
            recoveredBranch,
            renamed,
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
      {
        core,
        storageModule,
        database: checkpoint.database,
        id: checkpoint.id,
        last: checkpoint.last,
        committed,
      },
    );
    const [dataId, summaryId] = recovered.sheets;
    const expected = (name: string) => ({
      names: [
        {
          id: 'global-units',
          name,
          scopeSheetId: null,
          target: {
            sheetId: dataId,
            range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
          },
        },
        {
          id: 'local-units',
          name: 'Units',
          scopeSheetId: summaryId,
          target: {
            sheetId: dataId,
            range: { startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 },
          },
        },
      ],
      formulas: Array.from({ length: checkpoint.last }, (_, row) => [
        row % recovered.blockRows === 0 ? name : null,
      ]),
      values: Array.from({ length: checkpoint.last }, (_, row) => [
        row % recovered.blockRows === 0 ? 7 : null,
      ]),
      summaryFormula: [[`(Data!B${checkpoint.last}+Units)`]],
      summary: [[10, null]],
      validation: {
        kind: 'formula',
        expression: `(A2<${name})`,
        allowBlank: false,
        policy: 'reject',
      },
      condition: { kind: 'formula', expression: `(A2<${name})` },
      style: { bold: true },
    });
    expect(recovered.initial).toEqual(expected(committed ? 'Quantity' : 'Units'));
    expect(recovered.rejected).toBe('VALIDATION_REJECTED');
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.renamed).toEqual(expected('Quantity'));
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(expected('Units'));
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(expected('Quantity'));
    expect(recovered.extraRedo).toBe(false);
    if (committed) {
      expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
    } else {
      expect(recovered.rawBeforeOpen.head).toEqual(checkpoint.prior.head);
      const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
      expect(
        recovered.rawBeforeOpen.records.filter(([key]) => !priorKeys.has(key)).length,
      ).toBeGreaterThanOrEqual(3);
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.recoveredBranch).toEqual({ redo: true, marker: [[11]], undo: true });
    }
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
