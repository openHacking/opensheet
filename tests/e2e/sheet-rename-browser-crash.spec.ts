import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const oldName = 'Rates 2024';
const newName = "Tarifs d'été";
const qualified = (name: string) => `'${name.replaceAll("'", "''")}'!`;

for (const phase of ['page-committed', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`worksheet rename recovers across a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, workerPath, phase, oldName, newName }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `sheet-rename-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const middle = BLOCK_ROWS + 1;
        const last = 2 * BLOCK_ROWS + 1;
        const book = await createWorkbook(
          {
            sheets: [
              { name: oldName, rows: last, columns: 2 },
              { name: 'Summary', rows: 2, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [rates, summary] = book.getSheets();
        const qualifier = `'${oldName}'!`;
        await rates.range('A1').setValues([[7]]);
        await rates.range(`A${last}`).setValues([[5]]);
        await book.setNamedRanges([
          {
            id: 'rate-quota',
            name: 'Quota',
            scopeSheetId: rates.id,
            target: { sheetId: rates.id, range: rates.range('A1').bounds },
          },
        ]);
        await book.transaction({}, async (tx) => {
          const source = tx.getSheetById(rates.id)!;
          const overview = tx.getSheetById(summary.id)!;
          await source.range('B1').setFormulas([['(A1*2)']]);
          await source.range(`B${middle}`).setFormulas([[`(${qualifier}$A$1+3)`]]);
          await source.range(`B${last}`).setFormulas([[`(${qualifier}Quota+A${last})`]]);
          await overview
            .range('A1:B1')
            .setFormulas([[`SUM(${qualifier}B${middle}:B${last})`, `${qualifier}Quota`]]);
          await overview.range('B2').setFormulas([[`"${oldName}!"`]]);
          await overview.range('A2').setValues([[3]]);
        });
        const rule = `(A2<${qualifier}Quota)`;
        await summary.setValidationRules([
          {
            id: 'quota-limit',
            range: summary.range('A2').bounds,
            rule: { kind: 'formula', expression: rule, policy: 'reject', allowBlank: false },
          },
        ]);
        await summary.setConditionalFormats([
          {
            id: 'quota-style',
            range: summary.range('A2').bounds,
            condition: { kind: 'formula', expression: rule },
            style: { bold: true },
            stopIfTrue: false,
          },
        ]);
        await rates.range('A2').setValues([[11]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await book.renameSheet(rates.id, newName);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
          const rename = book.renameSheet(rates.id, newName).then(() => 'acknowledged');
          if ((await Promise.race([rename, boundary])) !== phase)
            throw new Error('Rename acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          middle,
          last,
          sheetIds: [rates.id, summary.id],
          revision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, workerPath: headCrashWorker, phase, oldName, newName },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const afterCrash = (await crashableBrowser.launch()).pages()[0];
    await afterCrash.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const recovered = await afterCrash.evaluate(
      async ({ core, storageModule, database, id, last, committed, newName }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [rates, summary] = book.getSheets();
          const state = async () => ({
            sheetIds: book.getSheets().map((sheet) => sheet.id),
            name: rates.name,
            names: await book.getNamedRanges(),
            ratesFormulas: await rates.range(`B1:B${last}`).getFormulas(),
            ratesValues: await rates.range(`B1:B${last}`).getValues(),
            summaryFormulas: await summary.range('A1:B2').getFormulas(),
            summaryValues: await summary.range('A1:B2').getValues(),
            validation: (await summary.getValidationRules())[0].rule,
            condition: (await summary.getConditionalFormats())[0].condition,
            styles: await summary.getConditionalStyles('A2'),
          });
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const initial = await state();
          const invalid = await summary
            .range('A2')
            .setValues([[8]])
            .then(
              () => null,
              (error: { code: string }) => error.code,
            );
          let restoredBranch;
          if (!committed) {
            const redo = await book.redo();
            const value = await rates.range('A2').getValues();
            const undo = await book.undo();
            restoredBranch = { redo, value, undo };
            await book.renameSheet(rates.id, newName);
          }
          const renamed = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          const redone = await state();
          return {
            staged,
            raw,
            bytes,
            audit,
            initial,
            invalid,
            restoredBranch,
            renamed,
            undo,
            undone,
            redo,
            redone,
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
        newName,
      },
    );

    const { middle, last, sheetIds, revision } = checkpoint;
    const expected = (name: string) => {
      const prefix = qualified(name);
      const rule = `(A2<${prefix}Quota)`;
      return {
        sheetIds,
        name,
        names: [
          {
            id: 'rate-quota',
            name: 'Quota',
            scopeSheetId: sheetIds[0],
            target: {
              sheetId: sheetIds[0],
              range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
            },
          },
        ],
        ratesFormulas: Array.from({ length: last }, (_, row) => [
          row === 0
            ? '(A1*2)'
            : row === middle - 1
              ? `(${prefix}$A$1+3)`
              : row === last - 1
                ? `(${prefix}Quota+A${last})`
                : null,
        ]),
        ratesValues: Array.from({ length: last }, (_, row) => [
          row === 0 ? 14 : row === middle - 1 ? 10 : row === last - 1 ? 12 : null,
        ]),
        summaryFormulas: [
          [`SUM(${prefix}B${middle}:B${last})`, `${prefix}Quota`],
          [null, `"${oldName}!"`],
        ],
        summaryValues: [
          [22, 7],
          [3, `${oldName}!`],
        ],
        validation: { kind: 'formula', expression: rule, policy: 'reject', allowBlank: false },
        condition: { kind: 'formula', expression: rule },
        styles: [{ bold: true }],
      };
    };
    const before = expected(oldName);
    const after = expected(newName);
    expect(recovered.initial).toEqual(committed ? after : before);
    expect(recovered.invalid).toBe('VALIDATION_REJECTED');
    expect(recovered.audit).toMatchObject({
      revision: revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.renamed).toEqual(after);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(before);
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(after);
    expect(recovered.extraRedo).toBe(false);
    if (committed) expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
    else {
      expect(recovered.staged.head).toEqual(checkpoint.prior.head);
      const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
      const added = recovered.staged.records.filter(([key]) => !priorKeys.has(key));
      const stagedFormulas = added
        .filter(([, bytes]) => bytes[0] === 1)
        .flatMap(([, bytes]) =>
          Array.from(decodeBlock(Uint8Array.from(bytes.slice(1))).records(true), (cell) =>
            cell.input.type === 'formula' ? cell.input.expression : null,
          ),
        );
      const rewrittenPages = [
        after.ratesFormulas[middle - 1][0],
        after.ratesFormulas[last - 1][0],
        after.summaryFormulas[0][0],
      ].filter((formula) => stagedFormulas.includes(formula));
      if (phase === 'page-committed') {
        expect(added).toHaveLength(2);
        expect(added.every(([, bytes]) => bytes[0] === 1)).toBe(true);
        expect(rewrittenPages.length).toBeGreaterThanOrEqual(1);
        expect(rewrittenPages.length).toBeLessThan(3);
      } else expect(rewrittenPages).toHaveLength(3);
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.restoredBranch).toEqual({ redo: true, value: [[11]], undo: true });
    }
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
