import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const proposedValues = [-11, -22, -33];

for (const phase of ['pending-warning', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`a browser crash at ${phase} of validation approval restores the durable state`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'confirmValidationWarning');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, workerPath, phase, proposedValues }) => {
        const { BLOCK_ROWS, Workbook, createWorkbookFile }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${core}/index.ts`);
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const rows = BLOCK_ROWS * 2 + 1;
        const database = 'validation-warning-crash-' + crypto.randomUUID();
        const worker = new Worker(workerPath, { type: 'module' });
        const file = createWorkbookFile({
          sheets: [
            { name: 'Data', rows, columns: 1 },
            { name: 'Summary', rows: 1, columns: 2 },
          ],
        });
        const book = await new Workbook(file, { database, workerFactory: () => worker }).ready();
        const [data, summary] = book.getSheets();
        const area = data.range(`A1:A${rows}`);
        const rule = {
          id: 'nonnegative',
          range: area.bounds,
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: true, policy: 'warn' },
        } as const;
        await data.setValidationRules([rule]);
        await book.transaction({ label: 'seed data and summary' }, async (tx) => {
          const [cells, totals] = tx.getSheets();
          await cells
            .range(area.address)
            .setValues(Array.from({ length: rows }, (_, i) => [i + 1]));
          await totals.range('B1').setValues([[5]]);
          await totals.range('A1').setFormulas([[`SUM(Data!A1:A${rows})+B1`]]);
        });
        await summary.range('B1').setValues([[90]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        const details = await book
          .transaction({ label: 'reviewed adjustment' }, async (tx) => {
            const [cells, totals] = tx.getSheets();
            for (const [index, value] of proposedValues.entries())
              await cells.range(`A${index * BLOCK_ROWS + 1}`).setValues([[value]]);
            await totals.range('B1').setValues([[17]]);
          })
          .then(
            () => {
              throw new Error('An unapproved warning was committed');
            },
            (error: import('@opensheetjs/core').OpenSheetError) => {
              if (error.code !== 'VALIDATION_WARNING') throw error;
              return error.details as import('@opensheetjs/core').ValidationWarningDetails;
            },
          );
        const approval = details.approval;
        if (!approval) throw new Error('Missing approval token');
        const pending = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          const commit = await book.confirmValidationWarning(approval);
          if (commit?.revision !== revision + 1 || commit.commands.length !== 4)
            throw new Error('Expected acknowledgement for all four writes');
          acknowledged = await readCompactionStorage(database, book.id);
        } else if (phase !== 'pending-warning') {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          const early = book.confirmValidationWarning(approval).then(() => 'acknowledged');
          if ((await Promise.race([early, boundary])) !== phase)
            throw new Error('Approval acknowledged before its crash boundary');
        }
        return {
          database,
          id: book.id,
          rows,
          blockRows: BLOCK_ROWS,
          dataId: data.id,
          rule,
          details,
          approval,
          revision,
          prior,
          pending,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, workerPath: headCrashWorker, phase, proposedValues },
    );
    expect(checkpoint.details).toMatchObject({
      revision: checkpoint.revision,
      warnings: proposedValues.length,
      truncated: false,
    });
    expect(checkpoint.details.details).toEqual(
      proposedValues.map((_, index) => ({
        sheetId: checkpoint.dataId,
        row: index * checkpoint.blockRows,
        column: 0,
        ruleId: checkpoint.rule.id,
      })),
    );
    expect(checkpoint.pending).toEqual(checkpoint.prior);
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const { database, id, rows, blockRows, approval } = checkpoint;
    const recovered = await reopened.evaluate(
      async ({
        core,
        storageModule,
        database,
        id,
        rows,
        blockRows,
        approval,
        proposedValues,
        committed,
      }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const book = await openWorkbook(id, { database });
        try {
          const [data, summary] = book.getSheets();
          const read = async () => ({
            values: await data.range(`A1:A${rows}`).getValues(),
            totals: await summary.range('A1:B1').getValues(),
          });
          const expired = await book.confirmValidationWarning(approval).then(
            () => 'accepted',
            (error: { code: string }) => error.code,
          );
          const initial = await read();
          const rules = await data.getValidationRules();
          const audit = await book.verifyHistory();
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const canWrite = !book.isReadOnly;
          const undo = await book.undo();
          const undone = await read();
          const redo = await book.redo();
          const redone = await read();
          const replay = await book.redo();
          const branch = await read();
          if (replay) await book.undo();
          let retried: Awaited<ReturnType<typeof read>> | undefined;
          let renewed = false;
          if (!committed) {
            const token = await book
              .transaction({ label: 'reviewed adjustment' }, async (tx) => {
                const [cells, totals] = tx.getSheets();
                for (const [index, value] of proposedValues.entries())
                  await cells.range(`A${index * blockRows + 1}`).setValues([[value]]);
                await totals.range('B1').setValues([[17]]);
              })
              .then(
                () => {
                  throw new Error('An unapproved retry was committed');
                },
                (error: import('@opensheetjs/core').OpenSheetError) => {
                  if (error.code !== 'VALIDATION_WARNING') throw error;
                  return (error.details as import('@opensheetjs/core').ValidationWarningDetails)
                    .approval;
                },
              );
            if (!token) throw new Error('Retry did not offer a new approval');
            renewed = token !== approval;
            await book.confirmValidationWarning(token);
            retried = await read();
          }
          return {
            expired,
            initial,
            rules,
            audit,
            raw,
            bytes,
            canWrite,
            undo,
            undone,
            redo,
            redone,
            replay,
            branch,
            renewed,
            retried,
          };
        } finally {
          await book.close();
        }
      },
      { core, storageModule, database, id, rows, blockRows, approval, proposedValues, committed },
    );
    const baseline = Array.from({ length: rows }, (_, row) => [row + 1]);
    const changed = baseline.map(([value], row) => [
      row % blockRows === 0 ? proposedValues[row / blockRows] : value,
    ]);
    const result = (values: number[][], extra: number) => ({
      values,
      totals: [[values.reduce((sum, [value]) => sum + value, extra), extra]],
    });
    const original = result(baseline, 5);
    const approved = result(changed, 17);
    expect(recovered.expired).toBe('REVISION_CONFLICT');
    expect(recovered.initial).toEqual(committed ? approved : original);
    expect(recovered.rules).toEqual([checkpoint.rule]);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      undoEntries: committed ? 3 : 2,
      redoEntries: committed ? 0 : 1,
    });
    expect(recovered.canWrite).toBe(true);
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(
      committed ? original : { values: baseline.map(() => [null]), totals: [[null, null]] },
    );
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(recovered.initial);
    expect(recovered.replay).toBe(!committed);
    expect(recovered.branch).toEqual(committed ? approved : result(baseline, 90));
    if (committed) expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
    else {
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.renewed).toBe(true);
      expect(recovered.retried).toEqual(approved);
    }
    if (checkpoint.acknowledged) expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
