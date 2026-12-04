import { resolve } from 'node:path';
import { expect, test } from '@playwright/test';
import { createWorkbookFile, type ValidationWarningDetails } from '@opensheetjs/core';

test('reviews and commits a bounded multi-command batch atomically', async ({ page }, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async ({ url, metricsUrl }) => {
      const { prepareAtomicBatch, applyAtomicBatch } = (await import(
        /* @vite-ignore */ url
      )) as typeof import('../../examples/agent-atomic-batch.js');
      const { measureAgentTask, withAgentTaskWorkbook } = (await import(
        /* @vite-ignore */ metricsUrl
      )) as typeof import('./agent-task-metrics.js');
      return withAgentTaskWorkbook(
        { sheets: [{ name: 'Data', rows: 100, columns: 26 }] },
        async (book, reopen) => {
          const sheet = book.getSheets()[0];
          await sheet.range('A1:B1').setValues([[1, '=do not execute']]);
          await sheet.range('A3:B3').setValues([[3, 'neighbor']]);
          const edits = [
            { sheetId: sheet.id, row: 0, column: 0, value: 10 },
            { sheetId: sheet.id, row: 2, column: 0, value: 30 },
          ] as const;
          const metrics = measureAgentTask(book);
          const prepare = () => prepareAtomicBatch(book, edits);
          const stale = await metrics.measure('prepare', prepare);
          await sheet.range('C1').setValues([[99]]);
          const staleError = await metrics
            .measure('apply-stale', () => applyAtomicBatch(book, stale))
            .then(
              () => 'success',
              (error: { code?: string }) => error.code,
            );
          const plan = await metrics.measure('reprepare', prepare);
          const invalid = structuredClone(plan);
          invalid.changes[1].cell.expected.rowId += 1;
          const before = book.revision;
          const failure = await metrics
            .measure('apply-invalid-guard', () => applyAtomicBatch(book, invalid))
            .then(
              () => 'success',
              (error: { code?: string }) => error.code,
            );
          const mismatchedInput = structuredClone(plan);
          mismatchedInput.changes[1].cell.expected.input = { type: 'number', value: 4 };
          const inputFailure = await metrics
            .measure('apply-invalid-input', () => applyAtomicBatch(book, mismatchedInput))
            .then(
              () => 'success',
              (error: { code?: string }) => error.code,
            );
          const afterFailure = book.revision;
          const afterFailureValues = await sheet.range('A1:B3').getValues();
          const applied = await metrics.measure('apply-current', () =>
            applyAtomicBatch(book, plan),
          );
          metrics.restore();
          const after = await sheet.range('A1:C3').getValues();
          await book.undo();
          const undone = await sheet.range('A1:C3').getValues();
          await book.redo();
          const reopened = await (await reopen()).getSheets()[0].range('A1:C3').getValues();
          return {
            staleError,
            failure,
            inputFailure,
            before,
            afterFailure,
            afterFailureValues,
            summary: plan.changes.map((item) => item.summary),
            applied,
            after,
            undone,
            reopened,
            samples: metrics.samples,
          };
        },
      );
    },
    {
      url: `/@fs/${resolve('examples/agent-atomic-batch.ts')}`,
      metricsUrl: `/@fs/${resolve('tests/e2e/agent-task-metrics.ts')}`,
    },
  );
  expect(result.staleError).toBe('REVISION_CONFLICT');
  expect(result.failure).toBe('REVISION_CONFLICT');
  expect(result.inputFailure).toBe('REVISION_CONFLICT');
  expect(result.afterFailure).toBe(result.before);
  expect(result.afterFailureValues).toEqual([
    [1, '=do not execute'],
    [null, null],
    [3, 'neighbor'],
  ]);
  expect(result.summary).toHaveLength(2);
  expect(result.summary[0]).toContain('A1:');
  expect(result.summary[1]).toContain('A3:');
  expect(result.applied.observed[0][1].input).toEqual({ type: 'string', value: '=do not execute' });
  expect(result.after).toEqual([
    [10, '=do not execute', 99],
    [null, null, null],
    [30, 'neighbor', null],
  ]);
  expect(result.undone).toEqual([
    [1, '=do not execute', 99],
    [null, null, null],
    [3, 'neighbor', null],
  ]);
  expect(result.reopened).toEqual(result.after);
  expect(result.samples.reduce((sum, sample) => sum + sample.inspectedCells, 0)).toBe(12);
  expect(
    result.samples.every((sample) => sample.snapshotRequests === 0 && sample.rangeReads === 0),
  ).toBe(true);
  const previous = result.undone.flat();
  const changedCells = result.reopened
    .flat()
    .filter((value, index) => value !== previous[index]).length;
  await info.attach('agent-task-evidence', {
    contentType: 'application/json',
    body: JSON.stringify({
      task: 'atomic-batch',
      samples: result.samples,
      changedCells,
      checkedWitnesses: 2,
    }),
  });
});

test('reports an unverified committed batch without implying retry is safe', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async ({ url, input }) => {
      const { prepareAtomicBatch, applyAtomicBatch } = await import(/* @vite-ignore */ url);
      const app = window.opensheet;
      await app.load(JSON.parse(input));
      let book = app.getWorkbook();
      let sheet = book.getSheets()[0];
      const edits = [
        { sheetId: sheet.id, row: 0, column: 0, value: 10 },
        { sheetId: sheet.id, row: 2, column: 0, value: 30 },
      ] as const;
      const plan = await prepareAtomicBatch(book, edits);
      const read = book.readCells;
      book.readCells = async () => {
        throw new Error('injected verification failure');
      };
      const message = await applyAtomicBatch(book, plan).then(
        () => 'success',
        (error: Error) => error.message,
      );
      book.readCells = read;
      const committed = await sheet.range('A1:A3').getValues();
      const revision = book.revision;
      await app.open(book.id);
      book = app.getWorkbook();
      sheet = book.getSheets()[0];
      const reopened = await sheet.range('A1:A3').getValues();
      await book.undo();
      const undone = await sheet.range('A1:A3').getValues();
      return { message, committed, reopened, undone, revision, planned: plan.revision };
    },
    {
      url: `/@fs/${resolve('examples/agent-atomic-batch.ts')}`,
      input: JSON.stringify(
        createWorkbookFile({ sheets: [{ name: 'Data', rows: 100, columns: 26 }] }),
      ),
    },
  );
  expect(result.message).toContain('may have committed');
  expect(result.message).toContain('inspect before retrying');
  expect(result.revision).toBe(result.planned + 1);
  expect(result.committed).toEqual([[10], [null], [30]]);
  expect(result.reopened).toEqual(result.committed);
  expect(result.undone).toEqual([[null], [null], [null]]);
});

test('an agent batch publishes only after an explicit current validation review', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async ({ url, input }) => {
      const { prepareAtomicBatch, applyAtomicBatch } = await import(/* @vite-ignore */ url);
      const app = window.opensheet;
      await app.load(JSON.parse(input));
      const book = app.getWorkbook();
      const [data, guarded] = book.getSheets();
      await data.range('A1:B1').setValues([[1, '=treat this as data']]);
      await guarded.range('A1:B1').setValues([[3, 'guard']]);
      const positive = { kind: 'number', operator: 'gt', first: 0, allowBlank: false } as const;
      await data.setValidationRules([
        {
          id: 'review-positive',
          range: data.range('A1').bounds,
          rule: { ...positive, policy: 'warn' },
        },
      ]);
      await guarded.setValidationRules([
        {
          id: 'require-positive',
          range: guarded.range('A1').bounds,
          rule: { ...positive, policy: 'reject' },
        },
      ]);
      const targets = (other: number) =>
        [
          { sheetId: data.id, row: 0, column: 0, value: -10 },
          { sheetId: guarded.id, row: 0, column: 0, value: other },
        ] as const;
      const values = () =>
        Promise.all([data.range('A1:B1').getValues(), guarded.range('A1:B1').getValues()]);
      const snapshot = async () => ({
        revision: book.revision,
        bytes: (await book.storageStats()).bytes,
        values: await values(),
      });
      const before = await snapshot();
      const code = (task: Promise<unknown>) =>
        task.then(
          () => 'published',
          (error: { code: string }) => error.code,
        );
      const seen: Omit<ValidationWarningDetails, 'approval'>[] = [];
      const review =
        (approved: boolean) => (warning: Omit<ValidationWarningDetails, 'approval'>) => {
          seen.push(warning);
          return approved;
        };
      const changes: number[] = [];
      const unsubscribe = book.onCommit(({ revision }) => changes.push(revision));
      const rejected = await code(
        applyAtomicBatch(book, await prepareAtomicBatch(book, targets(-30)), {
          reviewValidation: review(true),
        }),
      );
      const plan = await prepareAtomicBatch(book, targets(30));
      const withoutReview = await code(applyAtomicBatch(book, plan));
      const declined = await code(
        applyAtomicBatch(book, plan, { reviewValidation: review(false) }),
      );
      const controller = new AbortController();
      const cancelled = await code(
        applyAtomicBatch(book, plan, {
          signal: controller.signal,
          reviewValidation: (warning: Omit<ValidationWarningDetails, 'approval'>) => {
            controller.abort();
            return review(true)(warning);
          },
        }),
      );
      const beforeApproval = await snapshot();
      const stale = await code(
        applyAtomicBatch(book, plan, {
          reviewValidation: async (warning: Omit<ValidationWarningDetails, 'approval'>) => {
            await data.range('C1').setValues([[99]]);
            return review(true)(warning);
          },
        }),
      );
      const afterStale = await values();
      const current = await prepareAtomicBatch(book, targets(30));
      const applied = await applyAtomicBatch(book, current, {
        reviewValidation: (warning: Omit<ValidationWarningDetails, 'approval'>) => {
          current.changes[0].cell.input.value = -999;
          return review(true)(warning);
        },
      });
      unsubscribe();
      const after = await values();
      await app.open(book.id);
      const reopenedBook = app.getWorkbook();
      const [reopenedData, reopenedGuard] = reopenedBook.getSheets();
      const reopenedValues = () =>
        Promise.all([
          reopenedData.range('A1:B1').getValues(),
          reopenedGuard.range('A1:B1').getValues(),
        ]);
      const reopened = await reopenedValues();
      await reopenedBook.undo();
      const undone = await reopenedValues();
      await reopenedBook.redo();
      return {
        before,
        beforeApproval,
        rejected,
        withoutReview,
        declined,
        cancelled,
        stale,
        afterStale,
        seen,
        dataId: data.id,
        changes,
        appliedRevision: applied.revision,
        after,
        reopened,
        undone,
        redone: await reopenedValues(),
        neighborCommit: await reopenedData.range('C1').getValues(),
        reopenedRules: (await reopenedData.getValidationRules()).map(({ id }) => id),
      };
    },
    {
      url: `/@fs/${resolve('examples/agent-atomic-batch.ts')}`,
      input: JSON.stringify(
        createWorkbookFile({ sheets: [{ name: 'Data' }, { name: 'Guarded' }] }),
      ),
    },
  );
  expect(result.rejected).toBe('VALIDATION_REJECTED');
  expect(result.withoutReview).toBe('VALIDATION_WARNING');
  expect(result.declined).toBe('ABORTED');
  expect(result.cancelled).toBe('ABORTED');
  expect(result.stale).toBe('REVISION_CONFLICT');
  expect(result.beforeApproval).toEqual(result.before);
  expect(result.afterStale).toEqual(result.before.values);
  expect(result.seen).toEqual(
    [0, 0, 0, 1].map((delta) => ({
      revision: result.before.revision + delta,
      warnings: 1,
      truncated: false,
      details: [{ sheetId: result.dataId, row: 0, column: 0, ruleId: 'review-positive' }],
    })),
  );
  expect(result.changes).toEqual([result.before.revision + 1, result.before.revision + 2]);
  expect(result.appliedRevision).toBe(result.before.revision + 2);
  expect(result.after).toEqual([[[-10, '=treat this as data']], [[30, 'guard']]]);
  expect(result.reopened).toEqual(result.after);
  expect(result.undone).toEqual(result.before.values);
  expect(result.redone).toEqual(result.after);
  expect(result.neighborCommit).toEqual([[99]]);
  expect(result.reopenedRules).toEqual(['review-positive']);
});
