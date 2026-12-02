import { expect, test } from '@playwright/test';
import { createWorkbookFile, type ValidationWarningDetails } from '@opensheetjs/core';

test('formula bar recovers a declined draft and only commits the approved formula', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const revision = await page.evaluate(
    async (file) => {
      const app = window.opensheet;
      await app.load(JSON.parse(file));
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1').setValues([[1]]);
      await sheet.setValidationRules([
        {
          id: 'nonnegative',
          range: sheet.range('A1').bounds,
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: false, policy: 'warn' },
        },
      ]);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
      return book.revision;
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Data' }] })),
  );
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  const review = page.getByRole('dialog', { name: 'Review validation warnings' });
  const read = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const range = book.getSheets()[0].range('A1');
      return {
        revision: book.revision,
        input: (await range.getInputs())[0][0],
        value: (await range.getValues())[0][0],
      };
    });
  await formula.fill('=-2');
  await formula.press('Enter');
  await expect(review).toContainText('Data!A1 · nonnegative');
  const original = { revision, input: { type: 'number', value: 1 }, value: 1 };
  expect(await read()).toEqual(original);
  await review.getByRole('button', { name: 'Cancel', exact: true }).click();
  const recovery = page.getByRole('region', { name: 'Unconfirmed formula bar drafts' });
  await expect(recovery.getByLabel('Unconfirmed draft from Data!A1')).toHaveValue('=-2');
  expect(await read()).toEqual(original);
  await recovery.getByRole('button', { name: 'Dismiss draft from Data!A1' }).click();
  await formula.fill('=-3');
  await formula.press('Enter');
  await review.getByRole('button', { name: 'Save anyway' }).click();
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBe(revision + 1);
  expect(await read()).toEqual({
    revision: revision + 1,
    input: { type: 'formula', expression: '-3' },
    value: -3,
  });
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await read()).value).toBe(1);
});

test('approves only the pending revision and command, while hard rejects stay atomic', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      const book = app.getWorkbook();
      const [warn, reject] = book.getSheets();
      const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
      await warn.setValidationRules([
        {
          id: 'minimum',
          range,
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: true, policy: 'warn' },
        },
      ]);
      await reject.setValidationRules([
        {
          id: 'strict',
          range,
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: true, policy: 'reject' },
        },
      ]);
      const capture = (pending: Promise<unknown>) =>
        pending.then(
          () => ({ code: 'accepted', details: undefined }),
          (error: { code: string; details?: ValidationWarningDetails }) => ({
            code: error.code,
            details: error.details,
          }),
        );
      const before = book.revision;
      const bytes = (await book.storageStats()).bytes;
      const rejected = await capture(
        book.transaction({}, async (tx) => {
          const [one, two] = tx.getSheets();
          await one.range('A1').setValues([[-2]]);
          await two.range('A1').setValues([[-3]]);
        }),
      );
      book.acknowledgePersistenceFailure();
      const first = await capture(warn.range('A1').setValues([[-1]]));
      const afterWarning = {
        revision: book.revision,
        bytes: (await book.storageStats()).bytes,
        warn: await warn.range('A1').getValues(),
        reject: await reject.range('A1').getValues(),
        persistence: book.persistenceState.state,
      };
      await reject.range('B1').setValues([[7]]);
      const expired = await capture(book.confirmValidationWarning(first.details!.approval!));
      const input = {
        protocolVersion: 1 as const,
        commandId: 'edited-warning',
        workbookId: book.id,
        baseRevision: book.revision,
        type: 'core.cells.set',
        payload: {
          sheetId: warn.id,
          cells: [{ row: 0, column: 0, input: { type: 'number', value: -4 } }],
        },
      };
      const next = await capture(book.execute(input));
      const token = next.details!.approval!;
      const cancelled = await capture(
        book.confirmValidationWarning(token, { signal: AbortSignal.abort() }),
      );
      const committed = await book.confirmValidationWarning(token);
      const replayed = await book.execute(input);
      const consumed = await capture(book.confirmValidationWarning(token));
      const value = await warn.range('A1').getValues();
      await book.undo();
      const undone = await warn.range('A1').getValues();
      await book.redo();
      const redone = await warn.range('A1').getValues();
      let callbackRuns = 0;
      const batch = await capture(
        book.transaction({ label: 'approval batch' }, async (tx) => {
          callbackRuns++;
          const [one, two] = tx.getSheets();
          await one.range('A1').setValues([[-6]]);
          await two.range('A1').setValues([[6]]);
        }),
      );
      const pendingBatchValue = await reject.range('A1').getValues();
      const batchCommit = await book.confirmValidationWarning(batch.details!.approval!);
      const savedBatch = {
        warned: await warn.range('A1').getValues(),
        other: await reject.range('A1').getValues(),
        source: batchCommit?.source,
        callbackRuns,
      };
      return {
        before,
        bytes,
        afterWarning,
        rejected,
        first,
        expired,
        cancelled,
        consumed,
        committed,
        replayed,
        value,
        undone,
        redone,
        pendingBatchValue,
        savedBatch,
        warnId: warn.id,
        rejectId: reject.id,
      };
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Warnings' }, { name: 'Rejections' }] })),
  );
  expect(result.rejected).toMatchObject({
    code: 'VALIDATION_REJECTED',
    details: { sheetId: result.rejectId, rejected: 1 },
  });
  expect(result.rejected.details?.approval).toBeUndefined();
  expect(result.first).toMatchObject({
    code: 'VALIDATION_WARNING',
    details: {
      revision: result.before,
      warnings: 1,
      truncated: false,
      approval: expect.any(String),
      details: [{ sheetId: result.warnId, row: 0, column: 0, ruleId: 'minimum' }],
    },
  });
  expect(result.afterWarning).toEqual({
    revision: result.before,
    bytes: result.bytes,
    warn: [[null]],
    reject: [[null]],
    persistence: 'saved',
  });
  expect(result.expired.code).toBe('REVISION_CONFLICT');
  expect(result.cancelled.code).toBe('ABORTED');
  expect(result.consumed.code).toBe('REVISION_CONFLICT');
  expect(result.committed).toMatchObject({
    commandId: 'edited-warning',
    revision: result.before + 2,
  });
  expect(result.replayed).toEqual(result.committed);
  expect(result.value).toEqual([[-4]]);
  expect(result.undone).toEqual([[null]]);
  expect(result.redone).toEqual(result.value);
  expect(result.pendingBatchValue).toEqual([[null]]);
  expect(result.savedBatch).toEqual({
    warned: [[-6]],
    other: [[6]],
    source: 'approval batch',
    callbackRuns: 1,
  });
});

test('requires another review when only unlisted warning positions change', async ({ page }) => {
  await page.route(/\/engine\.worker\.[jt]s\?.*worker_file/, async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        `
let instant = Date.UTC(2024, 0, 1);
Date.now = () => instant;
self.addEventListener('message', (event) => {
  if (typeof event.data?.testClock === 'number') {
    event.stopImmediatePropagation();
    instant = event.data.testClock;
  }
}, true);
` + (await response.text()),
    });
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1:A34').setValues(Array.from({ length: 34 }, () => [1]));
      await sheet.range('B33:B34').setValues([[1], [2]]);
      await sheet.setValidationRules([
        {
          id: 'clock',
          range: { startRow: 0, endRow: 34, startColumn: 0, endColumn: 1 },
          rule: {
            kind: 'formula',
            expression: 'OR(A1=1,B1=DAY(TODAY()))',
            allowBlank: false,
            policy: 'warn',
          },
        },
      ]);
      const ready = book.revision;
      const warning = (pending: Promise<unknown>) =>
        pending.then(
          () => {
            throw new Error('Expected validation warning');
          },
          (error: { code: string; details: ValidationWarningDetails }) => {
            if (error.code !== 'VALIDATION_WARNING') throw error;
            return error.details;
          },
        );
      const first = await warning(
        sheet.range('A1:A34').setValues(Array.from({ length: 34 }, () => [0])),
      );
      const worker = (book as unknown as { worker: Worker }).worker;
      worker.postMessage({ testClock: Date.UTC(2024, 0, 2) });
      const second = await warning(book.confirmValidationWarning(first.approval!));
      const blocked = book.revision;
      const after = await book.confirmValidationWarning(second.approval!);
      return { first, second, ready, blocked, committed: after?.revision };
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Clock' }] })),
  );
  expect(result.first).toMatchObject({
    warnings: 33,
    truncated: true,
    approval: expect.any(String),
  });
  expect(result.first.details).toHaveLength(32);
  expect(result.second).toEqual({ ...result.first, approval: expect.any(String) });
  expect(result.second.approval).not.toBe(result.first.approval);
  expect(result.blocked).toBe(result.ready);
  expect(result.committed).toBe(result.ready + 1);
});

test('reviews newly invalid values without repeating existing warnings', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (path) => {
    const { createWorkbook, openWorkbook } = (await import(
      /* @vite-ignore */ path
    )) as typeof import('../../packages/core/src/index.js');
    const database = `existing-validation-warnings-${crypto.randomUUID()}`;
    let book = await createWorkbook(
      { sheets: [{ name: 'Data' }, { name: 'Inputs' }] },
      { database },
    );
    const review = async (pending: Promise<unknown>) => {
      try {
        await pending;
        throw new Error('Expected validation warning');
      } catch (error) {
        const { code, details } = error as { code?: string; details: ValidationWarningDetails };
        if (code !== 'VALIDATION_WARNING') throw error;
        return details;
      }
    };
    const violations = (result: ValidationWarningDetails) =>
      result.details.map(({ row, column, ruleId }) => [row, column, ruleId]);
    try {
      const [data, inputs] = book.getSheets();
      await inputs.range('A1').setValues([[10]]);
      await data.range('A1:B2').setValues([
        [5, 50],
        [7, null],
      ]);
      const minimum = {
        id: 'minimum',
        range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
        rule: { kind: 'number', operator: 'gte', first: 0, policy: 'warn', allowBlank: true },
      } as const;
      const dependent = {
        id: 'dependency',
        range: { startRow: 0, endRow: 1, startColumn: 1, endColumn: 2 },
        rule: { kind: 'formula', expression: 'Inputs!$A$1>=10', policy: 'warn', allowBlank: false },
      } as const;
      await data.setValidationRules([minimum, dependent]);
      const first = await review(data.range('A1').setValues([[-1]]));
      await book.confirmValidationWarning(first.approval!);
      // An unrelated edit and a write of the same calculated invalid value can commit.
      await inputs.range('B1').setValues([[8]]);
      await data.range('A1').setValues([[-1]]);
      const additional = await review(data.range('A2').setValues([[-1]]));
      const overwritten = await review(data.range('A1').setValues([[-2]]));
      const revisedRule = await review(
        data.setValidationRules([{ ...minimum, rule: { ...minimum.rule, first: 1 } }, dependent]),
      );
      const changedDependency = await review(inputs.range('A1').setValues([[9]]));
      await book.confirmValidationWarning(changedDependency.approval!);
      await inputs.range('A1').setValues([[8]]);
      // Stable cell identities keep the old violations when their coordinates move.
      await data.insertRows(0);
      const moved = await data.range('A2:B2').getValues();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { database });
      const [reopened, reopenedInputs] = book.getSheets();
      await reopenedInputs.range('B2').setValues([[17]]);
      const rejectedPaste = await review(reopened.range('A2:A3').setValues([[-1], [-1]]));
      await book.undo();
      await book.redo();
      const afterHistory = await reopenedInputs.range('B2').getValues();
      await reopenedInputs.range('A1').setValues([[10]]);
      const breaksAgain = await review(reopenedInputs.range('A1').setValues([[8]]));
      return {
        first: violations(first),
        additional: violations(additional),
        overwritten: violations(overwritten),
        revisedRule: violations(revisedRule),
        changedDependency: violations(changedDependency),
        moved,
        rejectedPaste: violations(rejectedPaste),
        afterHistory,
        breaksAgain: violations(breaksAgain),
        committed: await reopened.range('A2:B3').getValues(),
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result).toEqual({
    first: [[0, 0, 'minimum']],
    additional: [[1, 0, 'minimum']],
    overwritten: [[0, 0, 'minimum']],
    revisedRule: [[0, 0, 'minimum']],
    changedDependency: [[0, 1, 'dependency']],
    moved: [[-1, 50]],
    rejectedPaste: [[2, 0, 'minimum']],
    afterHistory: [[17]],
    breaksAgain: [[1, 1, 'dependency']],
    committed: [
      [-1, 50],
      [7, null],
    ],
  });
});

test('in-cell editing retains a warned value until Save anyway is chosen', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      const sheet = app.getWorkbook().getSheets()[0];
      const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
      await sheet.setValidationRules([
        {
          id: 'positive',
          range,
          rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: true, policy: 'warn' },
        },
      ]);
      app.selection.set({ sheetId: sheet.id, ...range });
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Data' }] })),
  );
  const read = () =>
    page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues());
  await page.getByRole('grid', { name: 'Spreadsheet' }).focus();
  await page.keyboard.type('-5');
  await page.getByRole('textbox', { name: 'Edit cell' }).press('Enter');
  const recovery = page.getByRole('region', { name: 'Unconfirmed cell drafts' });
  await expect(recovery.getByLabel('Validation warning for Data!A1')).toHaveValue('-5');
  expect(await read()).toEqual([[null]]);
  await recovery.getByRole('button', { name: 'Save draft from Data!A1 anyway' }).press('Enter');
  await expect(recovery).toBeHidden();
  expect(await read()).toEqual([[-5]]);
});
