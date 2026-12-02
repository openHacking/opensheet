import { expect, test } from '@playwright/test';
import { createWorkbookFile, type ValidationWarningDetails } from '@opensheetjs/core';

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
