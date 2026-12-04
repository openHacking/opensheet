import { expect, test } from '@playwright/test';
import type { CommandEnvelope } from '@opensheetjs/core';

for (const mode of ['acknowledged', 'queued', 'approved'] as const) {
  test(`command retries distinguish signed zero after ${mode} submission`, async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ url, mode }) => {
        const { createWorkbookFile, OpenSheetError }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ url);
        const app = window.opensheet;
        await app.load(createWorkbookFile({ sheets: [{ name: 'Sheet', rows: 3, columns: 2 }] }));
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        const target = sheet.range('A1');
        if (mode === 'approved') {
          await sheet.setValidationRules([
            {
              id: 'positive',
              range: target.bounds,
              rule: { kind: 'number', operator: 'gt', first: 1, allowBlank: true, policy: 'warn' },
            },
          ]);
        }
        const revision = book.revision;
        const command = (value: number): CommandEnvelope => ({
          protocolVersion: 1,
          commandId: 'signed-zero',
          workbookId: book.id,
          baseRevision: revision,
          type: 'core.cells.set',
          payload: {
            sheetId: sheet.id,
            cells: [{ row: 0, column: 0, input: { type: 'number', value } }],
          },
        });
        const code = (operation: Promise<unknown>) =>
          operation.then(
            () => 'accepted',
            (error: { code?: string }) => error.code,
          );
        let first, retry, conflict;
        if (mode === 'queued') {
          [first, retry, conflict] = await Promise.all([
            book.execute(command(-0)),
            book.execute(command(-0)),
            code(book.execute(command(0))),
          ]);
        } else {
          if (mode === 'approved') {
            try {
              await book.execute(command(-0));
              throw new Error('Expected a validation warning');
            } catch (error) {
              if (!(error instanceof OpenSheetError) || error.code !== 'VALIDATION_WARNING')
                throw error;
              const { approval } = error.details as { approval: string };
              first = await book.confirmValidationWarning(approval);
            }
          } else first = await book.execute(command(-0));
          retry = await book.execute(command(-0));
          conflict = await code(book.execute(command(0)));
        }
        const observed = book.revision;
        const pending = book.persistenceState.pending;
        const [[saved]] = await target.getValues();
        await app.open(book.id);
        const reopened = app.getWorkbook();
        const [[reloaded]] = await reopened.getSheets()[0].range('A1').getValues();
        await reopened.undo();
        const undone = await reopened.getSheets()[0].range('A1').getValues();
        return {
          revision,
          observed,
          pending,
          first: first?.revision,
          retry: retry?.revision,
          conflict,
          storedNegativeZero: Object.is(saved, -0),
          reopenedNegativeZero: Object.is(reloaded, -0),
          undone,
        };
      },
      { url: `/@fs${process.cwd()}/packages/core/src/index.ts`, mode },
    );
    expect(result).toEqual({
      revision: result.revision,
      observed: result.revision + 1,
      pending: 0,
      first: result.revision + 1,
      retry: result.revision + 1,
      conflict: 'INVALID_ARGUMENT',
      storedNegativeZero: true,
      reopenedNegativeZero: true,
      undone: [[null]],
    });
  });
}

test('caller mutation of a returned commit does not poison retry results or cache accounting', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(createWorkbookFile({ sheets: [{ name: 'Sheet', rows: 3, columns: 2 }] }));
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    const command = {
      protocolVersion: 1 as const,
      commandId: 'isolated-retry',
      workbookId: book.id,
      baseRevision: book.revision,
      type: 'core.cells.set',
      payload: {
        sheetId: sheet.id,
        cells: [{ row: 0, column: 0, input: { type: 'number', value: 7 } }],
      },
    };
    const first = (await book.execute(command))!;
    const expected = structuredClone(first);
    const bytes = book.stats.viewportCacheBytes;
    first.revision = 987654;
    first.commands[0].payload = { altered: 'x'.repeat(1000000) };
    first.changedRanges.length = 0;
    const second = (await book.execute(command))!;
    const secondMatches = JSON.stringify(second) === JSON.stringify(expected);
    second.commands.length = 0;
    second.changedRanges[0].startRow = 999;
    const third = await book.execute(command);
    return {
      secondMatches,
      thirdMatches: JSON.stringify(third) === JSON.stringify(expected),
      revision: book.revision,
      expectedRevision: expected.revision,
      bytes,
      afterBytes: book.stats.viewportCacheBytes,
      values: await sheet.range('A1').getValues(),
    };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result).toEqual({
    secondMatches: true,
    thirdMatches: true,
    revision: result.expectedRevision,
    expectedRevision: result.expectedRevision,
    bytes: result.bytes,
    afterBytes: result.bytes,
    values: [[7]],
  });
});
