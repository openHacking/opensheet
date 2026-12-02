import { expect, test } from '@playwright/test';
import type { ValidationEntry } from '../../packages/core/src/index.js';

test('worksheet rules and cell edits commit atomically and survive history and reopen', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (path) => {
    const { Workbook, createWorkbookFile, openWorkbook } = (await import(
      /* @vite-ignore */ path
    )) as typeof import('../../packages/core/src/index.js');
    const database = `validation-rules-${crypto.randomUUID()}`;
    const file = createWorkbookFile({ sheets: [{ name: 'Data' }, { name: 'Rates' }] });
    file.sheets[1].id = 'hasOwnProperty';
    let book = await new Workbook(file, { database }).ready();
    const code = (work: Promise<unknown>) =>
      work.then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
    try {
      const [sheet, rates] = book.getSheets();
      await rates.range('A1').setValues([[10]]);
      await sheet.range('A1').setFormulas([['Rates!A1*2']]);
      const rule = {
        id: 'minimum',
        range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
        rule: { kind: 'number', operator: 'gte', first: 30, allowBlank: false, policy: 'reject' },
      } satisfies ValidationEntry;
      const before = book.revision;
      const invalidExisting = await code(sheet.setValidationRules([rule]));
      const duplicate = await code(sheet.setValidationRules([rule, rule]));
      const badRange = await code(
        sheet.setValidationRules([
          { ...rule, range: { ...rule.range, endRow: sheet.rowCount + 1 } },
        ]),
      );
      const beforeInstall = { revision: book.revision, rules: await sheet.getValidationRules() };
      const stagedRead = await book.transaction({}, async (tx) => {
        const [data, source] = tx.getSheets();
        await data.setValidationRules([rule]);
        const committedRules = await data.getValidationRules();
        await source.range('A1').setValues([[15]]);
        return committedRules;
      });
      const installed = await sheet.getValidationRules();
      installed[0].range.startRow = 1;
      const detached = await sheet.getValidationRules();
      const installRevision = book.revision;
      const dependentReject = await code(rates.range('A1').setValues([[14]]));
      const rejectedBatch = await code(
        book.transaction({}, async (tx) => {
          const [data, source] = tx.getSheets();
          await source.range('A1').setValues([[25]]);
          await data.setValidationRules([{ ...rule, rule: { ...rule.rule, first: 60 } }]);
        }),
      );
      const afterRejection = {
        unchangedRevision: book.revision === installRevision,
        value: await sheet.range('A1').getValues(),
        rules: await sheet.getValidationRules(),
      };
      await book.undo();
      const undone = {
        value: await sheet.range('A1').getValues(),
        rules: await sheet.getValidationRules(),
      };
      await book.redo();
      const replacement: ValidationEntry = {
        ...rule,
        id: 'cap',
        rule: {
          kind: 'number',
          operator: 'lte',
          first: 30,
          allowBlank: false,
          policy: 'reject',
        },
      };
      const commit = await book.execute({
        protocolVersion: 1,
        workbookId: book.id,
        commandId: 'set-cap',
        baseRevision: book.revision,
        type: 'core.sheet.validation',
        payload: { sheetId: sheet.id, rules: [replacement] },
      });
      await sheet.insertRows(0);
      const shifted = await sheet.getValidationRules();
      await book.undo();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { database });
      const [reopened, reopenedRates] = book.getSheets();
      const reopenedRules = await reopened.getValidationRules();
      const rulesOnRates = await reopenedRates.getValidationRules();
      const replacementEnforced = await code(reopenedRates.range('A1').setValues([[16]]));
      await reopened.setValidationRules([]);
      const cleared = await reopened.getValidationRules();
      const exported = await book.toJSON();
      await book.undo();
      const restored = await reopened.getValidationRules();
      const protectedExport = await code(book.toJSON());
      await book.redo();
      const writeAfterClear = await code(reopenedRates.range('A1').setValues([[16]]));
      return {
        before,
        invalidExisting,
        duplicate,
        badRange,
        beforeInstall,
        stagedRead,
        detached,
        installRevision,
        dependentReject,
        rejectedBatch,
        afterRejection,
        undone,
        commandId: commit?.commandId,
        shifted,
        reopenedRules,
        rulesOnRates,
        replacementEnforced,
        cleared,
        exportVersion: exported.schemaVersion,
        restored,
        protectedExport,
        writeAfterClear,
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  const rule = {
    id: 'minimum',
    range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
    rule: { kind: 'number', operator: 'gte', first: 30, allowBlank: false, policy: 'reject' },
  };
  const replacement = { ...rule, id: 'cap', rule: { ...rule.rule, operator: 'lte' } };
  expect(result).toEqual({
    before: result.before,
    invalidExisting: 'VALIDATION_REJECTED',
    duplicate: 'INVALID_ARGUMENT',
    badRange: 'INVALID_ARGUMENT',
    beforeInstall: { revision: result.before, rules: [] },
    stagedRead: [],
    detached: [rule],
    installRevision: result.before + 1,
    dependentReject: 'VALIDATION_REJECTED',
    rejectedBatch: 'VALIDATION_REJECTED',
    afterRejection: { unchangedRevision: true, value: [[30]], rules: [rule] },
    undone: { value: [[20]], rules: [] },
    commandId: 'set-cap',
    shifted: [{ ...replacement, range: { ...replacement.range, startRow: 1, endRow: 2 } }],
    reopenedRules: [replacement],
    rulesOnRates: [],
    replacementEnforced: 'VALIDATION_REJECTED',
    cleared: [],
    exportVersion: 3,
    restored: [replacement],
    protectedExport: 'UNSUPPORTED_FEATURE',
    writeAfterClear: 'accepted',
  });
});
