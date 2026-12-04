import { expect, test } from '@playwright/test';
import type { ConditionalRule, ValidationEntry, ValidationWarningDetails } from '@opensheetjs/core';

test('structural edits honor the conditional-format text budget', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (root) => {
    const core: typeof import('@opensheetjs/core') = await import(
      /* @vite-ignore */ root + '/packages/core/src/index.ts'
    );
    const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
      /* @vite-ignore */ root + '/tests/e2e/compaction-storage.ts'
    );
    const database = 'conditional-structural-text-limit';
    let book = await core.createWorkbook(
      { sheets: [{ name: 'Data', rows: 251, columns: 3 }, { name: 'Source' }] },
      { database },
    );
    const id = book.id;
    const data = (workbook = book) => workbook.getSheets()[0];
    const source = () => book.getSheets()[1];
    const formula = (name: string) => {
      const template = `AND(TRUE(),(LEN("")>0),('${name}'!$A$1=1))`;
      return template.replace('""', `"${'x'.repeat(4000 - template.length)}"`);
    };
    const rules = Array.from({ length: 250 }, (_, index) => ({
      id: `cf-${index}`,
      range: data().range(`B${index + 1}`).bounds,
      condition: { kind: 'formula', expression: formula('Source') },
      style: { bold: true },
      stopIfTrue: false,
    })) satisfies ConditionalRule[];
    const report = async (shift: number) => {
      const actual = await data().getConditionalFormats();
      return {
        name: source().name,
        rows: data().rowCount,
        count: actual.length,
        text: actual.reduce(
          (length, rule) =>
            length + (rule.condition.kind === 'formula' ? rule.condition.expression.length : 0),
          0,
        ),
        matches: actual.every(
          (rule, index) =>
            rule.id === rules[index]?.id &&
            rule.range.startRow === index + shift &&
            rule.range.endRow === index + shift + 1 &&
            rule.range.startColumn === 1 &&
            rule.range.endColumn === 2 &&
            rule.condition.kind === 'formula' &&
            rule.condition.expression === formula(source().name) &&
            rule.style.bold === true &&
            !rule.stopIfTrue,
        ),
        style: await data().getConditionalStyles(`B${1 + shift}`),
        marker: await data()
          .range(`C${65 + shift}`)
          .getValues(),
      };
    };
    const capture = async (operation: () => Promise<unknown>) => {
      try {
        await operation();
        return 'accepted';
      } catch (error) {
        return (error as { code: string }).code;
      }
    };
    const reopen = async () => {
      await book.close();
      book = await core.openWorkbook(id, { database });
    };
    try {
      await source()
        .range('A1')
        .setValues([[1]]);
      await data()
        .range('C65')
        .setValues([[7]]);
      await data().setConditionalFormats(rules);
      const initial = await report(0);
      const insert = await capture(() => data().insertRows(0));
      const rename = await capture(() => book.renameSheet(source().id, 'Target'));
      if (insert !== 'accepted' || rename !== 'accepted') return { initial, insert, rename };
      const edited = await report(1);
      const revision = book.revision;
      const raw = await readWorkbookStorage(database, id);
      const overflow = await capture(() =>
        book.transaction({}, async (tx) => {
          await data(tx)
            .range('C66')
            .setValues([[99]]);
          await tx.renameSheet(source().id, 'Targets');
        }),
      );
      const preserved = await readWorkbookStorage(database, id);
      const unchanged =
        book.revision === revision && JSON.stringify(preserved) === JSON.stringify(raw);
      await reopen();
      const reopened = await report(1);
      const undoRename = await book.undo();
      const originalName = await report(1);
      const undoInsert = await book.undo();
      const undone = await report(0);
      const redoInsert = await book.redo();
      const redoRename = await book.redo();
      const redone = await report(1);
      return {
        initial,
        insert,
        rename,
        edited,
        overflow,
        unchanged,
        reopened,
        undoRename,
        originalName,
        undoInsert,
        undone,
        redoInsert,
        redoRename,
        redone,
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}`);
  const initial = {
    name: 'Source',
    rows: 251,
    count: 250,
    text: 1_000_000,
    matches: true,
    style: [{ bold: true }],
    marker: [[7]],
  };
  const originalName = { ...initial, rows: 252 };
  const edited = { ...originalName, name: 'Target' };
  expect(result).toEqual({
    initial,
    insert: 'accepted',
    rename: 'accepted',
    edited,
    overflow: 'LIMIT_EXCEEDED',
    unchanged: true,
    reopened: edited,
    undoRename: true,
    originalName,
    undoInsert: true,
    undone: initial,
    redoInsert: true,
    redoRename: true,
    redone: edited,
  });
});

test('worksheet rule overflow rolls back staged edits without losing history', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ coreUrl, storageUrl }) => {
      const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
      const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
        /* @vite-ignore */ storageUrl
      );
      const database = 'worksheet-rule-limits';
      let book = await core.createWorkbook(
        { sheets: [{ name: 'Rules', rows: 1025, columns: 3 }] },
        { database },
      );
      const id = book.id;
      const sheet = (workbook = book) => workbook.getSheets()[0];
      // Validation counts one unit per entry and per list item in addition to the text.
      const validation = Array.from({ length: 1024 }, (_, index) => {
        const text = 'v'.repeat(index < 577 ? 973 : 972);
        return {
          id: `v-${index}`,
          range: sheet().range('A1024').bounds,
          rule: {
            kind: 'list',
            values: index === 1023 ? [text, true] : [text, true, false],
            policy: 'reject',
            allowBlank: true,
          },
        } satisfies ValidationEntry;
      });
      const conditional = Array.from({ length: 1024 }, (_, row) => {
        const text = 'c'.repeat(row < 576 ? 977 : 976);
        return {
          id: `c-${row}`,
          range: sheet().range(`B${row + 1}`).bounds,
          condition: { kind: 'text', operator: 'equals', value: text, caseSensitive: true },
          style: { bold: true },
          stopIfTrue: false,
        } satisfies ConditionalRule;
      });
      const lastValidation = validation.at(-1)!;
      const lastConditional = conditional.at(-1)!;
      const failure = (operation: Promise<unknown>) =>
        operation.then(
          () => ({ code: 'accepted', message: '' }),
          (error: { code: string; message: string; details?: unknown }) => ({
            code: error.code,
            message: error.message,
            details: error.details,
          }),
        );
      const stored = async () => {
        const raw = await readWorkbookStorage(database, id);
        if (raw.scratch.length || (await book.storageStats()).bytes !== raw.charged)
          throw new Error('Unexpected storage charge or scratch data');
        return JSON.stringify({ revision: book.revision, raw });
      };
      const canonical = (value: unknown) =>
        JSON.stringify(value, (_key, entry: unknown) =>
          entry && typeof entry === 'object' && !Array.isArray(entry)
            ? Object.fromEntries(Object.entries(entry).sort(([a], [b]) => a.localeCompare(b)))
            : entry,
        );
      const expectedValidation = canonical(validation);
      const expectedConditional = canonical(conditional);
      const inspect = async () => ({
        validation: canonical(await sheet().getValidationRules()) === expectedValidation,
        conditional: canonical(await sheet().getConditionalFormats()) === expectedConditional,
        style: await sheet().getConditionalStyles('B1024'),
        validated: await sheet().range('A1024').getValues(),
        marker: await sheet().range('C65').getValues(),
      });
      const reopen = async () => {
        await book.close();
        book = await core.openWorkbook(id, { database });
      };

      try {
        await book.transaction({}, async (tx) => {
          await sheet(tx)
            .range('A1024:B1024')
            .setValues([[true, lastConditional.condition.value]]);
          await sheet(tx).setValidationRules(validation);
          await sheet(tx).setConditionalFormats(conditional);
        });
        const accepted = await inspect();
        await sheet()
          .range('C65')
          .setValues([[7]]);
        const undone = await book.undo();
        const before = await stored();
        const tooManyValidation = await failure(
          sheet().setValidationRules([
            ...validation.map((entry) => ({ ...entry, rule: { ...entry.rule, values: ['v'] } })),
            { ...lastValidation, id: 'overflow', range: sheet().range('A1025').bounds },
          ]),
        );
        const tooManyConditional = await failure(
          sheet().setConditionalFormats([
            ...conditional.map((entry) => ({
              ...entry,
              condition: { ...entry.condition, value: 'c' },
            })),
            { ...lastConditional, id: 'overflow', range: sheet().range('B1025').bounds },
          ]),
        );
        const countPreserved = (await stored()) === before;

        const validationOverflow = await failure(
          book.transaction({}, async (tx) => {
            await sheet(tx)
              .range('C65')
              .setValues([[8]]);
            await sheet(tx).setConditionalFormats([]);
            await sheet(tx).setValidationRules([
              ...validation.slice(0, -1),
              {
                ...lastValidation,
                rule: {
                  ...lastValidation.rule,
                  values: [`${lastValidation.rule.values[0]}v`, true],
                },
              },
            ]);
          }),
        );
        const validationPreserved = (await stored()) === before;
        const conditionalOverflow = await failure(
          book.transaction({}, async (tx) => {
            await sheet(tx)
              .range('C65')
              .setValues([[9]]);
            await sheet(tx).setValidationRules([]);
            await sheet(tx).setConditionalFormats([
              ...conditional.slice(0, -1),
              {
                ...lastConditional,
                condition: {
                  ...lastConditional.condition,
                  value: `${lastConditional.condition.value}c`,
                },
              },
            ]);
          }),
        );
        const conditionalPreserved = (await stored()) === before;
        await reopen();
        const recovered = await inspect();
        const reopenPreserved = (await stored()) === before;
        const redone = await book.redo();
        const enforced = await failure(
          sheet()
            .range('A1024')
            .setValues([[false]]),
        );
        const final = await inspect();
        return {
          accepted,
          undone,
          tooManyValidation,
          tooManyConditional,
          countPreserved,
          validationOverflow,
          validationPreserved,
          conditionalOverflow,
          conditionalPreserved,
          recovered,
          reopenPreserved,
          redone,
          enforced,
          final,
        };
      } finally {
        await book.deleteStorage();
      }
    },
    {
      coreUrl: `/@fs${process.cwd()}/packages/core/src/index.ts`,
      storageUrl: `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`,
    },
  );
  const accepted = {
    validation: true,
    conditional: true,
    style: [{ bold: true }],
    validated: [[true]],
    marker: [[null]],
  };
  expect(result).toMatchObject({
    accepted,
    undone: true,
    tooManyValidation: {
      code: 'INVALID_ARGUMENT',
      message: 'Invalid core.sheet.validation payload',
    },
    tooManyConditional: {
      code: 'INVALID_ARGUMENT',
      message: 'Invalid core.sheet.conditionalFormats payload',
    },
    countPreserved: true,
    validationOverflow: { code: 'LIMIT_EXCEEDED', message: 'Validation work budget exceeded' },
    validationPreserved: true,
    conditionalOverflow: {
      code: 'LIMIT_EXCEEDED',
      message: 'Conditional formatting text budget exceeded',
    },
    conditionalPreserved: true,
    recovered: accepted,
    reopenPreserved: true,
    redone: true,
    enforced: {
      code: 'VALIDATION_REJECTED',
      details: { details: [{ row: 1023, column: 0, ruleId: 'v-1023', policy: 'reject' }] },
    },
    final: { ...accepted, marker: [[7]] },
  });
});

test('disjoint worksheet rules at the count limit can validate and approve edits', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
    const database = 'disjoint-validation-rules';
    let book = await core.createWorkbook(
      { sheets: [{ name: 'Data', rows: 1024, columns: 1 }] },
      { database },
    );
    const id = book.id;
    const data = () => book.getSheets()[0];
    const rules = Array.from(
      { length: 1024 },
      (_, index) =>
        ({
          id: `minimum-${index + 1}`,
          range: data().range(`A${index + 1}`).bounds,
          rule: { kind: 'number', operator: 'gte', first: 0, policy: 'warn', allowBlank: true },
        }) satisfies ValidationEntry,
    );
    const values = Array.from({ length: rules.length }, (_, index) => [index + 1]);
    const range = () => data().range('A1:A1024');
    try {
      await data().setValidationRules(rules.slice().reverse());
      await range().setValues(values);
      const before = book.revision;
      const dense = await data()
        .setValidationRules(
          rules.map((rule) => ({
            ...rule,
            range: range().bounds,
          })),
        )
        .then(
          () => {
            throw new Error('Expected the overlapping rules to exceed the work budget');
          },
          (error: { code: string; message: string }) => ({
            code: error.code,
            message: error.message,
          }),
        );
      const densePreserved = book.revision === before;
      const changed = values.map(([value], index) => [
        index === 0 || index === 1023 ? -value : value,
      ]);
      const warning = await range()
        .setValues(changed)
        .then(
          () => {
            throw new Error('Expected a validation warning');
          },
          (error: { code?: string; details: ValidationWarningDetails }) => {
            if (error.code !== 'VALIDATION_WARNING') throw error;
            return error.details;
          },
        );
      const rejectedRevision = book.revision;
      const unchanged = JSON.stringify(await range().getValues()) === JSON.stringify(values);
      await book.confirmValidationWarning(warning.approval!);
      const committedRevision = book.revision;
      const committed = JSON.stringify(await range().getValues()) === JSON.stringify(changed);
      const undone = await book.undo();
      const restored = JSON.stringify(await range().getValues()) === JSON.stringify(values);
      await book.close();
      book = await core.openWorkbook(id, { database });
      const redone = await book.redo();
      return {
        before,
        dense,
        densePreserved,
        rejectedRevision,
        committedRevision,
        unchanged,
        committed,
        undone,
        restored,
        redone,
        recovered: JSON.stringify(await range().getValues()) === JSON.stringify(changed),
        rules: (await data().getValidationRules()).length,
        warnings: warning.warnings,
        details: warning.details.map(({ row, column, ruleId }) => ({ row, column, ruleId })),
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result).toMatchObject({
    dense: { code: 'LIMIT_EXCEEDED', message: 'Validation candidate work exceeded' },
    densePreserved: true,
    rejectedRevision: result.before,
    committedRevision: result.before + 1,
    unchanged: true,
    committed: true,
    undone: true,
    restored: true,
    redone: true,
    recovered: true,
    rules: 1024,
    warnings: 2,
    details: [
      { row: 0, column: 0, ruleId: 'minimum-1' },
      { row: 1023, column: 0, ruleId: 'minimum-1024' },
    ],
  });
});
