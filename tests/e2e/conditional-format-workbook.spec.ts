import { expect, test } from '@playwright/test';
import type { ConditionalRule } from '@opensheetjs/core';

test('publishes conditional styles with history while preserving stored cell styles and validation', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(
    async ({ core, storage }) => {
      const { createWorkbook, openWorkbook } = (await import(
        /* @vite-ignore */ core
      )) as typeof import('@opensheetjs/core');
      const { Database } = (await import(
        /* @vite-ignore */ storage
      )) as typeof import('../../packages/core/src/storage.js');
      const database = `conditional-formats-${crypto.randomUUID()}`;
      let book = await createWorkbook(
        { sheets: [{ name: 'Data', rows: 150, columns: 100 }, { name: 'Rates' }] },
        { database },
      );
      const code = (work: Promise<unknown>) =>
        work.then(
          () => 'accepted',
          (error: { code: string }) => error.code,
        );
      try {
        const [data, rates] = book.getSheets();
        await data.range('A1:A2').setValues([[10], ['alpha']]);
        await data.range('A4').setFormulas([['1/0']]);
        await data.range('A1').setStyle({ italic: true, color: '#222222' });
        await rates.range('A1').setValues([[1]]);
        const range = data.range('A1:A4').bounds;
        const rules = [
          {
            id: 'value',
            range,
            condition: { kind: 'number', operator: 'gte', first: 5 },
            style: { color: '#ff0000' },
            stopIfTrue: false,
          },
          {
            id: 'formula',
            range,
            condition: { kind: 'formula', expression: 'Rates!$A$1>0' },
            style: { color: '#00ff00', bold: true },
            stopIfTrue: true,
          },
          {
            id: 'text',
            range,
            condition: { kind: 'text', operator: 'equals', value: 'ALPHA', caseSensitive: false },
            style: { underline: true },
            stopIfTrue: false,
          },
        ] satisfies ConditionalRule[];
        // Make a schema-4 revision first. Format-3 history must still decode it.
        await data.setValidationRules([
          {
            id: 'minimum',
            range: data.range('A1').bounds,
            rule: {
              kind: 'number',
              operator: 'gte',
              first: 0,
              allowBlank: false,
              policy: 'reject',
            },
          },
        ]);
        const before = book.revision;
        const failed = await code(
          book.transaction({}, async (tx) => {
            const [s] = tx.getSheets();
            await s.range('A1').setValues([[11]]);
            await s.setConditionalFormats([rules[0], rules[0]]);
          }),
        );
        const rollback = {
          revision: book.revision,
          values: await data.range('A1').getValues(),
          formats: await data.getConditionalFormats(),
        };
        await data.setConditionalFormats(rules);
        const resolved = await data.getConditionalStyles('A1:A4');
        const copy = await data.getConditionalFormats();
        copy[0].style.color = '#ffffff';
        const detached = (await data.getConditionalFormats())[0].style.color;
        const base = (await book.readCells(data.id, data.range('A1').bounds, { fields: ['style'] }))
          .cells[0].style;
        const stalledExport = [
          await code(book.toJSON()),
          await code(book.toNativeJSON()),
          await code(book.streamJSON().next()),
          await code(book.streamBinary().next()),
        ];
        const oversized = await code(data.getConditionalStyles('A1:CV150'));
        const cancelled = await code(
          data.getConditionalStyles('A1', { signal: AbortSignal.abort() }),
        );
        await rates.range('A1').setValues([[0]]);
        const afterDependency = await data.getConditionalStyles('A1:A4');
        await book.undo();
        await book.undo();
        const baseHistory = {
          formats: await data.getConditionalFormats(),
          styles: await data.getConditionalStyles('A1:A4'),
        };
        await book.redo();
        const styleRedo = await data.getConditionalStyles('A1:A4');
        await data.insertRows(1);
        await book.renameSheet(rates.id, 'Inputs');
        const shifted = await data.getConditionalFormats();
        await book.removeSheet(rates.id);
        const removed = await data.getConditionalFormats();
        const afterRemoval = await data.getConditionalStyles('A1:A5');
        await book.undo();
        const id = book.id;
        await book.close();
        book = await openWorkbook(id, { database });
        const [reopened] = book.getSheets();
        const reopenedRules = await reopened.getConditionalFormats();
        const validated = await code(reopened.range('A1').setValues([[-1]]));
        const db = await Database.open(database);
        const head = await db.get<{ engineFormatVersion: number; meta: string }>('heads', id);
        const meta = await db.get<{ snapshot: { schemaVersion: number } }>('records', head!.meta);
        await reopened.setConditionalFormats([]);
        const exported = await book.toNativeJSON();
        const clearedHead = await db.get<{ engineFormatVersion: number }>('heads', id);
        db.close();
        await book.undo();
        return {
          before,
          failed,
          rollback,
          resolved,
          detached,
          base,
          stalledExport,
          oversized,
          cancelled,
          afterDependency,
          baseHistory,
          styleRedo,
          shifted,
          removed,
          afterRemoval,
          reopenedRules,
          validated,
          version: head?.engineFormatVersion,
          metadataSchema: meta?.snapshot.schemaVersion,
          clearedVersion: clearedHead?.engineFormatVersion,
          exportSchema: exported.schemaVersion,
          restoredAfterClear: await reopened.getConditionalFormats(),
        };
      } finally {
        await book.deleteStorage();
      }
    },
    {
      core: `/@fs${process.cwd()}/packages/core/src/index.ts`,
      storage: `/@fs${process.cwd()}/packages/core/src/storage.ts`,
    },
  );
  expect(result.failed).toBe('INVALID_ARGUMENT');
  expect(result.rollback).toEqual({ revision: result.before, values: [[10]], formats: [] });
  expect(result.base).toEqual({ italic: true, color: '#222222' });
  expect(result.detached).toBe('#ff0000');
  expect(result.resolved).toEqual([
    { italic: true, color: '#ff0000', bold: true },
    { color: '#00ff00', bold: true },
    { color: '#00ff00', bold: true },
    { color: '#00ff00', bold: true },
  ]);
  expect(result.stalledExport).toEqual(Array(4).fill('UNSUPPORTED_FEATURE'));
  expect(result.oversized).toBe('LIMIT_EXCEEDED');
  expect(result.cancelled).toBe('ABORTED');
  expect(result.afterDependency).toEqual([
    { italic: true, color: '#ff0000' },
    { underline: true },
    {},
    {},
  ]);
  expect(result.baseHistory).toEqual({
    formats: [],
    styles: [{ italic: true, color: '#222222' }, {}, {}, {}],
  });
  expect(result.styleRedo).toEqual(result.resolved);
  expect(result.shifted.map(({ range }) => range.endRow)).toEqual([5, 5, 5]);
  expect(result.shifted[1].condition).toMatchObject({ expression: "('Inputs'!$A$1>0)" });
  expect(result.removed[1].condition).toMatchObject({ expression: '(#REF!>0)' });
  expect(result.afterRemoval).toEqual([
    { italic: true, color: '#ff0000' },
    {},
    { underline: true },
    {},
    {},
  ]);
  expect(result.reopenedRules).toEqual(result.shifted);
  expect(result.restoredAfterClear).toEqual(result.shifted);
  expect(result.validated).toBe('VALIDATION_REJECTED');
  expect(result.version).toBe(3);
  expect(result.metadataSchema).toBe(5);
  expect(result.clearedVersion).toBe(3);
  expect(result.exportSchema).toBe(4);
});
