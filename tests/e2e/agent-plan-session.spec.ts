import { resolve } from 'node:path';
import { expect, test } from '@playwright/test';

for (const recipe of ['two-cell', 'atomic-batch', 'formula'] as const) {
  test(`${recipe} plan stays with the session that reviewed it`, async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ recipe, root }) => {
        const { Workbook, createWorkbookFile, openWorkbook }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${root}/packages/core/src/index.ts`);
        const edits: typeof import('../../examples/agent-edit.js') = await import(
          /* @vite-ignore */ `${root}/examples/agent-edit.ts`
        );
        const batches: typeof import('../../examples/agent-atomic-batch.js') = await import(
          /* @vite-ignore */ `${root}/examples/agent-atomic-batch.ts`
        );
        const repairs: typeof import('../../examples/agent-formula-repair.js') = await import(
          /* @vite-ignore */ `${root}/examples/agent-formula-repair.ts`
        );
        const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 8, columns: 4 }] });
        const sourceOptions = { database: 'agent-source-' + crypto.randomUUID() };
        const copyOptions = { database: 'agent-copy-' + crypto.randomUUID() };
        let source = await new Workbook(file, sourceOptions).ready();
        const copy = await new Workbook(file, copyOptions).ready();
        const [sheet] = source.getSheets();
        const seed = async (book: typeof source, marker: string) => {
          const current = book.getSheets()[0];
          await book.transaction({}, async (tx) => {
            const target = tx.getSheetById(current.id)!;
            await target.range('A1:D2').setValues([
              [1, 2, 'witness', marker],
              [3, 'guard', null, null],
            ]);
            await target.range('A3').setFormulas([['A1+B1']]);
          });
        };
        const prepare = async (book: typeof source, retry = false) => {
          switch (recipe) {
            case 'two-cell': {
              const plan = await edits.prepareTwoCellEdit(book, sheet.id, 0, 0, [
                10,
                retry ? 21 : 20,
              ]);
              return (target: typeof source) =>
                edits.applyTwoCellEdit(target, structuredClone(plan));
            }
            case 'atomic-batch': {
              const plan = await batches.prepareAtomicBatch(book, [
                { sheetId: sheet.id, row: 0, column: 1, value: 20 },
                { sheetId: sheet.id, row: 1, column: 0, value: retry ? 31 : 30 },
              ]);
              return (target: typeof source) =>
                batches.applyAtomicBatch(target, structuredClone(plan));
            }
            case 'formula': {
              const plan = await repairs.prepareFormulaRepair(
                book,
                sheet.id,
                2,
                0,
                retry ? 'A1^B1' : 'A1*B1',
              );
              return (target: typeof source) =>
                repairs.applyFormulaRepair(target, structuredClone(plan));
            }
          }
        };
        const inspect = async (book: typeof source) => ({
          identity: book.getMetadata(),
          axes: [book.getAxes(sheet.id, 'row', 0, 3), book.getAxes(sheet.id, 'column', 0, 4)],
          values: await book.getSheets()[0].range('A1:D3').getValues(),
          bytes: (await book.storageStats()).bytes,
        });
        const code = (task: Promise<unknown>) =>
          task.then(
            () => 'success',
            (error: { code?: string }) => error.code ?? 'error',
          );
        try {
          await seed(source, 'source');
          await seed(copy, 'copy');
          const original = await inspect(source);
          const copyBefore = await inspect(copy);
          const apply = await prepare(source);
          const foreign = await code(apply(copy));
          const copyAfter = await inspect(copy);
          const first = await apply(source);
          const prior = await prepare(source, true);
          const id = source.id;
          await source.close();
          source = await openWorkbook(id, sourceOptions);
          const reopened = await inspect(source);
          const stale = await code(prior(source));
          const afterStale = await inspect(source);
          const refresh = await prepare(source, true);
          const final = await refresh(source);
          return {
            original,
            copyBefore,
            copyAfter,
            foreign,
            first,
            reopened,
            stale,
            afterStale,
            final,
            values: (await inspect(source)).values,
          };
        } finally {
          await Promise.all([source.deleteStorage(), copy.deleteStorage()]);
        }
      },
      { recipe, root: `/@fs/${resolve('.')}` },
    );
    expect(result.original.identity).toEqual(result.copyBefore.identity);
    expect(result.original.axes).toEqual(result.copyBefore.axes);
    expect(result.copyBefore.values[0][3]).toBe('copy');
    expect(result.original.values[0][3]).toBe('source');
    expect(result.foreign).toBe('REVISION_CONFLICT');
    expect(result.copyAfter).toEqual(result.copyBefore);
    expect(result.stale).toBe('REVISION_CONFLICT');
    expect(result.afterStale).toEqual(result.reopened);
    expect(result.first.revision).toBe(result.original.identity.revision + 1);
    expect(result.final.revision).toBe(result.first.revision + 1);
    const expected = {
      'two-cell': [
        [10, 21, 'witness', 'source'],
        [3, 'guard', null, null],
        [31, null, null, null],
      ],
      'atomic-batch': [
        [1, 20, 'witness', 'source'],
        [31, 'guard', null, null],
        [21, null, null, null],
      ],
      formula: [
        [1, 2, 'witness', 'source'],
        [3, 'guard', null, null],
        [1, null, null, null],
      ],
    };
    expect(result.values).toEqual(expected[recipe]);
  });
}
