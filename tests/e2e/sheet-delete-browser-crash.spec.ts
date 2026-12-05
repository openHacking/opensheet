import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

for (const phase of ['page-committed', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`worksheet deletion recovers across a browser crash ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, storageModule, workerPath, phase }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const database = `sheet-delete-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const last = BLOCK_ROWS + 1;
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Rates', rows: last, columns: 2 },
              { name: 'Totals', rows: last, columns: 4 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [rates, totals] = book.getSheets();
        await rates.range('A1').setValues([[7]]);
        await rates.range(`A${last}`).setValues([[11]]);
        await totals.range('D1').setValues([[5]]);
        const names = [
          {
            id: 'global-rate',
            name: 'Rate',
            scopeSheetId: null,
            target: { sheetId: rates.id, range: rates.range('A1').bounds },
          },
          {
            id: 'local-rate',
            name: 'Rate',
            scopeSheetId: rates.id,
            target: { sheetId: rates.id, range: rates.range(`A${last}`).bounds },
          },
          {
            id: 'offset',
            name: 'OffsetValue',
            scopeSheetId: null,
            target: { sheetId: totals.id, range: totals.range('D1').bounds },
          },
        ];
        await book.setNamedRanges(names);
        await rates.range('B1').setFormulas([['Rate']]);
        await totals.range('A1:C1').setFormulas([['Rates!A1', 'Rates!Rate', 'Rate']]);
        await totals
          .range(`A${last}:C${last}`)
          .setFormulas([[`SUM(Rates!A1:A${last})`, 'OffsetValue', '"Rates!"']]);
        await totals.range('D2').setValues([[81]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await book.removeSheet(rates.id);
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 1 });
          const removal = book.removeSheet(rates.id).then(() => 'acknowledged');
          if ((await Promise.race([removal, boundary])) !== phase)
            throw new Error('Worksheet removal acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          ratesId: rates.id,
          totalsId: totals.id,
          last,
          names,
          revision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, phase, workerPath: headCrashWorker },
    );
    expect(saved.observed).toBe(saved.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const result = await reopened.evaluate(
      async ({ core, storageModule, database, id, ratesId, totalsId, last, committed }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const totals = book.getSheetById(totalsId)!;
          const first = totals.range('A1:C1');
          const end = totals.range(`A${last}:C${last}`);
          const state = async () => {
            const rates = book.getSheetById(ratesId);
            return {
              sheets: book.getSheets().map(({ id, name }) => ({ id, name })),
              names: await book.getNamedRanges(),
              rates: rates && {
                values: await rates.range(`A1:B${last}`).getValues(),
                local: await rates.range('B1').getFormulas(),
              },
              formulas: [(await first.getFormulas())[0], (await end.getFormulas())[0]],
              values: [(await first.getValues())[0], (await end.getValues())[0]],
            };
          };
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const initial = await state();
          let branch;
          if (!committed) {
            const redo = await book.redo();
            const marker = await totals.range('D2').getValues();
            const undo = await book.undo();
            branch = { redo, marker, undo };
            await book.removeSheet(ratesId);
          }
          const removed = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          const redone = await state();
          const extraRedo = await book.redo();
          const replacement = await book.addSheet('Rates', { rows: last, columns: 1 });
          await replacement.range('A1').setValues([[99]]);
          await replacement.range(`A${last}`).setValues([[3]]);
          await book.setNamedRanges([
            ...(await book.getNamedRanges()),
            {
              id: 'replacement-local',
              name: 'Rate',
              scopeSheetId: replacement.id,
              target: { sheetId: replacement.id, range: replacement.range('A1').bounds },
            },
          ]);
          await totals.range('D2').setFormulas([['Rates!Rate']]);
          return {
            staged,
            raw,
            bytes,
            audit,
            initial,
            branch,
            removed,
            undo,
            undone,
            redo,
            redone,
            extraRedo,
            replacementId: replacement.id,
            newReference: await totals.range('D2').getValues(),
            replaced: await state(),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        database: saved.database,
        id: saved.id,
        ratesId: saved.ratesId,
        totalsId: saved.totalsId,
        last: saved.last,
        committed,
      },
    );
    const { ratesId, totalsId, last, names } = saved;
    const before = {
      sheets: [
        { id: ratesId, name: 'Rates' },
        { id: totalsId, name: 'Totals' },
      ],
      names,
      rates: {
        values: Array.from({ length: last }, (_, i) =>
          i === 0 ? [7, 11] : i === last - 1 ? [11, null] : [null, null],
        ),
        local: [['Rate']],
      },
      formulas: [
        ['Rates!A1', 'Rates!Rate', 'Rate'],
        [`SUM(Rates!A1:A${last})`, 'OffsetValue', '"Rates!"'],
      ],
      values: [
        [7, 11, 7],
        [18, 5, 'Rates!'],
      ],
    };
    const ref = { error: '#REF!' };
    const after = {
      sheets: [{ id: totalsId, name: 'Totals' }],
      names: [{ ...names[0], target: null }, names[2]],
      rates: undefined,
      formulas: [
        ['#REF!', '#REF!', 'Rate'],
        ['SUM(#REF!)', 'OffsetValue', '"Rates!"'],
      ],
      values: [
        [ref, ref, ref],
        [ref, 5, 'Rates!'],
      ],
    };
    expect(result.initial).toEqual(committed ? after : before);
    expect(result.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(result.raw.scratch).toEqual([]);
    expect(result.bytes).toBe(result.raw.charged);
    expect(result.removed).toEqual(after);
    expect(result.undo).toBe(true);
    expect(result.undone).toEqual(before);
    expect(result.redo).toBe(true);
    expect(result.redone).toEqual(after);
    expect(result.extraRedo).toBe(false);
    expect(result.replacementId).not.toBe(ratesId);
    expect(result.newReference).toEqual([[99]]);
    expect(result.replaced).toMatchObject({
      sheets: [...after.sheets, { id: result.replacementId, name: 'Rates' }],
      rates: undefined,
      formulas: after.formulas,
      values: after.values,
    });
    if (committed) expect(result.raw.head).not.toEqual(saved.prior.head);
    else {
      expect(result.staged.head).toEqual(saved.prior.head);
      const priorKeys = new Set(saved.prior.records.map(([key]) => key));
      const pages = result.staged.records
        .filter(([key, bytes]) => bytes[0] === 1 && !priorKeys.has(key))
        .map(([, bytes]) => decodeBlock(Uint8Array.from(bytes.slice(1))));
      expect(pages).toHaveLength(phase === 'page-committed' ? 1 : 2);
      if (phase === 'before-commit') expect(pages.map(({ row }) => row).sort()).toEqual([0, 1]);
      for (const page of pages) {
        expect(page.cell(0)?.input).toEqual({
          type: 'formula',
          expression: page.row === 0 ? '#REF!' : 'SUM(#REF!)',
        });
      }
      expect(result.raw).toEqual(saved.prior);
      expect(result.branch).toEqual({ redo: true, marker: [[81]], undo: true });
    }
    if (phase === 'after-ack') expect(result.raw).toEqual(saved.acknowledged);
  });
}
