import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const root = `/@fs${process.cwd()}`;
const core = `${root}/packages/core/src`;
const storageModule = `${root}/tests/e2e/compaction-storage.ts`;
const copyModule = `${root}/packages/renderer/src/copy-clipboard.ts`;
const pasteModule = `${root}/packages/renderer/src/clipboard.ts`;

for (const phase of ['before-commit', 'before-ack', 'after-ack'] as const) {
  test(`structured tiled paste survives a browser crash ${phase}`, async ({ crashableBrowser }) => {
    test.setTimeout(45_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/');
    const checkpoint = await page.evaluate(
      async ({ core, storageModule, copyModule, pasteModule, workerPath, phase }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const { copyClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ copyModule
        );
        const { pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ pasteModule
        );
        const database = `paste-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const rowCount = 2 * BLOCK_ROWS + 2;
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Template', rows: 4, columns: 4 },
              { name: 'Data', rows: rowCount, columns: 2 },
              { name: 'Summary', rows: 2, columns: 1 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [template, data, summary] = book.getSheets();
        await template.range('C3').setValues([[5]]);
        await template.range('C3').setStyle({ bold: true });
        await template.range('C3:D3').merge();
        await template.range('C4').setFormulas([['C3+1']]);
        await template.range('D4').setValues([['audit']]);
        await template.range('D4').setNote('From template');
        await template
          .range('D4')
          .setLink({ target: 'https://example.com/source', tooltip: 'Source' });
        const clipboard = await copyClipboard(template.range('C3:D4'));
        const target = data.range(`A1:B${rowCount}`);
        await target.setValues(Array.from({ length: rowCount }, () => [2, 3]));
        await summary.range('A1').setFormulas([[`SUM(Data!A1:A${rowCount})`]]);
        await summary.range('A2').setValues([[17]]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const revision = book.revision;
        const prior = await readCompactionStorage(database, book.id);
        const paste = () => pasteClipboard(book, { sheetId: data.id, ...target.bounds }, clipboard);
        let acknowledged: typeof prior | undefined;
        if (phase === 'after-ack') {
          await paste();
          acknowledged = await readCompactionStorage(database, book.id);
        } else {
          const boundary = new Promise<string>((resolve) => {
            worker.addEventListener('message', ({ data }) => {
              if (data.headCrashBoundary) resolve(data.headCrashBoundary);
            });
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
          if ((await Promise.race([paste().then(() => 'acknowledged'), boundary])) !== phase)
            throw new Error('Paste acknowledged before the crash boundary');
        }
        return {
          database,
          id: book.id,
          rowCount,
          clipboard,
          revision,
          prior,
          acknowledged,
          observed: book.revision,
        };
      },
      { core, storageModule, copyModule, pasteModule, phase, workerPath: headCrashWorker },
    );
    expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const after = (await crashableBrowser.launch()).pages()[0];
    await after.goto('/');
    const committed = phase !== 'before-commit';
    const recovered = await after.evaluate(
      async ({
        core,
        storageModule,
        copyModule,
        pasteModule,
        database,
        id,
        rowCount,
        clipboard,
        committed,
      }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const { copyClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ copyModule
        );
        const { pasteClipboard }: typeof import('@opensheetjs/renderer') = await import(
          /* @vite-ignore */ pasteModule
        );
        const unopened = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [template, data, summary] = book.getSheets();
          const target = data.range(`A1:B${rowCount}`);
          const state = async () => {
            const { cells } = await book.readCells(data.id, target.bounds, {
              fields: ['input', 'value', 'style', 'note', 'link'],
            });
            return {
              cells: cells.map(({ input, value, style, note, link }) => ({
                input: input ?? null,
                value: value ?? null,
                bold: !!style?.bold,
                note: note ?? null,
                link: link ?? null,
              })),
              merges: book.sheetData(data.id).merges,
              total: (await summary.range('A1').getValues())[0][0],
            };
          };
          const raw = await readCompactionStorage(database, id);
          const bytes = (await book.storageStats()).bytes;
          const audit = await book.verifyHistory();
          const initial = await state();
          let branch;
          if (!committed) {
            const redo = await book.redo();
            const marker = await summary.range('A2').getValues();
            const undo = await book.undo();
            branch = { redo, marker, undo };
            await pasteClipboard(book, { sheetId: data.id, ...target.bounds }, clipboard);
          }
          const pasted = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          return {
            unopened,
            raw,
            bytes,
            audit,
            initial,
            branch,
            pasted,
            undo,
            undone,
            redo,
            redone: await state(),
            extraRedo: await book.redo(),
            source: await copyClipboard(template.range('C3:D4')),
          };
        } finally {
          await book.close();
        }
      },
      {
        core,
        storageModule,
        copyModule,
        pasteModule,
        database: checkpoint.database,
        id: checkpoint.id,
        rowCount: checkpoint.rowCount,
        clipboard: checkpoint.clipboard,
        committed,
      },
    );
    const { rowCount } = checkpoint;
    const cell = (
      input: unknown,
      value: unknown,
      bold = false,
      note: string | null = null,
      link: unknown = null,
    ) => ({ input, value, bold, note, link });
    const numeric = (value: number, bold = false) => cell({ type: 'number', value }, value, bold);
    const prior = {
      cells: Array.from({ length: rowCount }, () => [numeric(2), numeric(3)]).flat(),
      merges: [],
      total: 2 * rowCount,
    };
    const pasted = {
      cells: Array.from({ length: rowCount / 2 }, (_, index) => [
        numeric(5, true),
        cell({ type: 'blank' }, null),
        cell({ type: 'formula', expression: `(A${index * 2 + 1}+1)` }, 6),
        cell({ type: 'string', value: 'audit' }, 'audit', false, 'From template', {
          target: 'https://example.com/source',
          tooltip: 'Source',
        }),
      ]).flat(),
      merges: Array.from({ length: rowCount / 2 }, (_, index) => ({
        startRow: index * 2,
        endRow: index * 2 + 1,
        startColumn: 0,
        endColumn: 2,
      })),
      total: ((5 + 6) * rowCount) / 2,
    };
    expect(recovered.initial).toEqual(committed ? pasted : prior);
    expect(recovered.audit).toMatchObject({
      revision: checkpoint.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.pasted).toEqual(pasted);
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(prior);
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(pasted);
    expect(recovered.extraRedo).toBe(false);
    expect(recovered.source).toEqual(checkpoint.clipboard);
    if (committed) {
      expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
      expect(recovered.raw).toEqual(recovered.unopened);
    } else {
      expect(recovered.unopened.head).toEqual(checkpoint.prior.head);
      const priorKeys = new Set(checkpoint.prior.records.map(([key]) => key));
      expect(
        recovered.unopened.records.filter(([key]) => !priorKeys.has(key)).length,
      ).toBeGreaterThanOrEqual(3);
      expect(recovered.raw).toEqual(checkpoint.prior);
      expect(recovered.branch).toEqual({ redo: true, marker: [[17]], undo: true });
    }
    if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
  });
}
