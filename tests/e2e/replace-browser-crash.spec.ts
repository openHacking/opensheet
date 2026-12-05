import { expect } from '@playwright/test';
import { decodeBlock } from '../../packages/core/src/block-codec.js';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';
import { workbookTool } from './workbook-tools.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const replacement = '$&-new';

for (const phase of ['page-committed', 'before-commit', 'before-ack', 'after-ack'] as const) {
  test(`scoped replacement survives browser process termination ${phase}`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(60_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute');
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const saved = await page.evaluate(
      async ({ core, storageModule, workerPath, phase }) => {
        const { BLOCK_ROWS, createWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const rows = 2 * BLOCK_ROWS + 1;
        const database = `replace-browser-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const book = await createWorkbook(
          {
            sheets: [
              { name: 'Data', rows, columns: 3 },
              { name: 'Summary', rows: 1, columns: 2 },
            ],
          },
          { database, workerFactory: () => worker },
        );
        const [data, summary] = book.getSheets();
        const middle = BLOCK_ROWS + 1;
        const target = data.range(`A1:B${rows}`);
        const formula = `Data!A1&"|"&Data!A${middle}&"|"&Data!A${rows}`;
        await data.range('A1').setValues([['Alpha']]);
        await data.range(`A${middle}`).setValues([['ALPHA']]);
        await data.range(`A${rows}`).setValues([['alpha']]);
        await data.range('B1').setFormulas([['"ALPHA"']]);
        await data.range('B2').setValues([['alpha suffix']]);
        await data.range(`C${rows}`).setValues([['alpha']]);
        await data.range(`A${middle}`).setStyle({ bold: true });
        await data.range(`A${middle}`).setNote('Keep this note');
        await summary.range('A1').setFormulas([[formula]]);
        await summary.range('B1').setValues([['prior redo']]);
        if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
        const prior = await readCompactionStorage(database, book.id);
        await window.opensheet.attachWorkbook(book);
        window.opensheet.selection.set({ sheetId: data.id, ...target.bounds });
        if (phase !== 'after-ack') {
          worker.addEventListener('message', ({ data }) => {
            if (data.headCrashBoundary) document.body.dataset.headBoundary = data.headCrashBoundary;
          });
          worker.postMessage({ headCrashPhase: phase, workbookId: book.id, recordLimit: 2 });
        }
        return { database, id: book.id, rows, middle, formula, prior, revision: book.revision };
      },
      { core, storageModule, workerPath: headCrashWorker, phase },
    );
    await workbookTool(page, 'replace');
    const dialog = page.getByRole('dialog', { name: 'Replace text' });
    await dialog.getByLabel('Find text').fill('alpha');
    await dialog.getByLabel('Replace with').fill(replacement);
    await dialog.getByRole('checkbox', { name: `Within selection (A1:B${saved.rows})` }).check();
    await dialog.getByRole('checkbox', { name: 'Match whole cell' }).check();
    await dialog.getByRole('checkbox', { name: 'Match case' }).uncheck();
    await dialog.getByRole('button', { name: 'Preview', exact: true }).click();
    await expect(dialog.getByRole('alert')).toHaveText('3 cells will change.');
    await dialog.getByRole('button', { name: 'Replace in selection', exact: true }).click();
    if (phase === 'after-ack') {
      await expect(dialog).not.toBeVisible();
    } else {
      await expect(page.locator('body')).toHaveAttribute('data-head-boundary', phase);
      await expect(dialog).toBeVisible();
    }
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(
      saved.revision + Number(phase === 'after-ack'),
    );
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/');
    const committed = phase === 'before-ack' || phase === 'after-ack';
    const { database, id, rows, middle } = saved;
    const recovered = await reopened.evaluate(
      async ({ core, storageModule, database, id, rows, middle, committed, replacement }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
          /* @vite-ignore */ storageModule
        );
        const staged = await readCompactionStorage(database, id);
        const book = await openWorkbook(id, { database });
        try {
          const [data, summary] = book.getSheets();
          const state = async () => ({
            cells: await data.range(`A1:C${rows}`).getValues(),
            inScopeFormula: (await data.range('B1').getFormulas())[0][0],
            summaryFormula: (await summary.range('A1').getFormulas())[0][0],
            summary: (await summary.range('A1').getValues())[0][0],
            note: (await data.range(`A${middle}`).getNotes())[0][0],
            bold: book.getStyle((await book.getCell(data.id, middle - 1, 0))?.styleId)?.bold,
          });
          const initial = await state();
          const raw = await readCompactionStorage(database, id);
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          let branch;
          if (!committed) {
            const redo = await book.redo();
            const marker = (await summary.range('B1').getValues())[0][0];
            const undo = await book.undo();
            branch = { redo, marker, undo };
            await book.replaceText(
              data.id,
              'alpha',
              replacement,
              data.range(`A1:B${rows}`).bounds,
              {
                caseSensitive: false,
                wholeCell: true,
              },
            );
          }
          const replaced = await state();
          const undo = await book.undo();
          const undone = await state();
          const redo = await book.redo();
          const redone = await state();
          const extraRedo = await book.redo();
          return {
            staged,
            raw,
            audit,
            bytes,
            initial,
            branch,
            replaced,
            undo,
            undone,
            redo,
            redone,
            extraRedo,
          };
        } finally {
          await book.close();
        }
      },
      { core, storageModule, database, id, rows, middle, committed, replacement },
    );

    const expected = (replaced: boolean) => {
      const [first, second, third] = replaced
        ? [replacement, replacement, replacement]
        : ['Alpha', 'ALPHA', 'alpha'];
      const cells = Array.from({ length: rows }, () => [null, null, null] as (string | null)[]);
      cells[0] = [first, 'ALPHA', null];
      cells[1][1] = 'alpha suffix';
      cells[middle - 1][0] = second;
      cells[rows - 1] = [third, null, 'alpha'];
      return {
        cells,
        summaryFormula: saved.formula,
        inScopeFormula: '"ALPHA"',
        summary: [first, second, third].join('|'),
        note: 'Keep this note',
        bold: true,
      };
    };
    expect(recovered.initial).toEqual(expected(committed));
    expect(recovered.audit).toMatchObject({
      revision: saved.revision + Number(committed),
      redoEntries: Number(!committed),
    });
    expect(recovered.raw.scratch).toEqual([]);
    expect(recovered.bytes).toBe(recovered.raw.charged);
    expect(recovered.replaced).toEqual(expected(true));
    expect(recovered.undo).toBe(true);
    expect(recovered.undone).toEqual(expected(false));
    expect(recovered.redo).toBe(true);
    expect(recovered.redone).toEqual(expected(true));
    expect(recovered.extraRedo).toBe(false);
    if (committed) {
      expect(recovered.raw.head).not.toEqual(saved.prior.head);
    } else {
      expect(recovered.staged.head).toEqual(saved.prior.head);
      const priorKeys = new Set(saved.prior.records.map(([key]) => key));
      const pages = recovered.staged.records
        .filter(([key, bytes]) => bytes[0] === 1 && !priorKeys.has(key))
        .map(([, bytes]) => decodeBlock(Uint8Array.from(bytes.slice(1))));
      expect(pages.map(({ row }) => row).sort()).toEqual(
        phase === 'page-committed' ? [0, 1] : [0, 1, 2],
      );
      for (const block of pages)
        expect(block.cell(0)?.input).toEqual({ type: 'string', value: replacement });
      expect(recovered.raw).toEqual(saved.prior);
      expect(recovered.branch).toEqual({ redo: true, marker: 'prior redo', undo: true });
    }
  });
}
