import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const storageModule = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;
const formats = ['json', 'binary'] as const;
const phases = ['scratch-committed', 'before-commit', 'before-ack', 'after-ack'] as const;

for (const format of formats) {
  for (const phase of phases) {
    test(`${format} import recovers across a browser crash at ${phase}`, async ({
      crashableBrowser,
    }) => {
      test.setTimeout(60_000);
      const page = (await crashableBrowser.launch()).pages()[0];
      await holdHeadPublication(page, core, format === 'json' ? 'importJSON' : 'importBinary');
      await page.goto('/');
      const checkpoint = await page.evaluate(
        async ({ core, storageModule, workerPath, format, phase }) => {
          const {
            BLOCK_ROWS,
            createWorkbook,
            createWorkbookFile,
            Workbook,
          }: typeof import('@opensheetjs/core') = await import(
            /* @vite-ignore */ `${core}/index.ts`
          );
          const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
            /* @vite-ignore */ storageModule
          );
          const database = 'native-import-crash-' + crypto.randomUUID();
          const worker = new Worker(workerPath, { type: 'module' });
          const target = await createWorkbook(
            { sheets: [{ name: 'Legacy', rows: 4, columns: 2 }] },
            { database, workerFactory: () => worker },
          );
          const [legacy] = target.getSheets();
          await legacy.range('A1').setValues([[23]]);
          await legacy.range('A2').setValues([[17]]);
          if (!(await target.undo()) || !target.canRedo) throw new Error('Missing redo branch');
          const last = 2 * BLOCK_ROWS + 1;
          const file = createWorkbookFile({
            sheets: [
              { name: 'Details', rows: last, columns: 2 },
              { name: 'Summary', rows: 1, columns: 1 },
            ],
          });
          file.dateSystem = '1904';
          const source = await new Workbook(file, { database }).ready();
          const [details, summary] = source.getSheets();
          await details
            .range(`A1:A${last}`)
            .setValues(
              Array.from({ length: last }, (_, index) => [
                index % BLOCK_ROWS === 0 ? [7, 11, 13][index / BLOCK_ROWS] : null,
              ]),
            );
          await details.range('B1').setValues([[2]]);
          await details.range(`A${last}`).setStyle({ bold: true, numberFormat: '0.00' });
          await details.range(`A${last}`).setNote('Final page');
          await details.setRowHidden(1, true);
          await source.setNamedRanges([
            {
              id: 'factor',
              name: 'Factor',
              scopeSheetId: null,
              target: { sheetId: details.id, range: details.range('B1').bounds },
            },
          ]);
          const formula = `SUM(Details!A1:A${last})*Factor`;
          await summary.range('A1').setFormulas([[formula]]);
          const chunks: BlobPart[] = [];
          let backup: string | number[];
          if (format === 'json') {
            for await (const chunk of source.streamJSON()) chunks.push(chunk);
            backup = await new Blob(chunks).text();
          } else {
            for await (const chunk of source.streamBinary()) chunks.push(chunk as BlobPart);
            backup = Array.from(new Uint8Array(await new Blob(chunks).arrayBuffer()));
          }
          const sourceId = source.id;
          await source.close();
          const sourceRaw = await readCompactionStorage(database, sourceId);
          const prior = await readCompactionStorage(database, target.id);
          const revision = target.revision;
          const restore = () =>
            typeof backup === 'string'
              ? target.importJSON(new Blob([backup]))
              : target.importBinary(Uint8Array.from(backup));
          let acknowledged: typeof prior | undefined;
          if (phase === 'after-ack') {
            await restore();
            acknowledged = await readCompactionStorage(database, target.id);
          } else {
            const boundary = new Promise<string>((resolve) => {
              worker.addEventListener('message', ({ data }) => {
                if (data.headCrashBoundary) resolve(data.headCrashBoundary);
              });
            });
            worker.postMessage({ headCrashPhase: phase, workbookId: target.id });
            if ((await Promise.race([restore().then(() => 'acknowledged'), boundary])) !== phase)
              throw new Error('Import acknowledged before the crash boundary');
          }
          return {
            database,
            id: target.id,
            sourceId,
            sourceRaw,
            detailsId: details.id,
            blockRows: BLOCK_ROWS,
            last,
            formula,
            backup,
            revision,
            observed: target.revision,
            prior,
            acknowledged,
          };
        },
        { core, storageModule, workerPath: headCrashWorker, format, phase },
      );
      expect(checkpoint.observed).toBe(checkpoint.revision + Number(phase === 'after-ack'));
      await crashableBrowser.crash();

      const reopened = (await crashableBrowser.launch()).pages()[0];
      await reopened.goto('/');
      const committed = phase === 'before-ack' || phase === 'after-ack';
      const recovered = await reopened.evaluate(
        async ({ core, storageModule, database, id, sourceId, last, backup, committed }) => {
          const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
            /* @vite-ignore */ `${core}/index.ts`
          );
          const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
            /* @vite-ignore */ storageModule
          );
          const unopened = await readCompactionStorage(database, id);
          const book = await openWorkbook(id, { database });
          try {
            const state = async () => {
              const sheets = book.getSheets();
              const common = {
                dateSystem: book.getMetadata().dateSystem,
                sheets: sheets.map((sheet) => sheet.name),
                canUndo: book.canUndo,
                canRedo: book.canRedo,
              };
              if (sheets.length === 1)
                return { ...common, values: await sheets[0].range('A1:A2').getValues() };
              const [details, summary] = sheets;
              const lastCell = details.range(`A${last}`);
              const { cells } = await book.readCells(details.id, lastCell.bounds, {
                fields: ['style', 'note', 'display'],
              });
              return {
                ...common,
                values: await details.range(`A1:A${last}`).getValues(),
                factor: (await details.range('B1').getValues())[0][0],
                formula: (await summary.range('A1').getFormulas())[0][0],
                total: (await summary.range('A1').getValues())[0][0],
                last: { style: cells[0].style, note: cells[0].note, display: cells[0].display },
                hidden: book.sheetData(details.id).rows[book.sheetData(details.id).rowOrder[1]]
                  ?.hidden,
                names: await book.getNamedRanges(),
              };
            };
            const raw = await readCompactionStorage(database, id);
            const sourceRaw = await readCompactionStorage(database, sourceId);
            const bytes = (await book.storageStats()).bytes;
            const audit = await book.verifyHistory();
            const initial = await state();
            let branch;
            if (!committed) {
              const redo = await book.redo();
              const marker = (await book.getSheets()[0].range('A2').getValues())[0][0];
              const undo = await book.undo();
              branch = { redo, marker, undo };
              if (typeof backup === 'string') await book.importJSON(new Blob([backup]));
              else await book.importBinary(Uint8Array.from(backup));
            }
            return {
              unopened,
              raw,
              sourceRaw,
              bytes,
              audit,
              initial,
              branch,
              imported: await state(),
              importedAudit: await book.verifyHistory(),
              postImportUndo: await book.undo(),
              postImportRedo: await book.redo(),
            };
          } finally {
            await book.close();
          }
        },
        {
          core,
          storageModule,
          database: checkpoint.database,
          id: checkpoint.id,
          sourceId: checkpoint.sourceId,
          last: checkpoint.last,
          backup: checkpoint.backup,
          committed,
        },
      );
      const oldState = {
        dateSystem: '1900',
        sheets: ['Legacy'],
        canUndo: true,
        canRedo: true,
        values: [[23], [null]],
      };
      const importedState = {
        dateSystem: '1904',
        sheets: ['Details', 'Summary'],
        canUndo: false,
        canRedo: false,
        values: Array.from({ length: checkpoint.last }, (_, index) => [
          index % checkpoint.blockRows === 0 ? [7, 11, 13][index / checkpoint.blockRows] : null,
        ]),
        factor: 2,
        formula: checkpoint.formula,
        total: 62,
        last: { style: { bold: true, numberFormat: '0.00' }, note: 'Final page', display: '13.00' },
        hidden: true,
        names: [
          {
            id: 'factor',
            name: 'Factor',
            scopeSheetId: null,
            target: {
              sheetId: checkpoint.detailsId,
              range: { startRow: 0, endRow: 1, startColumn: 1, endColumn: 2 },
            },
          },
        ],
      };
      expect(recovered.initial).toEqual(committed ? importedState : oldState);
      expect(recovered.imported).toEqual(importedState);
      expect(recovered.audit).toMatchObject({
        revision: checkpoint.revision + Number(committed),
        undoEntries: Number(!committed),
        redoEntries: Number(!committed),
      });
      expect(recovered.importedAudit).toMatchObject({ undoEntries: 0, redoEntries: 0 });
      expect(recovered.postImportUndo).toBe(false);
      expect(recovered.postImportRedo).toBe(false);
      expect(recovered.sourceRaw).toEqual(checkpoint.sourceRaw);
      expect(recovered.bytes).toBe(recovered.raw.charged);
      expect(recovered.raw.scratch).toEqual([]);
      const oldKeys = new Set(checkpoint.prior.records.map(([key]) => key));
      if (committed) {
        expect(recovered.raw.head).not.toEqual(checkpoint.prior.head);
        expect(recovered.unopened.head).toEqual(recovered.raw.head);
        expect(recovered.raw.records.some(([key]) => oldKeys.has(key))).toBe(false);
      } else {
        expect(recovered.unopened.head).toEqual(checkpoint.prior.head);
        expect(recovered.raw).toEqual(checkpoint.prior);
        expect(recovered.branch).toEqual({ redo: true, marker: 17, undo: true });
      }
      if (phase === 'scratch-committed') {
        expect(recovered.unopened.scratch).toHaveLength(1);
        expect({ ...recovered.unopened, scratch: [] }).toEqual(checkpoint.prior);
      }
      if (phase === 'before-commit') {
        expect(recovered.unopened.scratch).toEqual([]);
        expect(
          recovered.unopened.records.filter(([key]) => !oldKeys.has(key)).length,
        ).toBeGreaterThanOrEqual(4);
      }
      if (phase === 'after-ack') expect(recovered.raw).toEqual(checkpoint.acknowledged);
    });
  }
}
