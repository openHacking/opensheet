import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

test('preflights and restores named-range snapshots with real Workers', async ({ page }) => {
  const modulePath = (name: string) =>
    `/@fs${fileURLToPath(new URL(`../../packages/core/src/${name}.ts`, import.meta.url))}`;
  await page.route('**/named-range-stage.worker.js', (route) =>
    route.fulfill({
      contentType: 'text/javascript',
      body: `
        import { createSnapshot } from ${JSON.stringify(modulePath('model'))};
        import { encodeWorkbookFile } from ${JSON.stringify(modulePath('file-codec'))};
        import { Database } from ${JSON.stringify(modulePath('storage'))};
        import { upgradeConditionalFile, upgradeValidationFile } from ${JSON.stringify(modulePath('validation-file-migration'))};
        import { stageNamedRangeFile, stageNamedRangeDowngrade } from ${JSON.stringify(modulePath('named-range-file'))};
        import { BinaryReader, FileReader, streamNamedRangeBinary, verifyBinary, verifyJSON } from ${JSON.stringify(modulePath('index'))};

        (async () => {
          const snapshot = createSnapshot({ sheets: [{ name: 'Orders', rows: 3, columns: 2 }] });
          const [sheet] = snapshot.sheets;
          sheet.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'number', value: 9 } };
          sheet.cells['2:1'] = { rowId: 2, columnId: 1, input: { type: 'formula', expression: 'Units*2' } };
          const file = {
            ...upgradeConditionalFile(upgradeValidationFile(encodeWorkbookFile(snapshot))),
            schemaVersion: 6,
            namedRanges: [{
              id: 'quantity',
              name: 'Units',
              scopeSheetId: null,
              target: { sheetId: sheet.id, range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 } },
            }],
          };
          const db = await Database.open('named-range-stage-' + crypto.randomUUID());
          try {
            await db.write('records', [['baseline', { value: 7 }]]);
            const controller = new AbortController();
            let cancellation, downgrade, downgradeWrites = 0;
            try {
              await stageNamedRangeFile(file, async (_sheet, block, signal) => {
                const pending = db.write('records', [['cancelled', block]], [], signal);
                controller.abort();
                await pending;
              }, controller.signal);
            } catch (error) { cancellation = error.name; }
            const metadata = await stageNamedRangeFile(file, async (_sheet, block) => {
              await db.write('records', [['staged', block]]);
            });
            try {
              await stageNamedRangeDowngrade(file, async () => { downgradeWrites++; });
            } catch (error) { downgrade = error.code; }
            const input = JSON.stringify(file);
            const verified = await verifyJSON(new Blob([input]));
            const reader = new FileReader(JSON.parse(input));
            const values = reader.getSheetById(sheet.id).range('B3').getValues();
            reader.dispose();
            const chunks = [];
            for await (const chunk of streamNamedRangeBinary(file)) chunks.push(chunk);
            const backup = new Blob(chunks);
            const binaryVerified = await verifyBinary(backup);
            const binaryReader = await BinaryReader.open(backup);
            self.postMessage({
              input, verified, values, cancellation, downgrade, downgradeWrites,
              binary: Array.from(new Uint8Array(await backup.arrayBuffer())),
              binaryVerified,
              binaryNames: binaryReader.metadata.namedRanges,
              staged: !!await db.get('records', 'staged'),
              noCancelledRecord: (await db.get('records', 'cancelled')) === undefined,
              noCancelledLedger: (await db.get('sizes', 'cancelled')) === undefined,
              baseline: await db.get('records', 'baseline'),
              version: metadata.schemaVersion,
              names: metadata.namedRanges.map(({ name }) => name),
            });
          } finally { db.close(); }
        })().catch(error => self.postMessage({ error: String(error) }));
      `,
    }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    () =>
      new Promise<Record<string, unknown>>((resolve, reject) => {
        const worker = new Worker('/named-range-stage.worker.js', { type: 'module' });
        worker.onmessage = ({ data }) => {
          worker.terminate();
          if (data.error) reject(new Error(data.error));
          else resolve(data);
        };
        worker.onerror = (event) => {
          worker.terminate();
          reject(new Error(event.message));
        };
      }),
  );
  expect(result).toMatchObject({
    verified: { sheets: 1, pages: 1, cells: 2 },
    binaryVerified: { sheets: 1, pages: 1, cells: 2 },
    binaryNames: [{ id: 'quantity', name: 'Units', scopeSheetId: null }],
    values: [[18]],
    cancellation: 'AbortError',
    downgrade: 'UNSUPPORTED_FEATURE',
    downgradeWrites: 0,
    staged: true,
    noCancelledRecord: true,
    noCancelledLedger: true,
    baseline: { value: 7 },
    version: 6,
    names: ['Units'],
  });
  const installed = await page.evaluate(
    async ({ input, binary, url }) => {
      const { createWorkbook, openWorkbook } = (await import(
        /* @vite-ignore */ url
      )) as typeof import('@opensheetjs/core');
      const database = 'named-range-install-' + crypto.randomUUID();
      let book = await createWorkbook({}, { database });
      let closed = false;
      try {
        await book.importJSON(input);
        const read = () => book.getSheets()[0].range('B3').getValues();
        const fromJSON = await read();
        await book.importBinary(Uint8Array.from(binary));
        const fromBinary = await read();
        const [sheet] = book.getSheets();
        const [name] = await book.getNamedRanges();
        await book.setNamedRanges([{ ...name, scopeSheetId: sheet.id }]);
        await sheet.range('B3').setFormulas([['=Orders!Units*2']]);
        await book.renameSheet(sheet.id, 'Sales Quotes');
        const renamed = await read();
        const formula = (await book.getSheets()[0].range('B3').getFormulas())[0][0];
        await book
          .getSheets()[0]
          .range('A1')
          .setValues([[10]]);
        const recalculated = await read();
        const id = book.id;
        await book.close();
        closed = true;
        book = await openWorkbook(id, { database });
        closed = false;
        const reopened = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        const redone = await read();
        await book.renameNamedRange(name.id, 'OrderUnits');
        const renamedDefinition = (await book.getSheets()[0].range('B3').getFormulas())[0][0];
        await book.close();
        closed = true;
        book = await openWorkbook(id, { database });
        closed = false;
        const reopenedDefinition = (await book.getNamedRanges())[0].name;
        await book.removeNamedRange(name.id);
        const deletedDefinition = await read();
        await book.undo();
        const reopenedSheet = book.getSheets()[0];
        const range = reopenedSheet.range('B3').bounds;
        await reopenedSheet.setValidationRules([
          {
            id: 'require-total',
            range,
            rule: {
              kind: 'formula',
              expression: 'B3=OrderUnits*2',
              allowBlank: false,
              policy: 'reject',
            },
          },
        ]);
        await reopenedSheet.setConditionalFormats([
          {
            id: 'match-total',
            range,
            condition: { kind: 'formula', expression: 'B3=OrderUnits*2' },
            style: { bold: true },
            stopIfTrue: false,
          },
        ]);
        await book.renameNamedRange(name.id, 'ActiveUnits');
        const namedRuleStyle = await reopenedSheet.getConditionalStyles('B3');
        let rejectedNamedRule: string | undefined;
        try {
          await reopenedSheet.range('B3').setValues([[31]]);
        } catch (error) {
          rejectedNamedRule = (error as { code?: string }).code;
        }
        await book.setNamedRanges([
          ...(await book.getNamedRanges()),
          {
            id: 'cycle',
            name: 'CycleValue',
            scopeSheetId: null,
            target: { sheetId: reopenedSheet.id, range: reopenedSheet.range('A3').bounds },
          },
        ]);
        await reopenedSheet.range('A3').setFormulas([['=CycleValue']]);
        return {
          fromJSON,
          fromBinary,
          renamed,
          formula,
          recalculated,
          reopened,
          undone,
          redone,
          renamedDefinition,
          reopenedDefinition,
          deletedDefinition,
          restoredDefinition: await read(),
          namedRuleStyle,
          rejectedNamedRule,
          cycle: await reopenedSheet.range('A3').getValues(),
        };
      } finally {
        if (!closed) {
          await book.deleteStorage();
          await book.close();
        }
      }
    },
    { input: result.input as string, binary: result.binary as number[], url: modulePath('index') },
  );
  expect(installed).toEqual({
    fromJSON: [[18]],
    fromBinary: [[18]],
    renamed: [[18]],
    formula: "('Sales Quotes'!Units*2)",
    recalculated: [[20]],
    reopened: [[20]],
    undone: [[18]],
    redone: [[20]],
    renamedDefinition: "('Sales Quotes'!OrderUnits*2)",
    reopenedDefinition: 'OrderUnits',
    deletedDefinition: [[{ error: '#REF!' }]],
    restoredDefinition: [[20]],
    namedRuleStyle: [{ bold: true }],
    rejectedNamedRule: 'VALIDATION_REJECTED',
    cycle: [[{ error: '#CYCLE!' }]],
  });
});
