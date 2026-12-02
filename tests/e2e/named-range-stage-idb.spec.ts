import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

test('preflights named-range JSON in a Worker without publishing workbook metadata', async ({
  page,
}) => {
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
  const refusal = await page.evaluate(
    async ({ input, binary }) => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1').setValues([['retained']]);
      const revision = book.revision;
      let jsonCode: string | undefined;
      let binaryCode: string | undefined;
      try {
        await book.importJSON(input);
      } catch (error) {
        jsonCode = (error as { code?: string }).code;
      }
      try {
        await book.importBinary(Uint8Array.from(binary));
      } catch (error) {
        binaryCode = (error as { code?: string }).code;
      }
      return {
        jsonCode,
        binaryCode,
        sameRevision: book.revision === revision,
        value: await sheet.range('A1').getValues(),
      };
    },
    { input: result.input as string, binary: result.binary as number[] },
  );
  expect(refusal).toEqual({
    jsonCode: 'UNSUPPORTED_VERSION',
    binaryCode: 'UNSUPPORTED_VERSION',
    sameRevision: true,
    value: [['retained']],
  });
});
