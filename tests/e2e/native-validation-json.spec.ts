import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readForPoll } from './read-for-poll.js';

test('schema-4 JSON restores rule semantics and rejects corrupt replacements atomically', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (path) => {
    const {
      Workbook,
      createWorkbook,
      createWorkbookFile,
      openWorkbook,
      verifyJSON,
      validationWorkbookFileSchema,
    } = (await import(
      /* @vite-ignore */ path
    )) as typeof import('../../packages/core/src/index.js');
    const database = `native-validation-json-${crypto.randomUUID()}`;
    const file = createWorkbookFile({
      sheets: [{ name: 'Data', rows: 70, columns: 3 }, { name: 'Rates' }],
    });
    file.dateSystem = '1904';
    file.sheets[1].hidden = true;
    file.extensions = { evidence: 'validation JSON' };
    const source = await new Workbook(file, { database }).ready();
    let target = await createWorkbook({}, { database });
    const objectTarget = await createWorkbook({}, { database });
    const failure = (pending: Promise<unknown>) =>
      pending.then(
        () => ({ code: 'published', details: undefined }),
        (error: { code: string; details?: { approval?: string } }) => ({
          code: error.code,
          details: error.details,
        }),
      );
    try {
      const [data, rates] = source.getSheets();
      await data.range('A1').setValues([[-0]]);
      await data.range('B1').setValues([[2]]);
      await rates.range('A1').setValues([[20]]);
      await data.range('A66').setFormulas([['B1+Rates!A1']]);
      await data.range('A66').setStyle({ numberFormat: '0.00', bold: true });
      await data.range('A66').setNote('cross-sheet subtotal');
      await data.setValidationRules([
        {
          id: 'subtotal',
          range: data.range('A66').bounds,
          rule: { kind: 'formula', expression: 'A66<30', policy: 'reject', allowBlank: false },
        },
        {
          id: 'warn',
          range: data.range('B2').bounds,
          rule: { kind: 'number', operator: 'gte', first: 0, policy: 'warn', allowBlank: true },
        },
      ]);
      const warning = await failure(data.range('B2').setValues([[-5]]));
      await source.confirmValidationWarning(warning.details!.approval!);
      const pieces: string[] = [];
      for await (const piece of source.streamJSON()) pieces.push(piece);
      const blob = new Blob(pieces);
      const content = validationWorkbookFileSchema.parse(JSON.parse(await blob.text()));
      const verified = await verifyJSON(blob);
      const legacy = {
        object: (await failure(source.toJSON())).code,
        binary: (await failure(source.streamBinary().next())).code,
      };
      const old = target.getSheets()[0];
      await old.range('A1').setValues([[77]]);
      await old.range('A1').setValues([[88]]);
      await target.undo();
      const state = async () => ({
        revision: target.revision,
        bytes: (await target.storageStats()).bytes,
        redo: target.canRedo,
        value: await target.getSheets()[0].range('A1').getValues(),
      });
      const previous = await state();
      const missingRules = structuredClone(content);
      Reflect.deleteProperty(missingRules.sheets[1], 'validation');
      const badBounds = structuredClone(content);
      badBounds.sheets[0].validation[0].range.endRow = 71;
      const invalidFormulaResult = structuredClone(content);
      invalidFormulaResult.sheets[1].blocks[0].data.numbers!.values[0] = 45;
      const malformed = [];
      for (const candidate of [missingRules, badBounds, invalidFormulaResult]) {
        const rejected = await failure(target.importJSON(new Blob([JSON.stringify(candidate)])));
        malformed.push({
          code: rejected.code,
          unchanged: JSON.stringify(await state()) === JSON.stringify(previous),
        });
      }
      const binaryPieces: BlobPart[] = [];
      for await (const piece of target.streamBinary()) binaryPieces.push(piece as BlobPart);
      const withBinaryField = { ...content, binary: new Blob(binaryPieces) };
      const embedded = await failure(target.importJSON(withBinaryField));
      malformed.push({
        code: embedded.code,
        unchanged: JSON.stringify(await state()) === JSON.stringify(previous),
      });
      const controller = new AbortController();
      let didCancel!: () => void;
      const cancelled = new Promise<void>((resolve) => {
        didCancel = resolve;
      });
      const stream = new ReadableStream<Uint8Array>({
        start(stream) {
          stream.enqueue(new TextEncoder().encode(pieces.slice(0, -1).join('')));
        },
        cancel: didCancel,
      });
      const stop = target.onProgress((progress) => {
        if (progress.phase === 'import-parse' && progress.completed === verified.pages)
          controller.abort();
      });
      let interruption;
      try {
        const aborted = await failure(target.importJSON(stream, { signal: controller.signal }));
        await cancelled;
        interruption = {
          code: aborted.code,
          unchanged: JSON.stringify(await state()) === JSON.stringify(previous),
        };
      } finally {
        stop();
      }
      await target.importJSON(blob);
      await objectTarget.importJSON(content);
      const fromObject = await objectTarget.getSheets()[0].getValidationRules();
      const targetId = target.id;
      await target.close();
      target = await openWorkbook(targetId, { database });
      const [restored, restoredRates] = target.getSheets();
      const rules = await restored.getValidationRules();
      const reads = {
        negativeZero: Object.is((await restored.range('A1').getValues())[0][0], -0),
        display: await restored.range('A66').getDisplayValues(),
        note: await restored.range('A66').getNotes(),
        savedWarning: await restored.range('B2').getValues(),
        dateSystem: target.metadata.dateSystem,
        extensions: target.metadata.extensions,
        hidden: target.sheetData(restoredRates.id).hidden,
      };
      await restoredRates.range('B1').setValues([[9]]);
      const rejectedAfterOpen = (await failure(restoredRates.range('A1').setValues([[45]]))).code;
      return {
        schema: content.schemaVersion,
        verified,
        sourceId: source.id,
        fileRules: content.sheets.map((sheet) => sheet.validation),
        legacy,
        malformed,
        interruption,
        fromObject,
        rules,
        reads,
        rejectedAfterOpen,
      };
    } finally {
      await target.deleteStorage();
      await source.deleteStorage();
      await objectTarget.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result).toMatchObject({
    schema: 4,
    verified: { workbookId: result.sourceId, sheets: 2, pages: 3, cells: 5 },
    legacy: { object: 'UNSUPPORTED_FEATURE', binary: 'UNSUPPORTED_FEATURE' },
    malformed: [
      { code: 'INVALID_ARGUMENT', unchanged: true },
      { code: 'INVALID_ARGUMENT', unchanged: true },
      { code: 'VALIDATION_REJECTED', unchanged: true },
      { code: 'INVALID_ARGUMENT', unchanged: true },
    ],
    interruption: { code: 'ABORTED', unchanged: true },
    reads: {
      negativeZero: true,
      display: [['22.00']],
      note: [['cross-sheet subtotal']],
      savedWarning: [[-5]],
      dateSystem: '1904',
      extensions: { evidence: 'validation JSON' },
      hidden: true,
    },
    rejectedAfterOpen: 'VALIDATION_REJECTED',
  });
  expect(result.fileRules[1]).toEqual([]);
  expect(result.rules).toEqual(result.fileRules[0]);
  expect(result.fromObject).toEqual(result.rules);
});

test('the playground Save and Import controls round-trip rules in a JSON backup', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.range('A1').setValues([[21]]);
    await sheet.setValidationRules([
      {
        id: 'positive',
        range: sheet.range('A1').bounds,
        rule: { kind: 'number', operator: 'gt', first: 0, policy: 'reject', allowBlank: false },
      },
    ]);
  });
  const download = page.waitForEvent('download');
  await page.locator('#save-native').click();
  const saved = await download;
  expect(saved.suggestedFilename()).toMatch(/\.opensheet\.json$/);
  const bytes = await readFile((await saved.path())!);
  expect(JSON.parse(bytes.toString('utf8')).schemaVersion).toBe(4);
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.setValidationRules([]);
    await sheet.range('A1').setValues([[99]]);
  });
  await page.locator('#file').setInputFiles({
    name: saved.suggestedFilename(),
    mimeType: 'application/json',
    buffer: bytes,
  });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[21]]);
  const result = await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    return sheet
      .range('A1')
      .setValues([[-1]])
      .then(
        () => 'published',
        (error: { code: string }) => error.code,
      );
  });
  expect(result).toBe('VALIDATION_REJECTED');
});
