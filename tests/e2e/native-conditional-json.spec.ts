import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readForPoll } from './read-for-poll.js';

test('schema-5 JSON restores rules from streams and objects with atomic rejection', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (path) => {
    const { createWorkbook, openWorkbook, verifyJSON, conditionalWorkbookFileSchema } =
      (await import(/* @vite-ignore */ path)) as typeof import('@opensheetjs/core');
    const database = `conditional-json-${crypto.randomUUID()}`;
    const source = await createWorkbook(
      { sheets: [{ name: 'Data' }, { name: 'Rates' }] },
      { database },
    );
    const objectTarget = await createWorkbook({}, { database });
    let target = await createWorkbook({}, { database });
    const code = (work: Promise<unknown>) =>
      work.then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
    try {
      const [data, rates] = source.getSheets();
      await data.range('A1:B1').setValues([[1, 'Ready']]);
      await data.range('A66').setFormulas([['Rates!A1+A1']]);
      await data.range('A66').setStyle({ italic: true });
      await rates.range('A1').setValues([[8]]);
      await data.setValidationRules([
        {
          id: 'limit',
          range: data.range('A66').bounds,
          rule: { kind: 'number', operator: 'lt', first: 10, allowBlank: false, policy: 'reject' },
        },
        {
          id: 'positive',
          range: data.range('B2').bounds,
          rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: true, policy: 'warn' },
        },
      ]);
      const token = await data
        .range('B2')
        .setValues([[-2]])
        .then(
          () => '',
          (error: { details: { approval: string } }) => error.details.approval,
        );
      await source.confirmValidationWarning(token);
      await data.setConditionalFormats([
        {
          id: 'amount',
          range: data.range('A66').bounds,
          condition: { kind: 'formula', expression: 'Rates!A1=8' },
          style: { background: '#ffeebb' },
          stopIfTrue: true,
        },
      ]);
      await rates.setConditionalFormats([
        {
          id: 'rates',
          range: rates.range('A1').bounds,
          condition: { kind: 'number', operator: 'gte', first: 5 },
          style: { bold: true },
          stopIfTrue: false,
        },
      ]);
      const chunks: string[] = [];
      for await (const chunk of source.streamJSON()) chunks.push(chunk);
      const blob = new Blob(chunks, { type: 'application/json' });
      const file = conditionalWorkbookFileSchema.parse(JSON.parse(await blob.text()));
      const verified = await verifyJSON(blob);
      const materialized = await source.toNativeJSON();
      await objectTarget.importJSON(materialized);

      const [blank] = target.getSheets();
      await blank.range('A1').setValues([[77]]);
      await blank.range('A1').setValues([[88]]);
      await target.undo();
      const state = async () => ({
        revision: target.revision,
        bytes: (await target.storageStats()).bytes,
        redo: target.canRedo,
        value: await target.getSheets()[0].range('A1').getValues(),
      });
      const before = await state();
      const missing = structuredClone(file);
      Reflect.deleteProperty(missing.sheets[1], 'conditionalFormats');
      const badRange = structuredClone(file);
      badRange.sheets[0].conditionalFormats[0].range.endRow = 101;
      const hardFailure = structuredClone(file);
      hardFailure.sheets[1].blocks[0].data.numbers!.values[0] = 20;
      const malformed = [];
      for (const invalid of [missing, badRange, hardFailure]) {
        const encoded = new Blob([JSON.stringify(invalid)]);
        malformed.push({
          verify: await code(verifyJSON(encoded)),
          import: await code(target.importJSON(encoded)),
          state: await state(),
        });
      }
      const controller = new AbortController();
      const stop = target.onProgress(({ phase, completed }) => {
        if (phase === 'import-parse' && completed === verified.pages) controller.abort();
      });
      const aborted = await code(target.importJSON(blob.stream(), { signal: controller.signal }));
      stop();
      const afterAbort = await state();

      await target.importJSON(blob.stream());
      const id = target.id;
      await target.close();
      target = await openWorkbook(id, { database });
      const [restored, restoredRates] = target.getSheets();
      const restoredSnapshot = {
        rules: await restored.getConditionalFormats(),
        ratesRules: await restoredRates.getConditionalFormats(),
        hard: await code(restoredRates.range('A1').setValues([[20]])),
        warnedValue: await restored.range('B2').getValues(),
        value: await restored.range('A66').getValues(),
        appearance: await restored.getConditionalStyles('A66'),
        objectAppearance: await objectTarget.getSheets()[0].getConditionalStyles('A66'),
      };
      await restored.setConditionalFormats([]);
      await restoredRates.setConditionalFormats([]);
      const noFormats = await target.toNativeJSON();
      return {
        file,
        materialized,
        verified,
        before,
        malformed,
        aborted,
        afterAbort,
        restoredSnapshot,
        noFormats: noFormats.schemaVersion,
      };
    } finally {
      await Promise.all([
        source.deleteStorage(),
        objectTarget.deleteStorage(),
        target.deleteStorage(),
      ]);
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.file.schemaVersion).toBe(5);
  expect(result.materialized).toEqual(result.file);
  expect(result.verified).toMatchObject({ sheets: 2, pages: 3, cells: 5 });
  expect(result.malformed).toEqual([
    { verify: 'INVALID_ARGUMENT', import: 'INVALID_ARGUMENT', state: result.before },
    { verify: 'INVALID_ARGUMENT', import: 'INVALID_ARGUMENT', state: result.before },
    { verify: 'accepted', import: 'VALIDATION_REJECTED', state: result.before },
  ]);
  expect(result.aborted).toBe('ABORTED');
  expect(result.afterAbort).toEqual(result.before);
  expect(result.restoredSnapshot).toEqual({
    rules: result.file.sheets[0].conditionalFormats,
    ratesRules: result.file.sheets[1].conditionalFormats,
    hard: 'VALIDATION_REJECTED',
    warnedValue: [[-2]],
    value: [[9]],
    appearance: [{ italic: true, background: '#ffeebb' }],
    objectAppearance: [{ italic: true, background: '#ffeebb' }],
  });
  expect(result.noFormats).toBe(4);
});

test('the playground exports and restores conditional formats as native JSON', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([[42]]);
    await sheet.setConditionalFormats([
      {
        id: 'positive',
        range: sheet.range('A1').bounds,
        condition: { kind: 'number', operator: 'gt', first: 0 },
        style: { bold: true },
        stopIfTrue: true,
      },
    ]);
  });
  await page.locator('#export-xlsx').click();
  await expect(page.locator('#notice')).toContainText(
    'XLSX export cannot represent conditional formatting',
  );
  const download = page.waitForEvent('download');
  await page.locator('#save-json').click();
  const saved = await download;
  const buffer = await readFile((await saved.path())!);
  expect(JSON.parse(buffer.toString('utf8')).schemaVersion).toBe(5);
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.setConditionalFormats([]);
    await sheet.range('A1').setValues([[99]]);
  });
  await page
    .locator('#file')
    .setInputFiles({ name: saved.suggestedFilename(), mimeType: 'application/json', buffer });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[42]]);
  const restored = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    return {
      value: await sheet.range('A1').getValues(),
      styles: await sheet.getConditionalStyles('A1'),
      rules: await sheet.getConditionalFormats(),
    };
  });
  expect(restored.value).toEqual([[42]]);
  expect(restored.styles[0]).toMatchObject({ bold: true });
  expect(restored.rules[0].id).toBe('positive');
});
