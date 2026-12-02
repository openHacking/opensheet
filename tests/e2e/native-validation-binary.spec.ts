import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readForPoll } from './read-for-poll.js';

test('native binary backups preserve rules, prove their source revision and reject version mismatches', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (root) => {
    const { BinaryReader, createWorkbook, compareBinaryBackup, openWorkbook, verifyBinary } =
      (await import(
        /* @vite-ignore */ root + 'index.ts'
      )) as typeof import('../../packages/core/src/index.js');
    const { readBinary, writeBinary } = (await import(
      /* @vite-ignore */ root + 'binary-file.ts'
    )) as typeof import('../../packages/core/src/binary-file.js');
    const database = `binary-validation-${crypto.randomUUID()}`;
    const source = await createWorkbook(
      { sheets: [{ name: 'Data', rows: 70 }, { name: 'Rates' }] },
      { database },
    );
    let target = await createWorkbook({}, { database });
    const backup = async (book: typeof source) => {
      const chunks: BlobPart[] = [];
      for await (const chunk of book.streamBinary()) chunks.push(chunk as BlobPart);
      return new Blob(chunks);
    };
    const code = (pending: Promise<unknown>) =>
      pending.then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
    try {
      const [data, rates] = source.getSheets();
      await data.range('A1').setValues([[-0]]);
      await data.range('A66').setFormulas([['Rates!A1']]);
      await rates.range('A1').setValues([[12]]);
      await data.range('A66').setStyle({ bold: true, numberFormat: '0.00' });
      await data.setValidationRules([
        {
          id: 'hard',
          range: data.range('A66').bounds,
          rule: { kind: 'number', operator: 'lt', first: 20, allowBlank: false, policy: 'reject' },
        },
        {
          id: 'soft',
          range: data.range('B1').bounds,
          rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: true, policy: 'warn' },
        },
        {
          id: 'serial',
          range: data.range('C1').bounds,
          rule: {
            kind: 'date',
            operator: 'between',
            first: 59,
            second: 61,
            allowBlank: true,
            policy: 'reject',
          },
        },
        {
          id: 'short-text',
          range: data.range('D1').bounds,
          rule: {
            kind: 'textLength',
            operator: 'lte',
            first: 3,
            allowBlank: true,
            policy: 'reject',
          },
        },
        {
          id: 'typed',
          range: data.range('E1').bounds,
          rule: { kind: 'list', values: ['1', 1, false], allowBlank: true, policy: 'reject' },
        },
        {
          id: 'expression',
          range: data.range('F1').bounds,
          rule: { kind: 'formula', expression: 'F1>0', allowBlank: true, policy: 'reject' },
        },
      ]);
      const approval = await data
        .range('B1')
        .setValues([[-3]])
        .then(
          () => undefined,
          (error: { details?: { approval?: string } }) => error.details?.approval,
        );
      await source.confirmValidationWarning(approval!);
      const legacy = await backup(target);
      const binary = await backup(source);
      const byte = async (blob: Blob) => new Uint8Array(await blob.slice(3, 4).arrayBuffer())[0];
      const reader = await BinaryReader.open(binary);
      if (reader.metadata.schemaVersion !== 4) throw new Error('Expected rule-bearing metadata');
      const metadata = reader.metadata;
      const verified = await verifyBinary(binary);
      const compared = await compareBinaryBackup(source, binary);
      const audited = await source.verifyMigrationBackup(binary);
      const pageVersion = (await reader.page(0))[3];

      const damagedMetadata = async (mutate: (file: typeof metadata) => void) => {
        const content = structuredClone(metadata);
        mutate(content);
        async function* pages() {
          for (let i = 0; i < reader.directory.length; i++)
            yield { ...reader.directory[i], bytes: await reader.page(i) };
        }
        const chunks: BlobPart[] = [];
        for await (const chunk of writeBinary(content, pages())) chunks.push(chunk as BlobPart);
        return new Blob(chunks);
      };
      const validButDifferent = await damagedMetadata((file) => {
        const rule = file.sheets[0].validation[0].rule;
        if (rule.kind === 'number') rule.first = 30;
      });
      const mismatch = await code(source.verifyMigrationBackup(validButDifferent));
      const invalidRules = await damagedMetadata((file) => {
        file.sheets[0].validation[0].range.endRow = 89;
      });
      const violatesHardRule = await damagedMetadata((file) => {
        const rule = file.sheets[0].validation[0].rule;
        if (rule.kind === 'number') rule.first = 9;
      });
      const retag = async (blob: Blob, version: number) =>
        new Blob([blob.slice(0, 3), Uint8Array.of(version), blob.slice(4)]);
      const state = async () => ({
        revision: target.revision,
        bytes: (await target.storageStats()).bytes,
        value: await target.getSheets()[0].range('A1').getValues(),
      });
      const before = await state();
      const rejected = [];
      for (const candidate of [
        await retag(binary, 3),
        await retag(legacy, 4),
        invalidRules,
        violatesHardRule,
      ]) {
        rejected.push({
          verify: await code(verifyBinary(candidate)),
          import: await code(target.importBinary(candidate)),
          unchanged: JSON.stringify(await state()) === JSON.stringify(before),
        });
      }
      const controller = new AbortController();
      let didCancel!: () => void;
      const cancelled = new Promise<void>((resolve) => {
        didCancel = resolve;
      });
      const prefix = new Uint8Array(await binary.slice(0, -24).arrayBuffer());
      const stream = new ReadableStream<Uint8Array>({
        start(reader) {
          reader.enqueue(prefix);
        },
        cancel: didCancel,
      });
      const stop = target.onProgress(({ phase, completed }) => {
        if (phase === 'import-parse' && completed === verified.pages) controller.abort();
      });
      let interruption;
      try {
        const aborted = await code(target.importBinary(stream, { signal: controller.signal }));
        await cancelled;
        interruption = {
          code: aborted,
          unchanged: JSON.stringify(await state()) === JSON.stringify(before),
        };
      } finally {
        stop();
      }
      await target.importMigrationBackup(source, binary);
      const id = target.id;
      await target.close();
      target = await openWorkbook(id, { database });
      const [restored, inputs] = target.getSheets();
      const restoredState = {
        negativeZero: Object.is((await restored.range('A1').getValues())[0][0], -0),
        display: await restored.range('A66').getDisplayValues(),
        warningValue: await restored.range('B1').getValues(),
        rules: await restored.getValidationRules(),
        hardReject: await code(inputs.range('A1').setValues([[99]])),
        unrelated: await code(inputs.range('B1').setValues([[5]])),
        typedRejections: [
          await code(restored.range('C1').setValues([['60']])),
          await code(restored.range('D1').setValues([['🙃abc']])),
          await code(restored.range('E1').setValues([[true]])),
          await code(restored.range('F1').setValues([[-1]])),
        ],
        typedAccepted: await code(restored.range('C1:F1').setValues([[60, '🙃ok', false, 1]])),
      };
      return {
        version: await byte(binary),
        legacyVersion: await byte(legacy),
        pageVersion,
        verified,
        compared,
        auditedRevision: audited.revision,
        sourceRevision: source.revision,
        sourceId: source.id,
        mismatch,
        rejected,
        interruption,
        restoredState,
        fileRules: metadata.sheets[0].validation,
      };
    } finally {
      await source.deleteStorage();
      await target.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/`);
  expect(result).toMatchObject({
    version: 4,
    legacyVersion: 3,
    pageVersion: 3,
    verified: { workbookId: result.sourceId, sheets: 2, pages: 3, cells: 4 },
    compared: { matches: true, revision: result.sourceRevision },
    auditedRevision: result.sourceRevision,
    mismatch: 'BACKUP_MISMATCH',
    rejected: [
      { verify: 'UNSUPPORTED_VERSION', import: 'UNSUPPORTED_VERSION', unchanged: true },
      { verify: 'INVALID_ARGUMENT', import: 'INVALID_ARGUMENT', unchanged: true },
      { verify: 'INVALID_ARGUMENT', import: 'INVALID_ARGUMENT', unchanged: true },
      { verify: 'accepted', import: 'VALIDATION_REJECTED', unchanged: true },
    ],
    interruption: { code: 'ABORTED', unchanged: true },
    restoredState: {
      negativeZero: true,
      display: [['12.00']],
      warningValue: [[-3]],
      rules: result.fileRules,
      hardReject: 'VALIDATION_REJECTED',
      unrelated: 'accepted',
      typedRejections: Array(4).fill('VALIDATION_REJECTED'),
      typedAccepted: 'accepted',
    },
  });
});

test('playground Save restores rule-bearing binary backups through Import', async ({ page }) => {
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
  expect(saved.suggestedFilename()).toMatch(/\.opensheet$/);
  const bytes = await readFile((await saved.path())!);
  expect(Array.from(bytes.subarray(0, 4))).toEqual([79, 83, 66, 4]);
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.setValidationRules([]);
    await sheet.range('A1').setValues([[99]]);
  });
  await page.locator('#file').setInputFiles({
    name: saved.suggestedFilename(),
    mimeType: 'application/octet-stream',
    buffer: bytes,
  });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[21]]);
  const rejection = await page.evaluate(() =>
    window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([[-1]])
      .then(
        () => 'published',
        (error: { code: string }) => error.code,
      ),
  );
  expect(rejection).toBe('VALIDATION_REJECTED');
});
