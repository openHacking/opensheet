import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readForPoll } from './read-for-poll.js';

test('OSB5 preserves ordered rules and verifies them against the source revision', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (root) => {
    const { BinaryReader, compareBinaryBackup, createWorkbook, openWorkbook, verifyBinary } =
      (await import(/* @vite-ignore */ root + 'index.ts')) as typeof import('@opensheetjs/core');
    const { writeBinary } = (await import(
      /* @vite-ignore */ root + 'binary-file.ts'
    )) as typeof import('../../packages/core/src/binary-file.js');
    const database = `conditional-binary-${crypto.randomUUID()}`;
    const source = await createWorkbook(
      { sheets: [{ name: 'Data' }, { name: 'Rates' }] },
      { database },
    );
    let target = await createWorkbook({}, { database });
    const code = (job: Promise<unknown>) =>
      job.then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
    const backup = async (book: typeof source) => {
      const parts: BlobPart[] = [];
      for await (const chunk of book.streamBinary()) parts.push(chunk as BlobPart);
      return new Blob(parts);
    };
    try {
      const [data, rates] = source.getSheets();
      const cell = data.range('A66');
      await rates.range('A1').setValues([[12]]);
      await cell.setFormulas([['Rates!A1']]);
      await cell.setStyle({ italic: true });
      await data.setValidationRules([
        {
          id: 'limit',
          range: cell.bounds,
          rule: { kind: 'number', operator: 'lt', first: 20, policy: 'reject', allowBlank: false },
        },
      ]);
      const validationOnly = await backup(source);
      await data.setConditionalFormats([
        {
          id: 'formula',
          range: cell.bounds,
          condition: { kind: 'formula', expression: 'Rates!A1=12' },
          style: { bold: true },
          stopIfTrue: true,
        },
        {
          id: 'fallback',
          range: cell.bounds,
          condition: { kind: 'number', operator: 'gt', first: 0 },
          style: { underline: true },
          stopIfTrue: false,
        },
      ]);
      const binary = await backup(source);
      const reader = await BinaryReader.open(binary);
      if (reader.metadata.schemaVersion !== 5) throw new Error('Expected schema 5');
      const metadata = reader.metadata;
      const verified = await verifyBinary(binary);
      const compared = await compareBinaryBackup(source, binary);
      const audited = await source.verifyMigrationBackup(binary);
      const byte = async (value: Blob) => new Uint8Array(await value.slice(3, 4).arrayBuffer())[0];
      const retag = (value: Blob, version: number) =>
        new Blob([value.slice(0, 3), Uint8Array.of(version), value.slice(4)]);
      const editMetadata = async (edit: (file: typeof metadata) => void) => {
        const copy = structuredClone(metadata);
        edit(copy);
        async function* pages() {
          for (let i = 0; i < reader.directory.length; i++)
            yield { ...reader.directory[i], bytes: await reader.page(i) };
        }
        const parts: BlobPart[] = [];
        for await (const chunk of writeBinary(copy, pages())) parts.push(chunk as BlobPart);
        return new Blob(parts);
      };
      const reversed = await editMetadata((file) => file.sheets[0].conditionalFormats.reverse());
      const mismatch = await code(source.verifyMigrationBackup(reversed));
      const invalidRange = await editMetadata((file) => {
        file.sheets[0].conditionalFormats[0].range.endRow = 101;
      });
      const missingRules = await editMetadata((file) => {
        Reflect.deleteProperty(file.sheets[1], 'conditionalFormats');
      });
      const violatesHardRule = await editMetadata((file) => {
        const rule = file.sheets[0].validation[0].rule;
        if (rule.kind === 'number') rule.first = 10;
      });
      const targetCell = target.getSheets()[0].range('A1');
      await targetCell.setValues([[77]]);
      await targetCell.setValues([[88]]);
      await target.undo();
      const state = async () => ({
        revision: target.revision,
        bytes: (await target.storageStats()).bytes,
        redo: target.canRedo,
        value: await targetCell.getValues(),
      });
      const before = await state();
      const rejected = [];
      for (const invalid of [
        retag(binary, 4),
        retag(validationOnly, 5),
        missingRules,
        invalidRange,
        violatesHardRule,
      ]) {
        rejected.push({
          randomAccess: await code(BinaryReader.open(invalid)),
          verify: await code(verifyBinary(invalid)),
          import: await code(target.importBinary(invalid)),
          unchanged: JSON.stringify(await state()) === JSON.stringify(before),
        });
      }
      const controller = new AbortController();
      const prefix = new Uint8Array(await binary.slice(0, -24).arrayBuffer());
      const stream = new ReadableStream<Uint8Array>({
        start(input) {
          input.enqueue(prefix);
        },
      });
      const stop = target.onProgress(({ phase, completed }) => {
        if (phase === 'import-parse' && completed === verified.pages) controller.abort();
      });
      let abort: string;
      try {
        abort = await code(target.importBinary(stream, { signal: controller.signal }));
      } finally {
        stop();
      }
      const interruption = {
        abort,
        unchanged: JSON.stringify(await state()) === JSON.stringify(before),
      };
      await target.importMigrationBackup(source, binary);
      const id = target.id;
      await target.close();
      target = await openWorkbook(id, { database });
      const [restored, inputs] = target.getSheets();
      const value = await restored.range('A66').getValues();
      const rules = await restored.getConditionalFormats();
      const originalStyle = await restored.getConditionalStyles('A66');
      const base = (
        await target.readCells(restored.id, restored.range('A66').bounds, { fields: ['style'] })
      ).cells[0].style;
      await inputs.range('A1').setValues([[8]]);
      const editedStyle = await restored.getConditionalStyles('A66');
      const hardReject = await code(inputs.range('A1').setValues([[20]]));
      await restored.setConditionalFormats([]);
      return {
        header: await byte(binary),
        pageVersion: (await reader.page(0))[3],
        validationOnly: await byte(await backup(target)),
        verified,
        compared,
        revision: source.revision,
        sourceId: source.id,
        audited: audited.revision,
        mismatch,
        rejected,
        interruption,
        value,
        rules,
        base,
        originalStyle,
        editedStyle,
        hardReject,
      };
    } finally {
      await source.deleteStorage();
      await target.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/`);

  const malformed = {
    randomAccess: 'INVALID_ARGUMENT',
    verify: 'INVALID_ARGUMENT',
    import: 'INVALID_ARGUMENT',
    unchanged: true,
  };
  expect(result).toMatchObject({
    header: 5,
    pageVersion: 3,
    validationOnly: 4,
    verified: { workbookId: result.sourceId, sheets: 2, pages: 2, cells: 2 },
    compared: { matches: true, revision: result.revision },
    audited: result.revision,
    mismatch: 'BACKUP_MISMATCH',
    rejected: [
      ...Array(4).fill(malformed),
      {
        randomAccess: 'accepted',
        verify: 'accepted',
        import: 'VALIDATION_REJECTED',
        unchanged: true,
      },
    ],
    interruption: { abort: 'ABORTED', unchanged: true },
    value: [[12]],
    rules: [{ id: 'formula' }, { id: 'fallback' }],
    base: { italic: true },
    originalStyle: [{ italic: true, bold: true }],
    editedStyle: [{ italic: true, underline: true }],
    hardReject: 'VALIDATION_REJECTED',
  });
  expect(result.originalStyle[0]).not.toHaveProperty('underline');
});

test('playground Save and Import retain conditional styles', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    const cell = sheet.range('A1');
    await cell.setValues([[42]]);
    await sheet.setConditionalFormats([
      {
        id: 'positive',
        range: cell.bounds,
        condition: { kind: 'number', operator: 'gt', first: 0 },
        style: { bold: true },
        stopIfTrue: true,
      },
    ]);
  });
  const download = page.waitForEvent('download');
  await page.locator('#save-native').click();
  const saved = await download;
  const buffer = await readFile((await saved.path())!);
  expect(Array.from(buffer.subarray(0, 4))).toEqual([79, 83, 66, 5]);
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.setConditionalFormats([]);
    await sheet.range('A1').setValues([[99]]);
  });
  await page.locator('#file').setInputFiles({
    name: saved.suggestedFilename(),
    mimeType: 'application/octet-stream',
    buffer,
  });
  await expect.poll(() => readForPoll(page, 'A1')).toEqual([[42]]);
  const style = await page.evaluate(() =>
    window.opensheet.getWorkbook().getSheets()[0].getConditionalStyles('A1'),
  );
  expect(style).toMatchObject([{ bold: true }]);
});
