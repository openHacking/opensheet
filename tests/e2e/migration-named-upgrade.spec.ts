import { expect, test } from '@playwright/test';
import type { Workbook } from '@opensheetjs/core';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('a guarded upgrade publishes native schema 6 while retaining older rules and source history', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ coreUrl);
    const storage = { database: 'migration-named-upgrade' };
    const source: Workbook = await createWorkbook(
      { sheets: [{ name: 'Original', rows: 66, columns: 2 }] },
      storage,
    );
    let target: Workbook = await createWorkbook({}, storage);
    const save = async (book: Workbook) => {
      const chunks: BlobPart[] = [];
      for await (const part of book.streamBinary()) chunks.push(part as BlobPart);
      return new Blob(chunks);
    };
    const containerVersion = async (blob: Blob) =>
      new Uint8Array(await blob.slice(3, 4).arrayBuffer())[0];
    const [sheet] = source.getSheets();
    const range = sheet.range('A1').bounds;
    try {
      await sheet.range('A1').setValues([[5]]);
      await sheet.range('A65').setValues([[-0]]);
      await sheet.range('B65').setFormulas([['A1*2']]);
      await sheet.range('B65').setStyle({ bold: true, numberFormat: '0.00' });
      await sheet.range('B65').setNote('Keep this note');
      const results = [];
      for (const version of [3, 4, 5, 6]) {
        if (version === 4)
          await sheet.setValidationRules([
            {
              id: 'positive',
              range,
              rule: { kind: 'formula', expression: 'A1>0', allowBlank: false, policy: 'reject' },
            },
          ]);
        if (version === 5)
          await sheet.setConditionalFormats([
            {
              id: 'positive-style',
              range,
              condition: { kind: 'formula', expression: 'A1>0' },
              style: { italic: true },
              stopIfTrue: false,
            },
          ]);
        if (version === 6) {
          await source.setNamedRanges([
            {
              id: 'quantity',
              name: 'Quantity',
              scopeSheetId: null,
              target: { sheetId: sheet.id, range },
            },
          ]);
          await sheet.range('B65').setFormulas([['Quantity*2']]);
        }
        await sheet.range('A66').setValues([['redo marker']]);
        await source.undo();
        const verified = await source.verifyHistory();
        const backup = await save(source);
        await target.importMigrationBackup(source, backup, { upgradeToNamedRanges: true });
        const id = target.id;
        await target.close();
        target = await openWorkbook(id, storage);
        const [copy] = target.getSheets();
        const destination = await target.toNativeJSON();
        const guardBefore = target.revision;
        const rejectedRule =
          version < 4 ||
          (await copy
            .range('A1')
            .setValues([[-1]])
            .then(
              () => false,
              (error: { code: string }) =>
                error.code === 'VALIDATION_REJECTED' && guardBefore === target.revision,
            ));
        results.push({
          sourceVersion: await containerVersion(backup),
          targetVersion: await containerVersion(await save(target)),
          jsonVersion: destination.schemaVersion,
          usesNames: target.usesNamedFormulas(),
          names: (await target.getNamedRanges()).map(({ name }) => name),
          preserved:
            JSON.stringify({
              rules: await copy.getValidationRules(),
              styles: await copy.getConditionalFormats(),
            }) ===
            JSON.stringify({
              rules: await sheet.getValidationRules(),
              styles: await sheet.getConditionalFormats(),
            }),
          rejectedRule,
          negativeZero: Object.is((await copy.range('A65').getValues())[0][0], -0),
          display: (await copy.range('B65').getDisplayValues())[0][0],
          formula: (await copy.range('B65').getFormulas())[0][0],
          note: (await copy.range('B65').getNotes())[0][0],
          sourceHistory:
            source.canRedo &&
            JSON.stringify(await source.verifyHistory()) === JSON.stringify(verified),
          freshHistory: !target.canUndo && !target.canRedo,
        });
      }
      return results;
    } finally {
      await target.deleteStorage();
      await source.deleteStorage();
    }
  }, coreUrl);
  expect(result).toEqual(
    [3, 4, 5, 6].map((version) => ({
      sourceVersion: version,
      targetVersion: 6,
      jsonVersion: 6,
      usesNames: true,
      names: version === 6 ? ['Quantity'] : [],
      preserved: true,
      rejectedRule: true,
      negativeZero: true,
      display: '10.00',
      formula: version === 6 ? 'Quantity*2' : 'A1*2',
      note: 'Keep this note',
      sourceHistory: true,
      freshHistory: true,
    })),
  );
});

for (const expression of ['IF(FALSE,FutureRate,7)', 'FutureRate+']) {
  test(`rejects ${expression} before staging a meaning-changing named upgrade`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ coreUrl, expression }) => {
        const { createWorkbook } = await import(/* @vite-ignore */ coreUrl);
        const source: Workbook = await createWorkbook({});
        const target: Workbook = await createWorkbook({});
        try {
          const [sheet] = source.getSheets();
          await sheet.range('A1').setFormulas([[expression]]);
          const parts: BlobPart[] = [];
          for await (const part of source.streamBinary()) parts.push(part as BlobPart);
          const backup = new Blob(parts);
          const [previous] = target.getSheets();
          await previous.range('A1').setValues([[23]]);
          await previous.range('A1').setValues([[31]]);
          await target.undo();
          const read = async () => ({
            revision: target.revision,
            bytes: (await target.storageStats()).bytes,
            values: await previous.range('A1').getValues(),
            canRedo: target.canRedo,
          });
          const before = await read();
          let staged = 0;
          const stop = target.onProgress(({ phase }) => {
            if (phase === 'import-parse') staged++;
          });
          const failure = await target
            .importMigrationBackup(source, backup, { upgradeToNamedRanges: true })
            .then(
              () => ({ code: 'accepted', message: '' }),
              (error: { code?: string; message: string }) => ({
                code: error.code,
                message: error.message,
              }),
            );
          stop();
          const after = await read();
          await target.importMigrationBackup(source, backup);
          return {
            failure,
            staged,
            before,
            after,
            preserved: await target.getSheets()[0].range('A1').getValues(),
            usesNames: target.usesNamedFormulas(),
          };
        } finally {
          await target.deleteStorage();
          await source.deleteStorage();
        }
      },
      { coreUrl, expression },
    );
    expect(result.failure.code).toBe('UNSUPPORTED_FEATURE');
    expect(result.failure.message).toContain('Sheet1!A1');
    expect(result.staged).toBe(0);
    expect(result.before).toMatchObject({ values: [[23]], canRedo: true });
    expect(result.after).toEqual(result.before);
    expect(result.preserved).toEqual([[{ error: '#NAME?' }]]);
    expect(result.usesNames).toBe(false);
  });
}
