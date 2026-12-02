import { expect, test } from '@playwright/test';

test('checks the same native snapshot across page ordering and compression', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (root) => {
    const { createWorkbook } = await import(/* @vite-ignore */ `${root}/index.ts`);
    const { readBinary, writeBinary } = await import(/* @vite-ignore */ `${root}/binary-file.ts`);
    const { decodeBlock, encodeBlock } = await import(/* @vite-ignore */ `${root}/block-codec.ts`);
    const book = await createWorkbook({ sheets: [{ name: 'Migration', rows: 70, columns: 3 }] });
    try {
      const sheet = book.getSheets()[0];
      await sheet
        .range('A1:A64')
        .setValues(Array.from({ length: 64 }, () => ['same long ' + 'value '.repeat(50)]));
      await sheet.range('A65:B65').setValues([[19, 23]]);
      await sheet.range('B65').setStyle({ bold: true });
      await sheet.range('C65').setFormulas([['SUM(A65:B65)']]);
      await sheet.range('C65').setStyle({ bold: true, numberFormat: '0.00' });
      await book.undo();
      const revision = book.revision;
      const chunks: BlobPart[] = [];
      for await (const chunk of book.streamBinary()) chunks.push(chunk as BlobPart);
      const saved = new Blob(chunks);
      const native = await book.verifyMigrationBackup(saved);
      const items = readBinary(saved);
      const { metadata } = (await items.next()).value!;
      const pages: { sheet: number; row: number; column: number; bytes: Uint8Array }[] = [];
      for await (const item of items) pages.push(item);
      const compression = globalThis.CompressionStream;
      const rewrite = async (): Promise<Blob> => {
        const parts: BlobPart[] = [];
        async function* reversed() {
          yield* [...pages].reverse();
        }
        try {
          Reflect.set(globalThis, 'CompressionStream', undefined);
          const reordered = Object.fromEntries(Object.entries(metadata).reverse());
          for await (const part of writeBinary(reordered, reversed())) parts.push(part as BlobPart);
        } finally {
          Reflect.set(globalThis, 'CompressionStream', compression);
        }
        return new Blob(parts);
      };
      const rewritten = await rewrite();
      const verified = await book.verifyMigrationBackup(rewritten);
      const last = pages.at(-1)!;
      const decoded = decodeBlock(last.bytes);
      const cells = decoded.cells;
      cells['64:0'].input = { type: 'number', value: 777 };
      last.bytes = encodeBlock(cells, [], [], {});
      const mismatch = await book.verifyMigrationBackup(await rewrite()).then(
        () => 'verified',
        (error: { code: string }) => error.code,
      );
      const truncated = await book.verifyMigrationBackup(saved.slice(0, saved.size - 1)).then(
        () => 'verified',
        (error: { code: string }) => error.code,
      );
      const controller = new AbortController();
      controller.abort();
      const cancelled = await book.verifyMigrationBackup(saved, { signal: controller.signal }).then(
        () => 'verified',
        (error: { code: string }) => error.code,
      );
      const unchanged = book.revision === revision && book.canRedo;
      await book.redo();
      const stale = await book.verifyMigrationBackup(saved).then(
        () => 'verified',
        (error: { code: string }) => error.code,
      );
      return {
        revision,
        native,
        verified,
        mismatch,
        truncated,
        cancelled,
        unchanged,
        stale,
        sizesDiffer: saved.size !== rewritten.size,
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src`);
  expect(result.native).toMatchObject({
    revision: result.revision,
    undoEntries: 4,
    redoEntries: 1,
  });
  expect(result.verified).toEqual(result.native);
  expect(result.sizesDiffer).toBe(true);
  expect(result.mismatch).toBe('BACKUP_MISMATCH');
  expect(result.truncated).toBe('INVALID_ARGUMENT');
  expect(result.cancelled).toBe('ABORTED');
  expect(result.unchanged).toBe(true);
  expect(result.stale).toBe('BACKUP_MISMATCH');
});
