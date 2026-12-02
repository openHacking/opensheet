import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('checks unchanged data pages against the axes in historical metadata', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook } = await import(/* @vite-ignore */ url);
    const book = await createWorkbook({ sheets: [{ name: 'Before', rows: 70, columns: 2 }] });
    const request = <T>(request: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    const db = await request(indexedDB.open('opensheet'));
    const get = (store: string, id: string) =>
      request<Uint8Array>(db.transaction(store).objectStore(store).get(id));
    const unpack = (raw: Uint8Array) => JSON.parse(new TextDecoder().decode(raw.subarray(1)))[1];
    const pack = (id: string, value: unknown) => {
      const bytes = new TextEncoder().encode(JSON.stringify([id, value]));
      const raw = new Uint8Array(bytes.length + 1);
      raw.set(bytes, 1);
      return raw;
    };
    const replaceMetadata = async (id: string, bytes: Uint8Array) => {
      const tx = db.transaction(['records', 'sizes'], 'readwrite');
      tx.objectStore('records').put(bytes, id);
      tx.objectStore('sizes').put(pack(id, bytes.length), id);
      await new Promise<void>((resolve, reject) => {
        tx.oncomplete = () => resolve();
        tx.onabort = () => reject(tx.error);
      });
    };
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A65').setValues([[452]]);
      await book.renameSheet(sheet.id, 'Current');
      const parts: BlobPart[] = [];
      for await (const chunk of book.streamBinary()) parts.push(chunk as BlobPart);
      const backup = new Blob(parts);
      const savedHead = await get('heads', book.id);
      const historyId = unpack(savedHead).past.at(-1);
      const history = unpack(await get('records', historyId));
      if (history.changes.length !== 0) throw new Error('Expected a metadata-only change');
      const original = await get('records', history.before);
      const metadata = unpack(original);
      metadata.snapshot.sheets[0].rows = {
        nextId: 71,
        order: [
          [0, 64, 1],
          [70, 1, 1],
          [65, 5, 1],
        ],
      };
      await replaceMetadata(history.before, pack(history.before, metadata));
      const error = await book.verifyMigrationBackup(backup).then(
        () => ({ code: 'verified', message: '' }),
        ({ code, message }: { code: string; message: string }) => ({ code, message }),
      );
      const headUnchanged =
        JSON.stringify(await get('heads', book.id)) === JSON.stringify(savedHead);
      const value = await sheet.range('A65').getValues();
      await replaceMetadata(history.before, original);
      const verified = await book.verifyMigrationBackup(backup);
      return { error, headUnchanged, value, verified, revision: book.revision };
    } finally {
      db.close();
      await book.deleteStorage();
    }
  }, core);
  expect(result.error).toMatchObject({
    code: 'CORRUPT_STORAGE',
    message: 'Historical page contains a cell outside the sheet axes',
  });
  expect(result.headUnchanged).toBe(true);
  expect(result.value).toEqual([[452]]);
  expect(result.verified).toEqual({
    revision: result.revision,
    undoEntries: 2,
    redoEntries: 0,
    pageChecks: 2,
  });
});

test('cancels an active audit and can verify the same revision again', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook } = await import(/* @vite-ignore */ url);
    const book = await createWorkbook({ sheets: [{ name: 'History', rows: 12800, columns: 1 }] });
    try {
      await book.getSheets()[0].range('A1:A12800').fillSeries({ start: 1, step: 1 });
      const revision = book.revision;
      const controller = new AbortController();
      let completed = 0;
      const unsubscribe = book.onProgress((progress: { phase: string; completed: number }) => {
        if (progress.phase === 'verify-history' && progress.completed === 64) {
          completed = progress.completed;
          controller.abort();
        }
      });
      let cancelled: string;
      try {
        cancelled = await book.verifyHistory({ signal: controller.signal }).then(
          () => 'verified',
          (error: { code: string }) => error.code,
        );
      } finally {
        unsubscribe();
      }
      const verified = await book.verifyHistory();
      return { revision, completed, cancelled, verified };
    } finally {
      await book.deleteStorage();
    }
  }, core);
  expect(result.completed).toBe(64);
  expect(result.cancelled).toBe('ABORTED');
  expect(result.verified).toEqual({
    revision: result.revision,
    undoEntries: 1,
    redoEntries: 0,
    pageChecks: 200,
  });
});

test('a read-only audit rejects an intervening writer commit', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ url);
    const writer = await createWorkbook({ sheets: [{ name: 'History', rows: 25600, columns: 1 }] });
    try {
      const sheet = writer.getSheets()[0];
      await sheet.range('A1:A25600').fillSeries({ start: 1, step: 1 });
      const revision = writer.revision;
      const chunks: BlobPart[] = [];
      for await (const chunk of writer.streamBinary()) chunks.push(chunk as BlobPart);
      const backup = new Blob(chunks);
      const reader = await openWorkbook(writer.id);
      try {
        let edit: Promise<unknown> | undefined;
        const unsubscribe = reader.onProgress((progress: { phase: string; completed: number }) => {
          if (progress.phase === 'verify-history' && progress.completed === 64 && !edit)
            edit = sheet.range('A1').setValues([[999]]);
        });
        const code = await reader.verifyMigrationBackup(backup).then(
          () => 'verified',
          (error: { code: string }) => error.code,
        );
        unsubscribe();
        await edit;
        const verified = await writer.verifyHistory();
        return {
          readOnly: reader.isReadOnly,
          code,
          revision,
          verified,
          value: await sheet.range('A1').getValues(),
        };
      } finally {
        await reader.close();
      }
    } finally {
      await writer.deleteStorage();
    }
  }, core);
  expect(result.readOnly).toBe(true);
  expect(result.code).toBe('REVISION_CONFLICT');
  expect(result.verified.revision).toBeGreaterThan(result.revision);
  expect(result.value).toEqual([[999]]);
});
