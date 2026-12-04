import { expect, test, type Page } from '@playwright/test';

function workbookState(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    return {
      id: book.id,
      revision: book.revision,
      name: sheet.name,
      value: await sheet.range('A1').getValues(),
    };
  });
}

function storedWorkbook(page: Page, id: string) {
  return page.evaluate(async (id) => {
    const result = <T>(request: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    const db = await result(indexedDB.open('opensheet'));
    try {
      const stores = ['records', 'sizes', 'scratch'];
      const transaction = db.transaction(['heads', ...stores]);
      const prefix = IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);
      return JSON.stringify(
        await Promise.all([
          result(transaction.objectStore('heads').get(id)),
          ...stores.flatMap((name) => {
            const store = transaction.objectStore(name);
            return [result(store.getAllKeys(prefix)), result(store.getAll(prefix))];
          }),
        ]),
        (_key, value) => (value instanceof Uint8Array ? Array.from(value) : value),
      );
    } finally {
      db.close();
    }
  }, id);
}

for (const format of ['json', 'binary'] as const) {
  for (const boundary of [
    'reading',
    'unsettled read',
    'publishing',
    'committed',
    'scratch quota',
    'head quota',
  ] as const) {
    const quotaStore =
      boundary === 'scratch quota' ? 'scratch' : boundary === 'head quota' ? 'heads' : null;
    const title = quotaStore
      ? `native ${format} import recovers from quota failure writing ${quotaStore}`
      : `native ${format} cancellation resolves according to the ${boundary} import`;
    test(title, async ({ page }) => {
      const stalledType = 'application/x-opensheet-stalled-import';
      if (boundary === 'reading' || boundary === 'unsettled read') {
        await page.route(/^https?:\/\/.*\/engine\.worker\.js(?:\?.*)?$/, async (route) => {
          const response = await route.fetch();
          await route.fulfill({
            response,
            body:
              (await response.text()) +
              `
const originalBlobStream = Blob.prototype.stream;
Blob.prototype.stream = function () {
  if (this.type !== ${JSON.stringify(stalledType)}) return originalBlobStream.call(this);
  const unsettledRead = ${JSON.stringify(boundary === 'unsettled read')};
  const stream = new ReadableStream({
    pull() {
      if (!unsettledRead) postMessage({ testImportReading: true });
      return new Promise(() => {});
    },
    cancel() {
      postMessage({ testImportSourceCancelled: true });
      return new Promise(() => {});
    }
  });
  if (unsettledRead) {
    const getReader = stream.getReader.bind(stream);
    stream.getReader = () => {
      const reader = getReader();
      const read = reader.read.bind(reader);
      reader.read = () => {
        void read().catch(() => {});
        postMessage({ testImportReading: true });
        return new Promise(() => {});
      };
      reader.releaseLock = () => { throw new Error('Private import reader must not release its lock'); };
      return reader;
    };
  }
  return stream;
};`,
          });
        });
      } else if (boundary === 'publishing') {
        await page.route(/^https?:\/\/.*\/engine\.worker\.js(?:\?.*)?$/, async (route) => {
          const response = await route.fetch();
          await route.fulfill({
            response,
            body:
              (await response.text()) +
              `
let holdNextImport = true, importId, holding = false;
addEventListener('message', ({data}) => {
  if (holdNextImport && (data.method === 'importJSON' || data.method === 'importBinary') &&
      data.args[0]?.type === ${JSON.stringify(stalledType)}) {
    importId = data.id;
  }
  if (holding && data.method === 'cancelRequest' && data.args[0] === importId) holding = false;
});
const originalPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  const put = originalPut.apply(this, args);
  if (this.name === 'heads' && holdNextImport && importId !== undefined) {
    const transaction = this.transaction;
    holdNextImport = false;
    put.addEventListener('success', () => {
      holding = true;
      const keepAlive = () => {
        if (holding) transaction.objectStore('heads').get(args[1]).onsuccess = keepAlive;
      };
      keepAlive();
      postMessage({ testImportPublication: 'pending' });
    });
    transaction.addEventListener('abort', () => postMessage({ testImportPublication: 'aborted' }));
    transaction.addEventListener('complete', () => postMessage({ testImportPublication: 'committed' }));
  }
  return put;
};`,
          });
        });
      } else if (quotaStore) {
        await page.route(/^https?:\/\/.*\/engine\.worker\.js(?:\?.*)?$/, async (route) => {
          const response = await route.fetch();
          await route.fulfill({
            response,
            body:
              (await response.text()) +
              `
const quotaStore = ${JSON.stringify(quotaStore)};
let armed = false, scratchWrites = 0;
addEventListener('message', ({data}) => {
  if ((data.method === 'importJSON' || data.method === 'importBinary') &&
      data.args[0]?.type === ${JSON.stringify(stalledType)}) armed = true;
});
const originalPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  if (armed && this.name === quotaStore && scratchWrites > 0) {
    armed = false;
    postMessage({ testQuotaStore: quotaStore });
    throw new DOMException('Injected native import quota', 'QuotaExceededError');
  }
  const result = originalPut.apply(this, args);
  if (armed && this.name === 'scratch') {
    scratchWrites++;
    this.transaction.addEventListener('complete', () => {
      postMessage({ testScratchCommit: true });
    });
  }
  return result;
};`,
          });
        });
      }
      await page.goto('/#budget');
      await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
      const bytes = await page.evaluate(
        async ({ format, boundary }) => {
          const book = window.opensheet.getWorkbook();
          const [sheet, notes] = book.getSheets();
          await book.renameSheet(sheet.id, 'Imported data');
          await sheet.range('A1').setValues([['Imported value']]);
          if (boundary === 'scratch quota' || boundary === 'head quota')
            await notes.range('A1').setValues([['Imported notes']]);
          const chunks: BlobPart[] = [];
          if (format === 'json') chunks.push(JSON.stringify(await book.toJSON()));
          else for await (const chunk of book.streamBinary()) chunks.push(Uint8Array.from(chunk));
          await book.renameSheet(sheet.id, 'Original data');
          await sheet.range('A1').setValues([['Original value']]);
          if (boundary === 'scratch quota' || boundary === 'head quota')
            await notes.range('A1').setValues([['Original notes']]);
          const worker = (book as unknown as { worker: Worker }).worker;
          if (boundary !== 'committed') {
            worker.addEventListener('message', (event) => {
              if (event.data.testImportReading || event.data.testImportPublication === 'pending')
                Object.assign(window, { importBoundary: true });
              if (event.data.testImportPublication)
                Object.assign(window, { importPublication: event.data.testImportPublication });
              if (event.data.testImportSourceCancelled)
                Object.assign(window, { importSourceCancelled: true });
              if (event.data.testQuotaStore)
                Object.assign(window, { nativeQuotaStore: event.data.testQuotaStore });
              if (event.data.testScratchCommit) {
                const state = window as Window & { nativeScratchCommits?: number };
                state.nativeScratchCommits = (state.nativeScratchCommits ?? 0) + 1;
              }
            });
          } else {
            const handler = worker.onmessage!;
            const postMessage = worker.postMessage;
            const method = format === 'json' ? 'importJSON' : 'importBinary';
            let requestId: number | undefined;
            worker.postMessage = function (message, options) {
              if (message?.method === method) requestId = message.id;
              return Reflect.apply(postMessage, this, [message, options]);
            };
            worker.onmessage = (event) => {
              if (requestId !== undefined && event.data.id === requestId && !event.data.error) {
                worker.onmessage = handler;
                worker.postMessage = postMessage;
                Object.assign(window, {
                  importBoundary: true,
                  deliverImport: () => handler.call(worker, event),
                });
              } else handler.call(worker, event);
            };
          }
          return Array.from(new Uint8Array(await new Blob(chunks).arrayBuffer()));
        },
        { format, boundary },
      );
      const before = await workbookState(page);
      const storedBefore =
        boundary === 'publishing' || boundary === 'unsettled read' || quotaStore
          ? await storedWorkbook(page, before.id)
          : null;
      const name = format === 'json' ? 'backup.opensheet.json' : 'backup.opensheet';
      const upload = (mimeType: string) =>
        page.locator('#file').setInputFiles({ name, mimeType, buffer: Buffer.from(bytes) });
      const cancel = page.getByRole('button', { name: 'Cancel import', exact: true });
      const open = page.getByRole('button', { name: 'Import file', exact: true });
      const saveState = page.locator('#save-state');
      await upload(boundary === 'committed' ? 'application/octet-stream' : stalledType);
      if (quotaStore) {
        await expect(page.locator('#notice')).toHaveText(
          'There is not enough browser storage for this import. Free up space or try a smaller workbook.',
        );
        const fault = await page.evaluate(() => {
          const state = window as Window & {
            nativeQuotaStore?: string;
            nativeScratchCommits?: number;
          };
          return { store: state.nativeQuotaStore, scratchCommits: state.nativeScratchCommits };
        });
        expect(fault.store).toBe(quotaStore);
        expect(fault.scratchCommits).toBeGreaterThanOrEqual(quotaStore === 'scratch' ? 1 : 2);
        await expect(saveState).toContainText('Storage full');
        await expect(open).toBeEnabled();
        await expect(cancel).toBeHidden();
        expect(await workbookState(page)).toEqual(before);
        expect(await storedWorkbook(page, before.id)).toBe(storedBefore);
        await page.evaluate((id) => window.opensheet.open(id), before.id);
        expect(await workbookState(page)).toEqual(before);
        expect(await storedWorkbook(page, before.id)).toBe(storedBefore);
        await upload('application/octet-stream');
      } else {
        await expect(cancel).toBeVisible();
        await page.waitForFunction(() => 'importBoundary' in window);
        await cancel.press('Enter');
      }
      if (!quotaStore && boundary !== 'committed') {
        await expect(page.locator('#notice')).toHaveText('Import cancelled.');
        await expect(saveState).toHaveText('Saved locally');
        await expect(open).toBeFocused();
        expect(await workbookState(page)).toEqual(before);
        if (boundary === 'publishing') {
          expect(
            await page.evaluate(
              () => (window as Window & { importPublication?: string }).importPublication,
            ),
          ).toBe('aborted');
        }
        if (boundary === 'unsettled read')
          expect(await page.evaluate(() => 'importSourceCancelled' in window)).toBe(true);
        if (storedBefore !== null) {
          expect(await storedWorkbook(page, before.id)).toBe(storedBefore);
          await page.evaluate((id) => window.opensheet.open(id), before.id);
          expect(await workbookState(page)).toEqual(before);
        }
        await upload('application/octet-stream');
      } else if (boundary === 'committed') {
        await expect(page.getByRole('button', { name: 'Cancelling…' })).toBeDisabled();
        await page.evaluate(() =>
          (window as unknown as { deliverImport: () => void }).deliverImport(),
        );
      }
      await expect(saveState).toHaveText('Imported locally · Saved');
      await expect(cancel).toBeHidden();
      await expect(open).toBeEnabled();
      await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toHaveAttribute(
        'aria-readonly',
        'false',
      );
      await expect(page.getByRole('tab', { name: 'Imported data', exact: true })).toBeVisible();
      expect(await workbookState(page)).toEqual({
        id: before.id,
        revision: before.revision + 1,
        name: 'Imported data',
        value: [['Imported value']],
      });
      if (quotaStore)
        expect(
          await page.evaluate(() =>
            window.opensheet.getWorkbook().getSheets()[1].range('A1').getValues(),
          ),
        ).toEqual([['Imported notes']]);
    });
  }
}
