import type { Page } from '@playwright/test';

export function seedPerformanceHistory(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([[421]]);
    await sheet.range('B1').setFormulas([['=A1*2']]);
    await sheet.range('CV100').setValues([[23]]);
    await book.undo();
    return { id: book.id, sheetId: sheet.id, revision: book.revision };
  });
}

export function readPerformanceWorkbook(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    return {
      id: book.id,
      revision: book.revision,
      sheetId: sheet.id,
      sheetName: sheet.name,
      readOnly: book.isReadOnly,
      values: (await sheet.range('A1:B1').getValues())[0],
      canUndo: book.canUndo,
      canRedo: book.canRedo,
      bytes: (await book.storageStats()).bytes,
    };
  });
}

export function replayPerformanceHistory(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    const undo = await book.undo();
    const formulaUndone = await sheet.range('B1').getValues();
    const redo = await book.redo();
    const formulaRedone = await sheet.range('B1').getValues();
    const redoSecond = await book.redo();
    return {
      undo,
      formulaUndone,
      redo,
      formulaRedone,
      redoSecond,
      distantValue: await sheet.range('CV100').getValues(),
    };
  });
}

export async function readPerformanceStorage(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const read = <T>(request: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    const db = await read(indexedDB.open('opensheet-performance'));
    try {
      const tx = db.transaction(['heads', 'records', 'sizes', 'scratch']);
      const range = IDBKeyRange.bound(`${book.id}/`, `${book.id}/\uffff`);
      const requests = [
        read<Uint8Array>(tx.objectStore('heads').get(book.id)),
        read(tx.objectStore('records').getAllKeys(range)),
        read<Uint8Array[]>(tx.objectStore('records').getAll(range)),
        read(tx.objectStore('sizes').getAllKeys(range)),
        read<Uint8Array[]>(tx.objectStore('sizes').getAll(range)),
        read(tx.objectStore('scratch').getAllKeys(range)),
      ] as const;
      const [head, records, recordValues, sizes, ledgerValues, scratch] =
        await Promise.all(requests);
      const bytes =
        head.byteLength +
        [...recordValues, ...ledgerValues].reduce((total, value) => total + value.byteLength, 0);
      return { head: [...head], records, sizes, scratch, bytes };
    } finally {
      db.close();
    }
  });
}

export async function holdPerformanceImport(page: Page, phase: 'before-commit' | 'after-commit') {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
let importingPerformanceClearOrReset = false;
const handlePerformanceMessage = self.onmessage;
self.onmessage = function (event) {
  if (event.data.method === 'importJSON') importingPerformanceClearOrReset = true;
  return handlePerformanceMessage.call(this, event);
};
const originalPerformancePut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function(value, key) {
  const request = originalPerformancePut.call(this, value, key);
  if (!importingPerformanceClearOrReset || this.transaction.db.name !== 'opensheet-performance' ||
      this.name !== 'heads' || key !== 'performance-workbook') return request;
  const reached = () => postMessage({ performancePublicationBoundary: true });
  if (${JSON.stringify(phase)} === 'before-commit') {
    const keepAlive = () => { this.get(key).onsuccess = keepAlive; };
    request.addEventListener('success', () => {
      keepAlive();
      reached();
    }, { once: true });
  } else {
    // The transaction commits, but the import cannot continue to cleanup or acknowledgement.
    this.transaction.oncomplete = reached;
  }
  return request;
};`,
    });
  });
}

export function observePerformancePublication(page: Page) {
  return page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const worker = (book as unknown as { worker: Worker }).worker;
    worker.addEventListener('message', ({ data }) => {
      if (data.performancePublicationBoundary) document.body.dataset.performanceBoundary = 'true';
    });
  });
}
