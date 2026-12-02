import { expect, test, type Page } from '@playwright/test';

async function storage(page: Page) {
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

for (const action of ['clear', 'reset'] as const) {
  for (const phase of ['before-commit', 'after-commit'] as const) {
    test(`closing Performance Lab ${action} ${phase} recovers the correct revision`, async ({
      context,
      page,
    }) => {
      await page.route('**/engine.worker.js*', async (route) => {
        const response = await route.fetch();
        await route.fulfill({
          response,
          body:
            (await response.text()) +
            `
let importingPerformanceClearOrReset = false;
addEventListener('message', ({ data }) => {
  if (data.method === 'importJSON') importingPerformanceClearOrReset = true;
});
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

      await page.goto('/#performance');
      await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
      const prior = await page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A1').setValues([[421]]);
        await sheet.range('B1').setFormulas([['=A1*2']]);
        await sheet.range('CV100').setValues([[23]]);
        await book.undo();
        const worker = (book as unknown as { worker: Worker }).worker;
        worker.addEventListener('message', ({ data }) => {
          if (data.performancePublicationBoundary)
            document.body.dataset.performanceBoundary = 'true';
        });
        return { id: book.id, sheetId: sheet.id, revision: book.revision };
      });
      const priorStorage = await storage(page);
      const control = (tab: Page) =>
        action === 'clear'
          ? tab.locator('#perf-clear')
          : tab.getByRole('button', { name: 'Reset demo' });
      await control(page).click();
      await expect(page.locator('body')).toHaveAttribute('data-performance-boundary', 'true');
      expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(
        prior.revision,
      );
      await page.close();

      const reopened = await context.newPage();
      await reopened.goto('/#performance');
      await expect(reopened.locator('#scene-title')).toHaveText('Performance Lab');
      const readWorkbook = () =>
        reopened.evaluate(async () => {
          const book = window.opensheet.getWorkbook();
          const sheet = book.getSheets()[0];
          return {
            id: book.id,
            revision: book.revision,
            readOnly: book.isReadOnly,
            sheetId: sheet.id,
            sheetName: sheet.name,
            canUndo: book.canUndo,
            canRedo: book.canRedo,
            values: (await sheet.range('A1:B1').getValues())[0],
            bytes: (await book.storageStats()).bytes,
          };
        });
      const recovered = await readWorkbook();
      const recoveredStorage = await storage(reopened);
      expect(recovered.id).toBe(prior.id);
      expect(recovered.readOnly).toBe(false);
      expect(recovered.bytes).toBe(recoveredStorage.bytes);
      expect(recoveredStorage.sizes).toEqual(recoveredStorage.records);
      expect(recoveredStorage.scratch).toEqual([]);
      if (phase === 'before-commit') {
        expect(recovered).toMatchObject({
          revision: prior.revision,
          sheetId: prior.sheetId,
          canUndo: true,
          canRedo: true,
          values: [421, 842],
        });
        expect(recoveredStorage.head).toEqual(priorStorage.head);
        expect(recoveredStorage.records).toEqual(priorStorage.records);
        const replay = await reopened.evaluate(async () => {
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
        expect(replay).toEqual({
          undo: true,
          formulaUndone: [[null]],
          redo: true,
          formulaRedone: [[842]],
          redoSecond: true,
          distantValue: [[23]],
        });
        await control(reopened).click();
        await expect(reopened.locator('#perf-progress')).toHaveText(
          action === 'clear' ? 'Test data cleared.' : 'Test data reset.',
        );
      } else {
        expect(recovered.revision).toBe(prior.revision + 1);
        expect(recoveredStorage.records).toHaveLength(1);
        expect(priorStorage.records).not.toContain(recoveredStorage.records[0]);
      }
      const empty = await readWorkbook();
      expect(empty).toMatchObject({
        id: prior.id,
        sheetName: 'Performance',
        canUndo: false,
        canRedo: false,
        values: [null, null],
      });
      expect(empty.sheetId).not.toBe(prior.sheetId);
    });
  }
}
