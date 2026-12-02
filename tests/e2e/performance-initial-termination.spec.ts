import { expect, test } from '@playwright/test';

for (const phase of ['before-commit', 'after-commit'] as const) {
  test(`closing the first Performance Lab open ${phase} allows reopening`, async ({
    context,
    page,
  }) => {
    await page.addInitScript(() => {
      const WorkerConstructor = window.Worker;
      window.Worker = class extends WorkerConstructor {
        constructor(url: string | URL, options?: WorkerOptions) {
          super(url, options);
          this.addEventListener('message', ({ data }) => {
            if (typeof data.performanceInitialHead === 'string')
              document.documentElement.dataset.initialMeta = data.performanceInitialHead;
          });
        }
      };
    });
    await page.route('**/engine.worker.js*', async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        body:
          (await response.text()) +
          `
const originalInitialPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function(value, key) {
  const request = originalInitialPut.call(this, value, key);
  if (this.transaction.db.name !== 'opensheet-performance' ||
      this.name !== 'heads' || key !== 'performance-workbook') return request;
  const [, head] = JSON.parse(new TextDecoder().decode(value.subarray(1)));
  const reached = () => postMessage({ performanceInitialHead: head.meta });
  if (${JSON.stringify(phase)} === 'before-commit') {
    const keepAlive = () => { this.get(key).onsuccess = keepAlive; };
    request.addEventListener('success', () => {
      keepAlive();
      reached();
    }, { once: true });
  } else {
    this.transaction.oncomplete = reached;
  }
  return request;
};`,
      });
    });
    await page.goto('/#performance');
    const root = page.locator('html');
    await expect(root).toHaveAttribute('data-initial-meta', /performance-workbook\//);
    const initialMeta = await root.getAttribute('data-initial-meta');
    await page.close();

    const reopened = await context.newPage();
    await reopened.goto('/#performance');
    await expect(reopened.locator('#scene-title')).toHaveText('Performance Lab');
    const state = await reopened.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      const read = <T>(request: IDBRequest<T>) =>
        new Promise<T>((resolve, reject) => {
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
      const db = await read(indexedDB.open('opensheet-performance'));
      try {
        const tx = db.transaction(['records', 'sizes', 'scratch']);
        const [records, sizes, scratch] = await Promise.all([
          read(tx.objectStore('records').getAllKeys()),
          read(tx.objectStore('sizes').getAllKeys()),
          read(tx.objectStore('scratch').getAllKeys()),
        ]);
        return {
          id: book.id,
          readOnly: book.isReadOnly,
          sheetName: sheet.name,
          rows: sheet.rowCount,
          columns: sheet.columnCount,
          value: await sheet.range('A1').getValues(),
          records,
          sizes,
          scratch,
        };
      } finally {
        db.close();
      }
    });
    expect(state).toMatchObject({
      id: 'performance-workbook',
      readOnly: false,
      sheetName: 'Performance',
      rows: 100,
      columns: 100,
      value: [[null]],
      scratch: [],
    });
    expect(state.records).toHaveLength(1);
    expect(state.records).toEqual(state.sizes);
    expect(state.records.includes(initialMeta!)).toBe(phase === 'after-commit');
  });
}
