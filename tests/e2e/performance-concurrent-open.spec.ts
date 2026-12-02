import { expect, test, type Page } from '@playwright/test';

async function watchInitialization(page: Page, role: 'creator' | 'follower') {
  await page.addInitScript(() => {
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        this.addEventListener('message', ({ data }) => {
          if (data.firstOpenStage === 'staged') {
            document.addEventListener(
              'release-initial-workbook',
              () => this.postMessage({ releaseInitialWorkbook: true }),
              { once: true },
            );
          }
          if (data.firstOpenStage)
            document.documentElement.dataset.firstOpenStage = data.firstOpenStage;
        });
      }
    };
  });
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    const probe =
      role === 'creator'
        ? `
const putDuringFirstOpen = IDBObjectStore.prototype.put;
const messageDuringFirstOpen = self.onmessage;
let resumeInitialWorkbook;
self.onmessage = function(event) {
  if (event.data.releaseInitialWorkbook) resumeInitialWorkbook?.();
  else messageDuringFirstOpen.call(this, event);
};
IDBObjectStore.prototype.put = function(value, key) {
  const request = putDuringFirstOpen.call(this, value, key);
  if (this.transaction.db.name === 'opensheet-performance' && this.name === 'records' &&
      !resumeInitialWorkbook) {
    const transaction = this.transaction;
    const notifyWriter = transaction.oncomplete;
    transaction.oncomplete = (event) => {
      resumeInitialWorkbook = () => notifyWriter.call(transaction, event);
      postMessage({firstOpenStage: 'staged'});
    };
  }
  return request;
};`
        : `
const getDuringFirstOpen = IDBObjectStore.prototype.get;
IDBObjectStore.prototype.get = function(key) {
  const request = getDuringFirstOpen.call(this, key);
  if (this.transaction.db.name === 'opensheet-performance' && this.name === 'heads' &&
      key === 'performance-workbook') {
    request.addEventListener('success', () => {
      if (request.result === undefined) postMessage({firstOpenStage: 'missing'});
    }, {once: true});
  }
  return request;
};`;
    await route.fulfill({ response, body: (await response.text()) + probe });
  });
}

for (const finish of ['commit', 'close', 'timeout'] as const) {
  test(`a second Performance Lab tab recovers from a concurrent first open (${finish})`, async ({
    page,
    context,
  }) => {
    const follower = await context.newPage();
    await watchInitialization(page, 'creator');
    await watchInitialization(follower, 'follower');
    await page.goto('/#performance');
    await expect(page.locator('html')).toHaveAttribute('data-first-open-stage', 'staged');

    await follower.goto('/#performance');
    await expect(follower.locator('html')).toHaveAttribute('data-first-open-stage', 'missing');
    if (finish === 'timeout') {
      await expect(follower.locator('#startup-recovery-message')).toContainText(
        'Another tab is still opening this workbook',
        { timeout: 10000 },
      );
    }
    if (finish === 'close') await page.close();
    else await page.evaluate(() => document.dispatchEvent(new Event('release-initial-workbook')));
    if (finish === 'timeout') {
      await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
      await follower.getByRole('button', { name: 'Try again' }).click();
    }

    await expect(follower.locator('#scene-title')).toHaveText('Performance Lab');
    const workbook = (tab: Page) =>
      tab.evaluate(() => {
        const book = window.opensheet.getWorkbook();
        return {
          id: book.id,
          sheetId: book.getSheets()[0].id,
          revision: book.revision,
          readOnly: book.isReadOnly,
        };
      });
    const opened = await workbook(follower);
    expect(opened.id).toBe('performance-workbook');
    if (finish !== 'close') {
      await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
      expect(await workbook(page)).toEqual({ ...opened, readOnly: false });
      expect(opened.readOnly).toBe(true);
    } else {
      expect(opened.readOnly).toBe(false);
      await follower.evaluate(() =>
        window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range('A1')
          .setValues([[421]]),
      );
      await follower.reload();
      await expect(follower.locator('#scene-title')).toHaveText('Performance Lab');
      expect(
        await follower.evaluate(() =>
          window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
        ),
      ).toEqual([[421]]);
    }
  });
}
