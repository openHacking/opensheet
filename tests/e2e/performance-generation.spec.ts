import { expect, test } from '@playwright/test';
import { fixtureValue } from '../../packages/core/src/engine.js';

for (const phase of ['quota', 'stop', 'before-commit', 'after-commit'] as const) {
  test(`a Performance Lab generation interrupted at ${phase} recovers a complete workbook`, async ({
    context,
    page,
  }) => {
    await context.addInitScript(() => {
      navigator.storage.estimate = async () => ({ quota: 2 ** 31, usage: 0 });
    });
    await page.route('**/engine.worker.js*', async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        body:
          (await response.text()) +
          `
const generationPhase = ${JSON.stringify(phase)};
let generationRequest;
addEventListener('message', event => {
  if (event.data.method === 'generate') generationRequest = event.data.id;
});
const putDuringGeneration = IDBObjectStore.prototype.put;
const sendDuringGeneration = self.postMessage.bind(self);
self.postMessage = function(message, ...args) {
  if (generationPhase === 'after-commit' && message.id === generationRequest && message.result) {
    sendDuringGeneration({ generationBoundary: true });
    return;
  }
  sendDuringGeneration(message, ...args);
};
IDBObjectStore.prototype.put = function(...args) {
  if (generationRequest !== undefined && this.transaction.db.name === 'opensheet-performance') {
    if (generationPhase === 'quota' && this.name === 'records') {
      generationRequest = undefined;
      this.transaction.abort();
      throw new DOMException('Injected generation quota error', 'QuotaExceededError');
    }
    if (['stop', 'before-commit'].includes(generationPhase) && this.name === 'heads') {
      const request = putDuringGeneration.apply(this, args);
      const keepAlive = () => {
        this.get('performance-workbook').addEventListener('success', keepAlive, { once: true });
      };
      request.addEventListener('success', () => {
        keepAlive();
        sendDuringGeneration({ generationBoundary: true });
      }, { once: true });
      return request;
    }
  }
  return putDuringGeneration.apply(this, args);
};`,
      });
    });
    await page.goto('/#performance');
    await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
    const prior = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      await sheet.range('A1').setValues([[421]]);
      const worker = (book as unknown as { worker: Worker }).worker;
      worker.addEventListener('message', (event) => {
        if (event.data.generationBoundary) document.body.dataset.generationBoundary = 'true';
      });
      return { id: book.id, sheetId: sheet.id, revision: book.revision };
    });
    await page.locator('#perf-cells').fill('10000');
    await page.locator('#perf-run').click();
    if (phase === 'quota') {
      await expect(page.locator('#perf-results')).toContainText(/quota/i);
      await expect(page.locator('#perf-run')).toBeEnabled();
    } else {
      await expect(page.locator('body')).toHaveAttribute('data-generation-boundary', 'true');
      if (phase === 'stop') {
        await page.locator('#perf-stop').click();
        await expect(page.locator('#perf-progress')).toContainText('Stopped');
        await expect(page.locator('#perf-results')).toContainText('ABORTED');
      }
    }
    await page.close();

    const reopened = await context.newPage();
    await reopened.goto('/#performance');
    await expect(reopened.locator('#scene-title')).toHaveText('Performance Lab');
    const recovered = await reopened.evaluate(async (committed) => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      return {
        id: book.id,
        sheetId: sheet.id,
        sheetName: sheet.name,
        revision: book.revision,
        readOnly: book.isReadOnly,
        first: (await sheet.range('A1').getValues())[0][0],
        last: (await sheet.range('CV100').getValues())[0][0],
        fixture: committed ? (await sheet.range('A1:CV100').getValues()).flat() : undefined,
        undo: await book.undo(),
        afterUndo: (await sheet.range('A1').getValues())[0][0],
      };
    }, phase === 'after-commit');
    expect(recovered.id).toBe(prior.id);
    expect(recovered.readOnly).toBe(false);
    expect(recovered.sheetName).toBe('Performance');
    if (phase === 'after-commit') {
      expect(recovered.sheetId).not.toBe(prior.sheetId);
      expect(recovered.revision).toBe(prior.revision + 1);
      expect(recovered.first).toBe(fixtureValue(0));
      expect(recovered.last).toBe(fixtureValue(9999));
      expect(recovered.fixture).toEqual(Array.from({ length: 10000 }, (_, n) => fixtureValue(n)));
      expect(recovered.undo).toBe(false);
    } else {
      expect(recovered.sheetId).toBe(prior.sheetId);
      expect(recovered.revision).toBe(prior.revision);
      expect(recovered.first).toBe(421);
      expect(recovered.last).toBeNull();
      expect(recovered.undo).toBe(true);
      expect(recovered.afterUndo).toBeNull();
    }
  });
}
