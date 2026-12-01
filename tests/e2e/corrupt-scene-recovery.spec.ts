import { expect, type Frame, type Page } from '@playwright/test';
import { once } from 'node:events';
import { createServer } from 'node:http';
import { test } from './scene-reference-fixture.js';

function rawReference(page: Page | Frame, replacement?: object) {
  return page.evaluate(async (next) => {
    const open = indexedDB.open('opensheet-playground-references', 1);
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      open.onsuccess = () => resolve(open.result);
      open.onerror = () => reject(open.error);
    });
    try {
      return await new Promise<unknown>((resolve, reject) => {
        const tx = db.transaction('references', next ? 'readwrite' : 'readonly');
        const store = tx.objectStore('references');
        if (next) store.put(next, 'budget');
        const request = store.get('budget');
        tx.oncomplete = () => resolve(request.result);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  }, replacement);
}

async function prepareCorruptRecovery(page: Page) {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[2186]]);
    localStorage.setItem('opensheet.scene.budget', book.id);
    return { id: book.id, json: JSON.stringify(await book.toJSON()) };
  });
  const corrupt = { value: fixture.id, revision: -1 };
  await rawReference(page, corrupt);
  const recovery = await page.context().newPage();
  await recovery.goto('/#budget');
  const message = recovery.locator('#startup-recovery-message');
  await expect(message).toContainText('Corrupt scene reference');
  const input = recovery.locator('#restore-backup-file');
  const backup = {
    name: 'budget.json',
    mimeType: 'application/json',
    buffer: Buffer.from(fixture.json),
  };
  return { recovery, message, input, backup, id: fixture.id, corrupt };
}

test('explicit backup restore repairs a corrupt IndexedDB reference', async ({ page }) => {
  const { recovery, message, input, backup, id, corrupt } = await prepareCorruptRecovery(page);
  expect(await rawReference(recovery)).toEqual(corrupt);
  await recovery.evaluate(() => {
    const stop = window.sceneReferences.onWrite('budget', () => {
      stop();
      throw new DOMException('Reference quota denied', 'QuotaExceededError');
    });
  });
  await input.setInputFiles(backup);
  await expect(message).toContainText('not enough browser storage for the saved scene reference');
  await expect(recovery.getByRole('button', { name: 'Restore backup' })).toBeEnabled();
  expect(await rawReference(recovery)).toEqual(corrupt);
  await input.setInputFiles(backup);
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
  const restored = await recovery.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return { id: book.id, data: await book.getSheets()[0].range('A1').getValues() };
  });
  expect(restored.id).not.toBe(id);
  expect(restored.data).toEqual([[2186]]);
  expect(await rawReference(recovery)).toMatchObject({
    value: restored.id,
    revision: 0,
    generation: expect.any(String),
  });
  await recovery.reload();
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await recovery.evaluate(() => window.opensheet.getWorkbook().id)).toBe(restored.id);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([[2186]]);
});

for (const interruption of ['cancellation', 'competing repair'] as const) {
  test(`backup repair preserves the reference and releases the candidate after ${interruption}`, async ({
    page,
  }) => {
    const { recovery, message, input, backup, id, corrupt } = await prepareCorruptRecovery(page);
    await recovery.evaluate(async (modulePath) => {
      const { Workbook } = await import(/* @vite-ignore */ modulePath);
      const importJSON = Workbook.prototype.importJSON;
      Workbook.prototype.importJSON = async function (...args: unknown[]) {
        const imported = await importJSON.apply(this, args);
        Workbook.prototype.importJSON = importJSON;
        await new Promise<void>((resolve) => {
          Object.assign(window, {
            resumeCorruptRestore: resolve,
            corruptRestoreCandidate: this.id,
          });
        });
        return imported;
      };
    }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
    await input.setInputFiles(backup);
    await expect
      .poll(() => recovery.evaluate(() => !!(window as any).resumeCorruptRestore))
      .toBe(true);
    const candidate = await recovery.evaluate(
      () => (window as any).corruptRestoreCandidate as string,
    );
    const repaired = { value: id, revision: 0 };
    if (interruption === 'cancellation') {
      const cancel = recovery.locator('#cancel-restore');
      await cancel.click();
      await expect(cancel).toBeDisabled();
    } else {
      await rawReference(page, repaired);
    }
    await recovery.evaluate(() => (window as any).resumeCorruptRestore());
    await expect(message).toContainText(
      interruption === 'cancellation' ? 'Backup restore cancelled.' : 'saved scene changed',
    );
    await expect(recovery.getByRole('button', { name: 'Restore backup' })).toBeEnabled();
    expect(await rawReference(recovery)).toEqual(
      interruption === 'cancellation' ? corrupt : repaired,
    );
    const remaining = await recovery.evaluate(async (id) => {
      const open = indexedDB.open('opensheet');
      const db = await new Promise<IDBDatabase>((resolve, reject) => {
        open.onsuccess = () => resolve(open.result);
        open.onerror = () => reject(open.error);
      });
      try {
        const present = await new Promise<boolean>((resolve, reject) => {
          const request = db.transaction('heads').objectStore('heads').getKey(id);
          request.onsuccess = () => resolve(request.result !== undefined);
          request.onerror = () => reject(request.error);
        });
        const locked = (await navigator.locks.query()).held?.some(
          ({ name }) => name === `opensheet:opensheet:${id}`,
        );
        return { present, locked };
      } finally {
        db.close();
      }
    }, candidate);
    expect(remaining).toEqual({ present: false, locked: false });
    if (interruption === 'competing repair') {
      await recovery.getByRole('button', { name: 'Try again' }).click();
      await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
      expect(await recovery.evaluate(() => window.opensheet.getWorkbook().id)).toBe(id);
    }
  });
}

test('a cross-origin embed offers direct opening for a corrupt IndexedDB reference', async ({
  page,
  baseURL,
}) => {
  const { backup, corrupt } = await prepareCorruptRecovery(page);
  const workbookURL = new URL('/#budget', baseURL);
  const server = createServer((_request, response) => {
    response.writeHead(200, { 'content-type': 'text/html; charset=utf-8' });
    response.end(
      `<!doctype html><iframe name="workbook" width="1000" height="700" src="${workbookURL.href}"></iframe>`,
    );
  });
  server.listen(0, 'localhost');
  try {
    await once(server, 'listening');
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing local fixture address');
    const host = await page.context().newPage();
    await host.goto(`http://localhost:${address.port}/`, { waitUntil: 'commit' });
    const pane = host.frameLocator('iframe');
    const recovery = pane.getByRole('heading', { name: 'Unable to open workbook' });
    await expect(
      recovery.or(pane.locator('#scene-title').filter({ hasText: 'Budget Simulator' })),
    ).toBeVisible({ timeout: 15_000 });
    await rawReference(host.frame('workbook')!, corrupt);
    await host.reload({ waitUntil: 'commit' });
    await expect(recovery).toBeVisible();
    await expect(pane.locator('#startup-recovery-message')).toContainText(
      'Corrupt scene reference',
    );
    await expect(pane.getByRole('button', { name: 'Restore backup' })).toBeHidden();
    await expect(pane.getByRole('link', { name: 'Open workbook directly' })).toHaveAttribute(
      'href',
      workbookURL.href,
    );
    await pane.locator('#restore-backup-file').setInputFiles(backup);
    await expect(pane.locator('#startup-recovery-message')).toHaveText(
      'Open the workbook directly to restore a backup.',
    );
    expect(await rawReference(host.frame('workbook')!)).toEqual(corrupt);
  } finally {
    server.close();
    server.closeAllConnections();
  }
});
