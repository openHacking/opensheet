import { expect, type Page } from '@playwright/test';
import { test } from './scene-reference-fixture.js';

async function prepareLegacyRecovery(page: Page) {
  await page.goto('/#sales');
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  const fixture = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[7138]]);
    localStorage.setItem('opensheet.scene.budget', 'malformed/reference');
    return { id: book.id, json: JSON.stringify(await book.toJSON()) };
  });
  const recovery = await page.context().newPage();
  await recovery.goto('/#budget');
  const message = recovery.locator('#startup-recovery-message');
  await expect(message).toContainText('Invalid legacy scene reference');
  const input = recovery.locator('#restore-backup-file');
  const backup = {
    name: 'budget.json',
    mimeType: 'application/json',
    buffer: Buffer.from(fixture.json),
  };
  return { recovery, message, input, backup, id: fixture.id };
}

function readStoredState(page: Page) {
  return page.evaluate(async () => {
    const result = <T>(request: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    const db = await result(indexedDB.open('opensheet'));
    try {
      return {
        heads: await result(db.transaction('heads').objectStore('heads').getAllKeys()),
        reference: await window.sceneReferences.read('budget'),
        legacy: localStorage.getItem('opensheet.scene.budget'),
      };
    } finally {
      db.close();
    }
  });
}

test('a backup can replace a malformed legacy reference without rewriting the legacy key', async ({
  page,
}) => {
  const { recovery, message, input, backup, id } = await prepareLegacyRecovery(page);
  const initial = { heads: [id], reference: null, legacy: 'malformed/reference' };
  expect(await readStoredState(recovery)).toEqual(initial);
  await input.setInputFiles({ ...backup, buffer: Buffer.from('invalid JSON') });
  await expect(message).not.toContainText('Invalid legacy scene reference');
  await expect(recovery.getByRole('button', { name: 'Restore backup' })).toBeEnabled();
  expect(await readStoredState(recovery)).toEqual(initial);
  await input.setInputFiles(backup);
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
  const restored = await recovery.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return {
      id: book.id,
      reference: await window.sceneReferences.read('budget'),
      legacy: localStorage.getItem('opensheet.scene.budget'),
      values: await book.getSheets()[0].range('A1').getValues(),
    };
  });
  expect(restored.id).not.toBe(id);
  expect(restored).toEqual({
    id: restored.id,
    reference: restored.id,
    legacy: 'malformed/reference',
    values: [[7138]],
  });
  await recovery.reload();
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await recovery.evaluate(() => window.opensheet.getWorkbook().id)).toBe(restored.id);
});

for (const interruption of ['cancellation', 'legacy change', 'transactional change'] as const) {
  test(`backup recovery from an invalid legacy reference preserves storage after ${interruption}`, async ({
    page,
  }) => {
    const { recovery, message, input, backup, id } = await prepareLegacyRecovery(page);
    const initial = await readStoredState(recovery);
    await recovery.evaluate(async (modulePath) => {
      const { Workbook } = await import(/* @vite-ignore */ modulePath);
      const importJSON = Workbook.prototype.importJSON;
      Workbook.prototype.importJSON = async function (...args: unknown[]) {
        const imported = await importJSON.apply(this, args);
        Workbook.prototype.importJSON = importJSON;
        await new Promise<void>((resolve) => ((window as any).resumeLegacyRestore = resolve));
        return imported;
      };
    }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
    await input.setInputFiles(backup);
    await expect
      .poll(() => recovery.evaluate(() => !!(window as any).resumeLegacyRestore))
      .toBe(true);
    const candidate = (await readStoredState(recovery)).heads.find(
      (head): head is string => typeof head === 'string' && head !== id,
    );
    expect(candidate).toBeTruthy();
    if (interruption === 'cancellation') {
      const cancel = recovery.locator('#cancel-restore');
      await cancel.click();
      await expect(cancel).toBeDisabled();
    } else if (interruption === 'legacy change') {
      await page.evaluate((newId) => localStorage.setItem('opensheet.scene.budget', newId), id);
      await expect
        .poll(() => recovery.evaluate(() => localStorage.getItem('opensheet.scene.budget')))
        .toBe(id);
    } else {
      await page.evaluate((newId) => window.sceneReferences.write('budget', newId), id);
    }
    await recovery.evaluate(() => (window as any).resumeLegacyRestore());
    await expect(message).toContainText(
      interruption === 'cancellation' ? 'Backup restore cancelled.' : 'saved scene changed',
    );
    await expect(recovery.getByRole('button', { name: 'Restore backup' })).toBeEnabled();
    expect(await readStoredState(recovery)).toEqual({
      ...initial,
      reference: interruption === 'transactional change' ? id : initial.reference,
      legacy: interruption === 'legacy change' ? id : initial.legacy,
    });
    expect(
      await page.evaluate(() =>
        window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
      ),
    ).toEqual([[7138]]);
    expect(
      await recovery.evaluate(
        async (candidateId) =>
          (await navigator.locks.query()).held?.some(
            ({ name }) => name === `opensheet:opensheet:${candidateId}`,
          ),
        candidate,
      ),
    ).toBe(false);
  });
}
