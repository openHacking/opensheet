import { expect, type BrowserContext, type Page } from '@playwright/test';
import { test } from './scene-reference-fixture.js';

async function openBudget(page: Page) {
  await page.goto('/#budget', { waitUntil: 'commit' });
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
}

async function openRecovery(context: BrowserContext, originalId: string) {
  const page = await context.newPage();
  // Deny opening just the original workbook in this tab. Leave its durable head intact.
  await page.route(/^https?:\/\/.*\/engine\.worker\.js(?:\?.*)?$/, async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
const openOriginal = self.onmessage;
self.onmessage = function (event) {
  const { id, method, args } = event.data;
  if (method === 'open' && args[0] === ${JSON.stringify(originalId)}) {
    self.postMessage({ id, error: { code: 'STORAGE_UNAVAILABLE', message: 'Injected open denial' } });
    return;
  }
  return openOriginal.call(this, event);
};`,
    });
  });
  await page.goto('/#budget', { waitUntil: 'commit' });
  await expect(page.locator('#startup-recovery-message')).toContainText('Injected open denial', {
    timeout: 15_000,
  });
  return page;
}

function readAttachedWorkbook(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    return {
      id: book.id,
      revision: book.revision,
      writable: !book.isReadOnly,
      values: await sheet.range('A40:B40').getValues(),
      formulas: await sheet.range('B40').getFormulas(),
    };
  });
}

test.describe.configure({ timeout: 90_000 });

for (const format of ['json', 'opensheet'] as const) {
  for (const phase of ['before-commit', 'after-commit'] as const) {
    test(`closing ${format} recovery ${phase} reopens the correct saved workbook`, async ({
      page,
      context,
    }) => {
      await openBudget(page);
      const backupData = await page.evaluate(async (format) => {
        const book = window.opensheet.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A40').setValues([[21]]);
        await sheet.range('B40').setFormulas([['A40*2']]);
        const bytes: number[][] = [];
        let json = '';
        if (format === 'json') json = JSON.stringify(await book.toJSON());
        else for await (const chunk of book.streamBinary()) bytes.push(Array.from(chunk));
        await sheet.range('A40').setValues([[73]]);
        return { json, bytes };
      }, format);
      const original = await readAttachedWorkbook(page);
      expect(original.values).toEqual([[73, 146]]);
      expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(original.id);
      const file = {
        name: `backup.${format}`,
        mimeType: 'application/octet-stream',
        buffer:
          format === 'json'
            ? Buffer.from(backupData.json)
            : Buffer.concat(backupData.bytes.map((chunk) => Buffer.from(chunk))),
      };

      const recovery = await openRecovery(context, original.id);
      await recovery.evaluate((phase) => {
        const put = IDBObjectStore.prototype.put;
        IDBObjectStore.prototype.put = function (value, key) {
          const request = put.call(this, value, key);
          if (
            this.transaction.db.name !== 'opensheet-playground-references' ||
            this.name !== 'references' ||
            key !== 'budget'
          )
            return request;
          const recordBoundary = () => {
            (window as any).interruptedBackupId = value.value;
          };
          if (phase === 'before-commit') {
            request.addEventListener(
              'success',
              () => {
                recordBoundary();
                const keepAlive = () => {
                  this.get(key).onsuccess = keepAlive;
                };
                keepAlive();
              },
              { once: true },
            );
          } else {
            // Leave publication committed but withhold its completion from the route.
            this.transaction.oncomplete = recordBoundary;
          }
          return request;
        };
      }, phase);
      await recovery.locator('#restore-backup-file').setInputFiles(file);
      const interruptedId = () =>
        recovery.evaluate(() => (window as any).interruptedBackupId as string | undefined);
      await expect.poll(interruptedId, { timeout: 15_000 }).toBeTruthy();
      const candidate = (await interruptedId())!;
      expect(candidate).not.toBe(original.id);
      await expect(recovery.getByRole('button', { name: 'Cancel restore' })).toBeEnabled();
      if (phase === 'after-commit') {
        expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(candidate);
      }
      await recovery.close();

      await expect
        .poll(() =>
          page.evaluate(async (id) => {
            const { held } = await navigator.locks.query();
            return held?.some(({ name }) => name === `opensheet:opensheet:${id}`);
          }, candidate),
        )
        .toBe(false);
      const expected = phase === 'before-commit' ? original.id : candidate;
      expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(expected);

      const reopened = await context.newPage();
      await openBudget(reopened);
      const expectedBackup = { values: [[21, 42]], formulas: original.formulas };
      expect(await readAttachedWorkbook(reopened)).toMatchObject(
        phase === 'before-commit'
          ? { ...original, writable: false }
          : { ...expectedBackup, id: candidate, writable: true },
      );
      expect(await readAttachedWorkbook(page)).toEqual(original);

      if (phase === 'before-commit') {
        const unpublished = await page.evaluate(
          async ({ path, id }) => {
            const { openWorkbook } = await import(/* @vite-ignore */ path);
            const book = await openWorkbook(id);
            try {
              const sheet = book.getSheets()[0];
              return {
                values: await sheet.range('A40:B40').getValues(),
                formulas: await sheet.range('B40').getFormulas(),
              };
            } finally {
              await book.close();
            }
          },
          { path: `/@fs${process.cwd()}/packages/core/src/index.ts`, id: candidate },
        );
        expect(unpublished).toEqual(expectedBackup);

        const retry = await openRecovery(context, original.id);
        await retry.locator('#restore-backup-file').setInputFiles(file);
        await expect(retry.locator('#scene-title')).toHaveText('Budget Simulator', {
          timeout: 15_000,
        });
        const restored = await readAttachedWorkbook(retry);
        expect(restored).toMatchObject({ ...expectedBackup, writable: true });
        expect(restored.id).not.toBe(candidate);
        expect(restored.id).not.toBe(original.id);
        expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(restored.id);
        expect(await readAttachedWorkbook(page)).toEqual(original);
      }
    });
  }
}
