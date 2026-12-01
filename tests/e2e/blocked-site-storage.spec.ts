import { expect, firefox, test, type Page } from '@playwright/test';
import { installSceneReferenceFixture } from './scene-reference-fixture.js';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

test('Firefox site-data denial keeps a saved workbook recoverable in the same profile', async ({
  browserName,
  baseURL,
}) => {
  test.skip(browserName !== 'firefox', 'Uses the Firefox site-data policy preference');
  test.setTimeout(240_000);
  const profile = await mkdtemp(join(tmpdir(), 'opensheet-blocked-site-storage-'));
  const withProfile = <T>(step: string, blockStorage: boolean, run: (page: Page) => Promise<T>) =>
    test.step(step, async () => {
      const context = await firefox.launchPersistentContext(profile, {
        baseURL,
        // nsICookieService.BEHAVIOR_ACCEPT / BEHAVIOR_REJECT.
        firefoxUserPrefs: { 'network.cookie.cookieBehavior': blockStorage ? 2 : 0 },
      });
      await installSceneReferenceFixture(context);
      try {
        return await run(context.pages()[0] ?? (await context.newPage()));
      } finally {
        await context.close();
      }
    });
  const readWorkbook = (page: Page) =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      return {
        id: book.id,
        revision: book.revision,
        reference: await window.sceneReferences.read('budget'),
        values: await book.getSheets()[0].range('L39:L40').getValues(),
      };
    });
  try {
    const saved = await withProfile('Save edits', false, async (page) => {
      await page.goto('/#budget', { waitUntil: 'commit' });
      await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', {
        timeout: 15_000,
      });
      await page.evaluate(async () => {
        const sheet = window.opensheet.getWorkbook().getSheets()[0];
        await sheet.range('L39').setValues([['earlier edit']]);
        await sheet.range('L40').setValues([['retained edit']]);
      });
      const workbook = await readWorkbook(page);
      expect(workbook.reference).toBe(workbook.id);
      expect(workbook.values).toEqual([['earlier edit'], ['retained edit']]);
      return workbook;
    });

    await withProfile('Block site data', true, async (page) => {
      let workers = 0;
      page.on('worker', () => workers++);
      await page.goto('/#budget', { waitUntil: 'commit' });
      await expect(page.getByRole('heading', { name: 'Unable to open workbook' })).toBeVisible({
        timeout: 15_000,
      });
      const message = page.locator('#startup-recovery-message');
      await expect(message).toContainText('Enable site storage');
      expect(
        await page.evaluate(async () => {
          try {
            await window.sceneReferences.read('budget');
            return null;
          } catch (error) {
            return error instanceof DOMException ? error.name : String(error);
          }
        }),
      ).toBe('SecurityError');
      const retry = page.getByRole('button', { name: 'Try again' });
      await expect(retry).toBeFocused();
      await retry.click();
      await expect(message).toContainText('Enable site storage');
      await expect(page.getByRole('grid')).toBeHidden();
      expect(workers).toBe(0);
    });

    await withProfile('Restore access and verify history', false, async (page) => {
      await page.goto('/#budget', { waitUntil: 'commit' });
      await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', {
        timeout: 15_000,
      });
      expect(await readWorkbook(page)).toEqual(saved);
      expect(
        await page.evaluate(async () => {
          const book = window.opensheet.getWorkbook();
          const range = book.getSheets()[0].range('L39:L40');
          await book.undo();
          const undo = await range.getValues();
          await book.redo();
          return { undo, redo: await range.getValues() };
        }),
      ).toEqual({ undo: [['earlier edit'], [null]], redo: saved.values });
      await page.reload({ waitUntil: 'commit' });
      await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', {
        timeout: 15_000,
      });
      expect(await readWorkbook(page)).toMatchObject({ id: saved.id, values: saved.values });
    });
  } finally {
    await rm(profile, { recursive: true, force: true });
  }
});
