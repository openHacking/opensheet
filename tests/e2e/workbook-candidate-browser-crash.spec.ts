import { expect, type BrowserContext, type Page } from '@playwright/test';
import { fileURLToPath } from 'node:url';
import { test } from './browser-crash-fixture.js';
import { installSceneReferenceFixture } from './scene-reference-fixture.js';
import {
  candidateStorage,
  openBudget,
  openRecovery,
  pauseReferencePublication,
  readAttachedWorkbook,
  waitForReferencePublication,
} from './workbook-candidate-fixture.js';

const xlsxName = 'interop-reader-2026-10-23-type-probe.authored';
const xlsxPath = fileURLToPath(new URL(`../../benchmarks/${xlsxName}.xlsx`, import.meta.url));

async function importXlsx(page: Page) {
  await page.locator('#file').setInputFiles(xlsxPath);
  await page.getByRole('button', { name: 'Import converted workbook' }).click();
}

async function verifyXlsx(page: Page) {
  await expect(page.locator('#document-name')).toHaveValue(xlsxName);
  expect(
    await page.evaluate(async () => {
      const [data, other] = window.opensheet.getWorkbook().getSheets();
      return {
        sheets: [data.name, other.name],
        inputs: await data.range('A1:C1').getValues(),
        calculated: await other.range('A1').getValues(),
        formula: await other.range('A1').getFormulas(),
      };
    }),
  ).toEqual({
    sheets: ['Data', 'Other'],
    inputs: [['0001', 42, true]],
    calculated: [[84]],
    formula: [['Data!B1*2']],
  });
}

async function openStorageObserver(context: BrowserContext) {
  await installSceneReferenceFixture(context);
  const page = context.pages()[0];
  // Read the recovered profile before application startup can reclaim candidates.
  await page.route('**/storage-observer', (route) =>
    route.fulfill({ contentType: 'text/html', body: '<title>Storage observer</title>' }),
  );
  await page.goto('/storage-observer');
  return page;
}

for (const operation of ['converted XLSX', 'native backup restore'] as const) {
  for (const phase of ['before-commit', 'after-commit'] as const) {
    test(`browser process crash ${phase} recovers the saved scene during ${operation}`, async ({
      crashableBrowser,
    }) => {
      test.setTimeout(90000);
      const context = await crashableBrowser.launch();
      const page = context.pages()[0];
      await openBudget(page);
      const native = operation === 'native backup restore';
      const backup = await page.evaluate(async (native) => {
        const book = window.opensheet.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A40').setValues([[21]]);
        await sheet.range('B40').setFormulas([['A40*2']]);
        const backup: number[][] = [];
        if (native) for await (const chunk of book.streamBinary()) backup.push(Array.from(chunk));
        await sheet.range('A40').setValues([[73]]);
        return backup;
      }, native);
      const original = await readAttachedWorkbook(page);
      expect(original.values).toEqual([[73, 146]]);
      const originalStorage = await candidateStorage(page, original.id);

      async function startImport(target: Page) {
        if (native) {
          await target.locator('#restore-backup-file').setInputFiles({
            name: 'budget.opensheet',
            mimeType: 'application/octet-stream',
            buffer: Buffer.concat(backup.map((bytes) => Buffer.from(bytes))),
          });
        } else await importXlsx(target);
      }

      const importer = native ? await openRecovery(context, original.id) : page;
      await pauseReferencePublication(importer, phase, 'budget');
      await startImport(importer);
      const candidate = await waitForReferencePublication(importer);
      expect(candidate).not.toBe(original.id);
      expect(await readAttachedWorkbook(page)).toEqual(original);
      await expect(
        importer.getByRole('button', {
          name: native ? 'Cancel restore' : 'Cancel import',
          exact: true,
        }),
      ).toBeVisible();
      await crashableBrowser.crash();

      const fresh = await crashableBrowser.launch();
      const observer = await openStorageObserver(fresh);
      const published = phase === 'after-commit';
      expect(await observer.evaluate(() => window.sceneReferences.read('budget'))).toBe(
        published ? candidate : original.id,
      );
      expect(await candidateStorage(observer, original.id)).toEqual(originalStorage);
      const candidateBeforeStartup = await candidateStorage(observer, candidate);
      expect(candidateBeforeStartup.marked).toBe(!published);
      expect(candidateBeforeStartup.counts[0]).toBe(1);
      expect(candidateBeforeStartup.counts[1]).toBeGreaterThan(0);

      let reopened = await fresh.newPage();
      await openBudget(reopened);
      let restoredId = candidate;
      if (published) {
        expect(await candidateStorage(observer, candidate)).toEqual(candidateBeforeStartup);
      } else {
        expect(await readAttachedWorkbook(reopened)).toEqual(original);
        await expect
          .poll(() => candidateStorage(observer, candidate))
          .toEqual({ marked: false, counts: [0, 0, 0, 0] });
        if (native) {
          await reopened.close();
          reopened = await openRecovery(fresh, original.id);
        }
        await startImport(reopened);
        await expect(reopened.locator('#scene-title')).toHaveText('Budget Simulator');
        const observed = await reopened.waitForFunction(
          (id) => window.opensheet.getWorkbook().id !== id && window.opensheet.getWorkbook().id,
          original.id,
        );
        const attached = await observed.jsonValue();
        if (!attached) throw new Error('Retry did not attach its imported workbook');
        restoredId = attached;
        expect(restoredId).not.toBe(candidate);
        expect(await observer.evaluate(() => window.sceneReferences.read('budget'))).toBe(
          restoredId,
        );
      }
      expect(await readAttachedWorkbook(reopened)).toMatchObject({
        id: restoredId,
        writable: true,
      });
      if (native) {
        expect(await readAttachedWorkbook(reopened)).toMatchObject({
          values: [[21, 42]],
          formulas: original.formulas,
        });
      } else await verifyXlsx(reopened);

      // The original remains a valid, writable workbook even after the reference changes.
      await openBudget(observer);
      await observer.evaluate((id) => window.opensheet.open(id), original.id);
      expect(await readAttachedWorkbook(observer)).toEqual(original);
      expect(await candidateStorage(observer, original.id)).toEqual(originalStorage);
    });
  }
}
