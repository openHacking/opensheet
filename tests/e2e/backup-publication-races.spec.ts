import { expect } from '@playwright/test';
import { test } from './scene-reference-fixture.js';
import {
  candidateStorage,
  openBudget,
  openRecovery,
  pauseReferencePublication,
  readAttachedWorkbook,
  resumeReferencePublication,
  waitForReferencePublication,
} from './workbook-candidate-fixture.js';

for (const operation of ['JSON restore', 'native restore', 'open retained backup'] as const) {
  test(`${operation} keeps a newer restore after the first publication commits`, async ({
    page,
    context,
  }) => {
    await openBudget(page);
    const originalId = await page.evaluate(() => window.opensheet.getWorkbook().id);
    const format = operation === 'native restore' ? 'opensheet' : 'json';
    const backups = await page.evaluate(async (format) => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      await sheet.range('B40').setFormulas([['A40*2']]);
      const backups = [];
      for (const value of [21, 47]) {
        await sheet.range('A40').setValues([[value]]);
        const chunks: number[][] = [];
        if (format === 'opensheet') {
          for await (const chunk of book.streamBinary()) chunks.push(Array.from(chunk));
        }
        backups.push({
          json: format === 'json' ? JSON.stringify(await book.toJSON()) : '',
          chunks,
        });
      }
      return backups;
    }, format);
    const files = backups.map(({ json, chunks }) => ({
      name: `budget.${format}`,
      mimeType: 'application/octet-stream',
      buffer: json ? Buffer.from(json) : Buffer.concat(chunks.map((chunk) => Buffer.from(chunk))),
    }));
    const first = await openRecovery(context, originalId);
    const input = first.locator('#restore-backup-file');
    const openRetained = first.getByRole('button', { name: 'Open retained backup' });
    let retainedId: string | null = null;
    if (operation === 'open retained backup') {
      await first.evaluate(() => {
        const app = window.opensheet;
        const attach = app.attachWorkbook;
        app.attachWorkbook = async () => {
          app.attachWorkbook = attach;
          throw new Error('Injected pre-attachment failure');
        };
      });
      await input.setInputFiles(files[0]);
      await expect(first.locator('#startup-recovery-message')).toContainText(
        'Injected pre-attachment failure',
      );
      retainedId = await first.evaluate(() => window.sceneReferences.read('budget'));
    }

    await pauseReferencePublication(first, 'after-commit', 'budget');
    if (operation === 'open retained backup') await openRetained.click();
    else await input.setInputFiles(files[0]);
    const firstPublishedId = await waitForReferencePublication(first);
    expect(firstPublishedId).not.toBe(originalId);
    if (retainedId) expect(firstPublishedId).toBe(retainedId);

    const second = await openRecovery(context, firstPublishedId);
    await second.locator('#restore-backup-file').setInputFiles(files[1]);
    await expect(second.getByRole('heading', { name: 'Unable to open workbook' })).toBeHidden();
    const newer = await readAttachedWorkbook(second);
    expect(newer.id).not.toBe(firstPublishedId);
    expect(newer).toMatchObject({ writable: true, values: [[47, 94]], formulas: [['A40*2']] });
    expect(await first.evaluate(() => window.sceneReferences.read('budget'))).toBe(newer.id);

    await resumeReferencePublication(first);
    await expect(first.locator('#startup-recovery-message')).toContainText(/saved scene changed/i);
    await expect(openRetained).toBeEnabled();
    expect(await first.evaluate(() => window.sceneReferences.read('budget'))).toBe(newer.id);
    const retained = await candidateStorage(first, firstPublishedId);
    expect(retained.marked).toBe(false);
    expect(retained.counts[0]).toBe(1);

    await first.getByRole('button', { name: 'Try again' }).click();
    await expect(first.getByRole('heading', { name: 'Unable to open workbook' })).toBeHidden();
    expect(await readAttachedWorkbook(first)).toEqual({ ...newer, writable: false });
    await first.evaluate((id) => window.opensheet.open(id), firstPublishedId);
    expect(await readAttachedWorkbook(first)).toMatchObject({
      id: firstPublishedId,
      writable: true,
      values: [[21, 42]],
      formulas: [['A40*2']],
    });
    expect(await first.evaluate(() => window.sceneReferences.read('budget'))).toBe(newer.id);
  });
}

for (const format of ['json', 'binary'] as const) {
  for (const change of ['revision', 'reference', 'draft'] as const) {
    test(`${format} backup restore rejects a ${change} change during preparation`, async ({
      page,
      context,
    }) => {
      await page.goto('/#budget');
      await expect(page.locator('#scene-select')).toBeEnabled();
      const fixture = await page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        await book
          .getSheets()[0]
          .range('A1')
          .setValues([[9876]]);
        const parts: string[] = [];
        for await (const part of book.streamJSON()) parts.push(part);
        const binary: number[] = [];
        for await (const part of book.streamBinary()) binary.push(...part);
        await book.close();
        const request = indexedDB.open('opensheet');
        const db = await new Promise<IDBDatabase>((resolve, reject) => {
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        const tx = db.transaction('heads', 'readwrite');
        tx.objectStore('heads').delete(book.id);
        await new Promise<void>((resolve, reject) => {
          tx.oncomplete = () => resolve();
          tx.onabort = () => reject(tx.error);
        });
        db.close();
        return { id: book.id, json: parts.join(''), binary };
      });
      const recovery = await context.newPage();
      await recovery.goto('/#budget');
      await expect(
        recovery.getByRole('heading', { name: 'Unable to open workbook' }),
      ).toBeVisible();
      const previousId = await recovery.evaluate(
        async ({ json, format }) => {
          const app = window.opensheet;
          await app.load(JSON.parse(json));
          const previous = app.getWorkbook();
          const prototype = Object.getPrototypeOf(previous);
          const method = format === 'json' ? 'importJSON' : 'importBinary';
          const original = prototype[method];
          prototype[method] = async function (...args: unknown[]) {
            const result = await original.apply(this, args);
            if (this !== previous) {
              prototype[method] = original;
              await new Promise<void>((resolve) => ((window as any).resumeBackupImport = resolve));
            }
            return result;
          };
          return previous.id;
        },
        { json: fixture.json, format },
      );
      const heads = () =>
        recovery.evaluate(async () => {
          const request = indexedDB.open('opensheet');
          const db = await new Promise<IDBDatabase>((resolve, reject) => {
            request.onsuccess = () => resolve(request.result);
            request.onerror = () => reject(request.error);
          });
          const keys = await new Promise<IDBValidKey[]>((resolve, reject) => {
            const read = db.transaction('heads').objectStore('heads').getAllKeys();
            read.onsuccess = () => resolve(read.result);
            read.onerror = () => reject(read.error);
          });
          db.close();
          return keys.map(String).sort();
        });
      const before = await heads();
      const input = recovery.locator('#restore-backup-file');
      const backup = {
        name: format === 'json' ? 'backup.json' : 'backup.opensheet',
        mimeType: 'application/octet-stream',
        buffer: format === 'json' ? Buffer.from(fixture.json) : Buffer.from(fixture.binary),
      };
      await input.setInputFiles(backup);
      await expect
        .poll(() => recovery.evaluate(() => !!(window as any).resumeBackupImport))
        .toBe(true);
      if (change === 'revision') {
        await recovery.evaluate(() =>
          window.opensheet
            .getWorkbook()
            .getSheets()[0]
            .range('A1')
            .setValues([[4321]]),
        );
      } else if (change === 'reference') {
        await page.evaluate(() => window.sceneReferences.write('budget', 'other-reference'));
        await expect
          .poll(() => recovery.evaluate(() => window.sceneReferences.read('budget')))
          .toBe('other-reference');
      } else {
        await recovery.evaluate(() => {
          document.getElementById('app')!.inert = false;
        });
        await recovery.getByRole('combobox', { name: 'Formula bar' }).fill('unsaved draft');
        expect(await recovery.evaluate(() => window.opensheet.hasDraft)).toBe(true);
      }
      await recovery.evaluate(() => (window as any).resumeBackupImport());
      await expect(recovery.locator('#startup-recovery-message')).toContainText(
        'changed during backup restore',
      );
      await expect(recovery.getByRole('button', { name: 'Restore backup' })).toBeEnabled();
      expect(await heads()).toEqual(before);
      expect(
        await recovery.evaluate(async () => ({
          id: window.opensheet.getWorkbook().id,
          reference: await window.sceneReferences.read('budget'),
        })),
      ).toEqual({
        id: previousId,
        reference: change === 'reference' ? 'other-reference' : fixture.id,
      });
      if (change === 'revision')
        expect(
          await recovery.evaluate(() =>
            window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
          ),
        ).toEqual([[4321]]);
      if (change === 'draft') {
        const formula = recovery.getByRole('combobox', { name: 'Formula bar' });
        await expect(formula).toHaveValue('unsaved draft');
        await formula.press('Escape');
      }
      if (change === 'reference')
        await page.evaluate((id) => window.sceneReferences.write('budget', id), fixture.id);
      await input.setInputFiles(backup);
      await expect(recovery.getByRole('heading', { name: 'Unable to open workbook' })).toBeHidden();
      expect(
        await recovery.evaluate(() =>
          window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
        ),
      ).toEqual([[9876]]);
      await recovery.reload();
      await expect(recovery.locator('#scene-select')).toBeEnabled();
      expect(
        await recovery.evaluate(() =>
          window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
        ),
      ).toEqual([[9876]]);
    });
  }
}
