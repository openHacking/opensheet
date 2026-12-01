import { expect } from '@playwright/test';
import { test } from './scene-reference-fixture.js';

test('an edit after reset publication keeps the edited workbook open and retains the reset', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const transaction = IDBDatabase.prototype.transaction;
    IDBDatabase.prototype.transaction = function (...args) {
      const tx = transaction.apply(this, args);
      if (this.name !== 'opensheet-playground-references' || tx.mode !== 'readwrite') return tx;
      IDBDatabase.prototype.transaction = transaction;
      Object.defineProperty(tx, 'oncomplete', {
        set(handler: (event: Event) => void) {
          tx.addEventListener('complete', (event) => {
            (window as any).resumePublishedReset = () => handler.call(tx, event);
          });
        },
      });
      return tx;
    };
    return { id: book.id, revision: book.revision };
  });
  await page.locator('#reset-demo').click();
  await expect.poll(() => page.evaluate(() => !!(window as any).resumePublishedReset)).toBe(true);
  const published = await page.evaluate(async () => {
    const reference = await window.sceneReferences.read('budget');
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[7418]]);
    (window as any).resumePublishedReset();
    return reference;
  });
  expect(published).toBeTruthy();
  expect(published).not.toBe(original.id);
  await expect(page.locator('#notice')).toContainText(`Reset workbook ${published} was retained`);
  expect(
    await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      return {
        id: book.id,
        revision: book.revision,
        value: await book.getSheets()[0].range('A1').getValues(),
        reference: await window.sceneReferences.read('budget'),
      };
    }),
  ).toEqual({
    ...original,
    revision: original.revision + 1,
    value: [[7418]],
    reference: published,
  });
  page.once('dialog', (dialog) => dialog.accept());
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(published);
});

for (const operation of ['initial', 'reset'] as const) {
  test(`${operation} does not overwrite a scene reference changed during preparation`, async ({
    page,
    context,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const original = await page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      const prototype = Object.getPrototypeOf(book);
      const ready = prototype.ready;
      prototype.ready = async function () {
        const result = await ready.call(this);
        if (this !== book) {
          prototype.ready = ready;
          (window as any).preparedSceneId = this.id;
          await new Promise<void>((resolve) => ((window as any).resumeSceneReference = resolve));
        }
        return result;
      };
      return { id: book.id, revision: book.revision };
    });
    if (operation === 'initial') await page.locator('#scene-select').selectOption('sales');
    else await page.getByRole('button', { name: 'Reset demo' }).click();
    await expect.poll(() => page.evaluate(() => !!(window as any).resumeSceneReference)).toBe(true);
    const candidate = await page.evaluate(() => (window as any).preparedSceneId as string);
    const other = await context.newPage();
    await other.goto('/#budget');
    await expect(other.locator('#scene-select')).toBeEnabled();
    const key = operation === 'initial' ? 'sales' : 'budget';
    const otherId = await other.evaluate(async (key) => {
      const book = window.opensheet.getWorkbook();
      const snapshot = await book.toJSON();
      const Workbook = book.constructor as new (file: typeof snapshot) => typeof book;
      const replacement = new Workbook({ ...snapshot, workbookId: `other_${crypto.randomUUID()}` });
      await replacement.ready();
      await replacement
        .getSheets()[0]
        .range('A1')
        .setValues([[8642]]);
      await replacement.close();
      await window.sceneReferences.write(key, replacement.id);
      return replacement.id;
    }, key);

    await page.evaluate(() => (window as any).resumeSceneReference());
    await expect(page.locator('#notice')).toContainText('Saved scene changed');
    const result = await page.evaluate(
      async ({ key, candidate }) => {
        const request = indexedDB.open('opensheet');
        const db = await new Promise<IDBDatabase>((resolve, reject) => {
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        const names = ['heads', 'records', 'sizes', 'scratch'];
        const tx = db.transaction(names);
        const candidateCounts = await Promise.all(
          names.map(
            (name) =>
              new Promise<number>((resolve, reject) => {
                const range =
                  name === 'heads'
                    ? IDBKeyRange.only(candidate)
                    : IDBKeyRange.bound(`${candidate}/`, `${candidate}/\uffff`);
                const read = tx.objectStore(name).count(range);
                read.onsuccess = () => resolve(read.result);
                read.onerror = () => reject(read.error);
              }),
          ),
        );
        db.close();
        const book = window.opensheet.getWorkbook();
        return {
          id: book.id,
          revision: book.revision,
          reference: await window.sceneReferences.read(key),
          candidateCounts,
        };
      },
      { key, candidate },
    );
    expect(result).toEqual({ ...original, reference: otherId, candidateCounts: [0, 0, 0, 0] });
    if (operation === 'initial') {
      await page.locator('#scene-select').selectOption('sales');
      await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
    } else {
      await page.reload();
      await expect(page.locator('#scene-select')).toBeEnabled();
    }
    expect(
      await page.evaluate(async () => ({
        id: window.opensheet.getWorkbook().id,
        value: await window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
      })),
    ).toEqual({ id: otherId, value: [[8642]] });
    await other.close();
  });
}

for (const operation of ['initial', 'reset'] as const) {
  test(`${operation} preserves the current workbook if the final reference read fails`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const original = await page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      const prototype = Object.getPrototypeOf(book);
      const ready = prototype.ready;
      prototype.ready = async function () {
        const result = await ready.call(this);
        if (this !== book) {
          prototype.ready = ready;
          (window as any).preparedSceneId = this.id;
          await new Promise<void>((resolve) => ((window as any).resumeSceneReference = resolve));
        }
        return result;
      };
      return { id: book.id, revision: book.revision };
    });
    if (operation === 'initial') await page.locator('#scene-select').selectOption('sales');
    else await page.getByRole('button', { name: 'Reset demo' }).click();
    await expect.poll(() => page.evaluate(() => !!(window as any).resumeSceneReference)).toBe(true);
    const key = operation === 'initial' ? 'sales' : 'budget';
    const reference = await page.evaluate((key) => window.sceneReferences.read(key), key);
    await page.evaluate((key) => {
      const restore = window.sceneReferences.onRead(key, () => {
        restore();
        throw new DOMException('Reference read denied', 'SecurityError');
      });
      (window as any).resumeSceneReference();
    }, key);
    await expect(page.locator('#notice')).toHaveText(
      'Enable site storage in your browser to access the saved scene.',
    );
    const result = await page.evaluate(async (key) => {
      const candidate = (window as any).preparedSceneId as string;
      const request = indexedDB.open('opensheet');
      const db = await new Promise<IDBDatabase>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      const read = db.transaction('heads').objectStore('heads').get(candidate);
      const head = await new Promise<unknown>((resolve, reject) => {
        read.onsuccess = () => resolve(read.result);
        read.onerror = () => reject(read.error);
      });
      db.close();
      const book = window.opensheet.getWorkbook();
      return {
        id: book.id,
        revision: book.revision,
        reference: await window.sceneReferences.read(key),
        candidateExists: head !== undefined,
      };
    }, key);
    expect(result).toEqual({ ...original, reference, candidateExists: false });
    if (operation === 'initial') {
      await page.locator('#scene-select').selectOption('sales');
      await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
    } else {
      await page.getByRole('button', { name: 'Reset demo' }).click();
      await expect(page.getByRole('button', { name: 'Reset demo' })).toBeEnabled();
      expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).not.toBe(original.id);
    }
  });
}
