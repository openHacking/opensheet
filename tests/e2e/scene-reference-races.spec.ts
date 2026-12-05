import { expect, type Page } from '@playwright/test';
import { test } from './scene-reference-fixture.js';
import {
  candidateStorage,
  openBudget,
  readAttachedWorkbook,
} from './workbook-candidate-fixture.js';

test('reset waits until the read-only scene finishes attaching', async ({ page, context }) => {
  await openBudget(page);
  const writer = await readAttachedWorkbook(page);
  const reader = await context.newPage();
  await reader.route('**/packages/opensheet/src/editor.ts*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
const attachForResetTest = OpenSheet.prototype.attachWorkbook;
OpenSheet.prototype.attachWorkbook = async function (...args) {
  OpenSheet.prototype.attachWorkbook = attachForResetTest;
  await attachForResetTest.apply(this, args);
  await new Promise((resolve) => { window.resumeStartupAttachment = resolve; });
};`,
    });
  });
  await reader.goto('/#budget', { waitUntil: 'commit' });
  await reader.waitForFunction(() => 'resumeStartupAttachment' in window);
  await expect(reader.locator('#take-write-lock')).toBeVisible();
  const reset = reader.getByRole('button', { name: 'Reset demo' });
  await expect(reset).toBeDisabled();
  expect(await reader.evaluate(() => window.sceneReferences.read('budget'))).toBe(writer.id);
  await reader.evaluate(() => {
    const resume = (window as Window & { resumeStartupAttachment?: () => void })
      .resumeStartupAttachment;
    if (!resume) throw new Error('The startup attachment was not paused');
    resume();
  });

  await expect(reset).toBeEnabled();
  let confirmation: string | undefined;
  reader.once('dialog', async (dialog) => {
    confirmation = dialog.message();
    await dialog.accept();
  });
  await reset.click();
  expect(confirmation).toContain('Download JSON first');
  await expect(reset).toBeEnabled();
  const replacement = await readAttachedWorkbook(reader);
  expect(replacement.id).not.toBe(writer.id);
  expect(replacement.writable).toBe(true);
  expect(await reader.evaluate(() => window.sceneReferences.read('budget'))).toBe(replacement.id);
  expect(await readAttachedWorkbook(page)).toEqual(writer);
});

function holdResetAcknowledgement(page: Page) {
  return page.evaluate(() => {
    const put = IDBObjectStore.prototype.put;
    IDBObjectStore.prototype.put = function (value, key) {
      const request = put.call(this, value, key);
      const tx = this.transaction;
      if (
        tx.db.name !== 'opensheet-playground-references' ||
        this.name !== 'references' ||
        key !== 'budget'
      )
        return request;
      IDBObjectStore.prototype.put = put;
      const complete = tx.oncomplete;
      tx.oncomplete = (event) => {
        (window as any).resumePublishedReset = () => complete?.call(tx, event);
      };
      return request;
    };
  });
}

for (const timing of ['before reset', 'after reset publication'] as const) {
  test(`reset keeps the newer saved scene when another tab resets ${timing}`, async ({
    page,
    context,
  }) => {
    await openBudget(page);
    await page.evaluate(async () => {
      const sheet = window.opensheet.getWorkbook().getSheets()[0];
      await sheet.range('A40').setValues([[29]]);
      await sheet.range('B40').setFormulas([['A40+11']]);
    });
    const original = await readAttachedWorkbook(page);
    const originalStorage = await candidateStorage(page, original.id);
    const reset = page.getByRole('button', { name: 'Reset demo' });
    page.on('dialog', (dialog) => void dialog.accept());
    let published: string | null = null;
    if (timing === 'after reset publication') {
      await holdResetAcknowledgement(page);
      await reset.click();
      await page.waitForFunction(() => typeof (window as any).resumePublishedReset === 'function');
      published = await page.evaluate(() => window.sceneReferences.read('budget'));
      expect(published).toBeTruthy();
      expect(published).not.toBe(original.id);
    }

    const other = await context.newPage();
    await openBudget(other);
    expect(await readAttachedWorkbook(other)).toMatchObject({
      id: published ?? original.id,
      writable: false,
    });
    other.once('dialog', (dialog) => dialog.accept());
    const otherReset = other.getByRole('button', { name: 'Reset demo' });
    await otherReset.click();
    await expect(otherReset).toBeEnabled();
    const replacement = await readAttachedWorkbook(other);
    expect(replacement.id).not.toBe(published ?? original.id);
    expect(replacement.writable).toBe(true);
    await other.evaluate(async () => {
      const sheet = window.opensheet.getWorkbook().getSheets()[0];
      await sheet.range('A40').setValues([[67]]);
      await sheet.range('B40').setFormulas([['A40*2']]);
    });
    const winner = await readAttachedWorkbook(other);
    expect(winner.id).toBe(replacement.id);
    expect(winner.values).toEqual([[67, 134]]);
    expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(winner.id);

    if (published) {
      await page.evaluate(() => (window as any).resumePublishedReset());
    } else {
      await reset.click();
    }
    await expect(reset).toBeEnabled();
    await expect(page.locator('#notice')).toContainText(/saved scene changed.*reload/i);
    expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(winner.id);
    expect(await readAttachedWorkbook(page)).toEqual(original);
    expect(await candidateStorage(page, original.id)).toEqual(originalStorage);
    if (published) {
      const retained = await candidateStorage(page, published);
      expect(retained.marked).toBe(false);
      expect(retained.counts[0]).toBe(1);
      expect(
        await page.evaluate(async (id) => {
          const locks = await navigator.locks.query();
          return locks.held?.some(({ name }) => name === `opensheet:opensheet:${id}`);
        }, published),
      ).toBe(false);
    }
    await other.close();
    await page.reload();
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    expect(await readAttachedWorkbook(page)).toEqual(winner);
  });
}

test('an edit after reset publication keeps the edited workbook open and retains the reset', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    return { id: book.id, revision: book.revision };
  });
  await holdResetAcknowledgement(page);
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
