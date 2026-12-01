import { expect } from '@playwright/test';
import { test } from './scene-reference-fixture.js';

test('simultaneous first opens publish one workbook and discard the losing candidate', async ({
  page,
  context,
}) => {
  const other = await context.newPage();
  let release!: () => void;
  const gate = new Promise<void>((resolve) => (release = resolve));
  let waiting = 0;
  for (const tab of [page, other]) {
    await tab.route('**/engine.worker.js*', async (route) => {
      waiting++;
      await gate;
      await route.continue();
    });
  }
  try {
    await Promise.all([page, other].map((tab) => tab.goto('/#budget', { waitUntil: 'commit' })));
    await expect.poll(() => waiting).toBe(2);
  } finally {
    release();
  }
  const attached = await Promise.all(
    [page, other].map(async (tab) => {
      await expect(tab.locator('#scene-title')).toHaveText('Budget Simulator');
      return tab.evaluate(() => ({
        id: window.opensheet.getWorkbook().id,
        writable: !window.opensheet.getWorkbook().isReadOnly,
      }));
    }),
  );
  expect(attached[0].id).toBe(attached[1].id);
  expect(attached.filter(({ writable }) => writable)).toHaveLength(1);
  const stored = await page.evaluate(async () => {
    const reference = await window.sceneReferences.read('budget');
    const request = indexedDB.open('opensheet');
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      const read = db.transaction('heads').objectStore('heads').getAllKeys();
      const heads = await new Promise<IDBValidKey[]>((resolve, reject) => {
        read.onsuccess = () => resolve(read.result);
        read.onerror = () => reject(read.error);
      });
      return { reference, heads };
    } finally {
      db.close();
    }
  });
  expect(stored).toEqual({ reference: attached[0].id, heads: [attached[0].id] });
});

test('first startup can retry after scene reference storage is restored', async ({ page }) => {
  await page.addInitScript(() => {
    const put = IDBObjectStore.prototype.put;
    IDBObjectStore.prototype.put = function (value, key) {
      if (
        this.transaction.db.name === 'opensheet-playground-references' &&
        key === 'budget' &&
        value.value !== null
      ) {
        IDBObjectStore.prototype.put = put;
        (window as any).failedInitialCandidate = value.value;
        throw new DOMException('Reference denied', 'QuotaExceededError');
      }
      return put.call(this, value, key);
    };
  });
  await page.goto('/#budget');
  await expect(page.getByRole('heading', { name: 'Unable to open workbook' })).toBeVisible();
  await expect(page.locator('#startup-recovery-message')).toHaveText(
    'There is not enough browser storage for the saved scene reference. Free up space and try again.',
  );
  const failed = await page.evaluate(async () => ({
    candidate: (window as any).failedInitialCandidate as string,
    reference: await window.sceneReferences.read('budget'),
  }));
  expect(failed.reference).toBeNull();
  expect(failed.candidate).toBeTruthy();
  await page.getByRole('button', { name: 'Try again' }).click();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await page.evaluate(() => window.sceneReferences.read('budget'))).not.toBe(
    failed.candidate,
  );
});

test('a failed first scene reference keeps the current workbook and removes its candidate', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const initial = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[765]]);
    const restore = window.sceneReferences.onWrite('sales', ({ value }) => {
      if (value === null) return;
      restore();
      (window as any).failedSceneCandidate = value;
      throw new DOMException('Reference denied', 'QuotaExceededError');
    });
    return { id: book.id, revision: book.revision };
  });
  page.once('dialog', (dialog) => dialog.accept());
  await page.locator('#scene-select').selectOption('sales');
  await expect(page.locator('#notice')).toHaveText(
    'There is not enough browser storage for the saved scene reference. Free up space and try again.',
  );
  expect(await page.locator('#scene-title').textContent()).toBe('Budget Simulator');
  const failed = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const candidate = (window as any).failedSceneCandidate as string;
    const request = indexedDB.open('opensheet');
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    const lookup = db.transaction('heads').objectStore('heads').get(candidate);
    const head = await new Promise<unknown>((resolve, reject) => {
      lookup.onsuccess = () => resolve(lookup.result);
      lookup.onerror = () => reject(lookup.error);
    });
    db.close();
    return {
      id: book.id,
      revision: book.revision,
      value: await book.getSheets()[0].range('A1').getValues(),
      reference: await window.sceneReferences.read('sales'),
      candidate,
      hasHead: head !== undefined,
    };
  });
  expect(failed).toEqual({
    ...initial,
    value: [[765]],
    reference: null,
    candidate: expect.any(String),
    hasHead: false,
  });
  page.once('dialog', (dialog) => dialog.accept());
  await page.locator('#scene-select').selectOption('sales');
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  expect(await page.evaluate(() => window.sceneReferences.read('sales'))).not.toBe(
    failed.candidate,
  );
});

test('a published scene survives failed attachment and can be reopened', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => {
    const app = window.opensheet;
    const attach = app.attachWorkbook.bind(app);
    app.attachWorkbook = async (...args) => {
      app.attachWorkbook = attach;
      throw new Error('Injected attachment failure');
    };
    return app.getWorkbook().id;
  });
  await page.locator('#scene-select').selectOption('sales');
  await expect(page.locator('#notice')).toContainText('Injected attachment failure');
  const published = await page.evaluate(async () => ({
    current: window.opensheet.getWorkbook().id,
    candidate: await window.sceneReferences.read('sales'),
  }));
  expect(published.current).toBe(original);
  expect(published.candidate).toBeTruthy();
  await expect(page.locator('#notice')).toContainText(published.candidate!);
  await page.goto('/#sales');
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(published.candidate);
});

test('an edit during first scene preparation prevents publishing a stale replacement', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const prototype = Object.getPrototypeOf(book);
    const ready = prototype.ready;
    prototype.ready = async function () {
      const result = await ready.call(this);
      if (this !== book) {
        prototype.ready = ready;
        await new Promise<void>((resolve) => ((window as any).resumeScene = resolve));
      }
      return result;
    };
    return book.id;
  });
  await page.locator('#scene-select').selectOption('sales');
  await expect.poll(() => page.evaluate(() => !!(window as any).resumeScene)).toBe(true);
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([[987]]);
    (window as any).resumeScene();
  });
  await expect(page.locator('#notice')).toContainText('Workbook changed during scene creation');
  expect(await page.evaluate(() => window.sceneReferences.read('sales'))).toBeNull();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([[987]]);
});

test('a draft started during scene preparation prevents publishing and remains editable', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const prototype = Object.getPrototypeOf(book);
    const ready = prototype.ready;
    prototype.ready = async function () {
      const result = await ready.call(this);
      if (this !== book) {
        prototype.ready = ready;
        await new Promise<void>((resolve) => ((window as any).resumeSceneDraft = resolve));
      }
      return result;
    };
  });
  await page.locator('#scene-select').selectOption('sales');
  await expect.poll(() => page.evaluate(() => !!(window as any).resumeSceneDraft)).toBe(true);
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  await formula.fill('unsaved draft');
  await page.evaluate(() => (window as any).resumeSceneDraft());
  await expect(page.locator('#notice')).toContainText('Workbook changed during scene creation');
  expect(await page.evaluate(() => window.sceneReferences.read('sales'))).toBeNull();
  await expect(formula).toHaveValue('unsaved draft');
  expect(await page.evaluate(() => window.opensheet.hasDraft)).toBe(true);
});
