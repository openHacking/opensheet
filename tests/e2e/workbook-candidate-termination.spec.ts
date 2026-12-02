import { expect, type BrowserContext, type Page } from '@playwright/test';
import { fileURLToPath } from 'node:url';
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

function candidateStorage(page: Page, id: string) {
  return page.evaluate(async (id) => {
    const result = <T>(request: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    const references = await result(indexedDB.open('opensheet-playground-references', 1));
    const workbooks = await result(indexedDB.open('opensheet'));
    try {
      const marker = await result(
        references
          .transaction('references')
          .objectStore('references')
          .get(`backup-candidate:${id}`),
      );
      const names = ['heads', 'records', 'sizes', 'scratch'];
      const transaction = workbooks.transaction(names);
      const counts = await Promise.all(
        names.map((name) =>
          result(
            transaction
              .objectStore(name)
              .count(name === 'heads' ? id : IDBKeyRange.bound(`${id}/`, `${id}/\uffff`)),
          ),
        ),
      );
      return { marked: marker === true, counts };
    } finally {
      references.close();
      workbooks.close();
    }
  }, id);
}

function runCandidateCleanup(page: Page) {
  return page.evaluate(async () => {
    const path = '/src/workbook-candidates.ts';
    const { reclaimAbandonedWorkbookCandidates } = await import(/* @vite-ignore */ path);
    await reclaimAbandonedWorkbookCandidates();
  });
}

type ReferenceBoundary = 'before-commit' | 'after-commit';

function pauseReferencePublication(
  page: Page,
  phase: ReferenceBoundary,
  scene: string,
  withholdAbort = false,
) {
  return page.evaluate(
    ({ phase, scene, withholdAbort }) => {
      const put = IDBObjectStore.prototype.put;
      IDBObjectStore.prototype.put = function (value, key) {
        const request = put.call(this, value, key);
        if (
          this.transaction.db.name !== 'opensheet-playground-references' ||
          this.name !== 'references' ||
          key !== scene ||
          typeof value?.value !== 'string'
        )
          return request;
        const recordBoundary = () => {
          (window as any).interruptedCandidateId = value.value;
        };
        if (phase === 'before-commit') {
          request.addEventListener(
            'success',
            () => {
              // Closing a tab can deliver an abort while the app is still able to clean up.
              if (withholdAbort) this.transaction.onabort = null;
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
    },
    { phase, scene, withholdAbort },
  );
}

async function waitForReferencePublication(page: Page) {
  const candidateId = () =>
    page.evaluate(() => (window as any).interruptedCandidateId as string | undefined);
  await expect.poll(candidateId, { timeout: 15_000 }).toBeTruthy();
  return (await candidateId())!;
}

function waitForCandidateRelease(page: Page, id: string) {
  return expect
    .poll(() =>
      page.evaluate(async (id) => {
        const { held } = await navigator.locks.query();
        return held?.some(
          ({ name }) =>
            name === `opensheet:opensheet:${id}` || name === `opensheet-playground-backup:${id}`,
        );
      }, id),
    )
    .toBe(false);
}

test.describe.configure({ timeout: 90_000 });

for (const format of ['csv', 'xlsx'] as const) {
  for (const phase of ['before-commit', 'after-commit'] as const) {
    test(`closing a converted ${format} import ${phase} preserves the right scene`, async ({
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
      expect(original.values).toEqual([[29, 40]]);
      const originalStorage = await candidateStorage(page, original.id);
      const observer = await context.newPage();
      // Observe the stores without launching a second startup cleanup before the crash.
      await observer.route('**/storage-observer', (route) =>
        route.fulfill({ contentType: 'text/html', body: '<title>Storage observer</title>' }),
      );
      await observer.goto('/storage-observer');
      expect(await observer.evaluate(() => window.sceneReferences.read('budget'))).toBe(
        original.id,
      );

      const name =
        format === 'csv' ? 'order-list' : 'interop-reader-2026-10-23-type-probe.authored';
      const importFile = async (target: Page) => {
        await target.locator('#file').setInputFiles(
          format === 'csv'
            ? {
                name: `${name}.csv`,
                mimeType: 'text/csv',
                buffer: Buffer.from('Product,Quantity\nPens,2\n'),
              }
            : fileURLToPath(new URL(`../../benchmarks/${name}.xlsx`, import.meta.url)),
        );
        if (format === 'xlsx') {
          await target.getByRole('button', { name: 'Import converted workbook' }).click();
        }
      };
      const checkImportedFile = async (target: Page) => {
        await expect(target.locator('#document-name')).toHaveValue(name);
        const data = await target.evaluate(async () => {
          const [first, second] = window.opensheet.getWorkbook().getSheets();
          return {
            cells: await first.range('A1:B2').getValues(),
            other: second ? await second.range('A1').getValues() : null,
            formula: second ? await second.range('A1').getFormulas() : null,
          };
        });
        expect(data).toEqual(
          format === 'csv'
            ? {
                cells: [
                  ['Product', 'Quantity'],
                  ['Pens', 2],
                ],
                other: null,
                formula: null,
              }
            : {
                cells: [
                  ['0001', 42],
                  ['你好\nsecond line', 8],
                ],
                other: [[84]],
                formula: [['Data!B1*2']],
              },
        );
      };

      await pauseReferencePublication(page, phase, 'budget', true);
      await importFile(page);
      const candidate = await waitForReferencePublication(page);
      expect(candidate).not.toBe(original.id);
      expect(await readAttachedWorkbook(page)).toEqual(original);
      await expect(page.getByRole('button', { name: 'Cancel import', exact: true })).toBeVisible();
      await page.close();
      await waitForCandidateRelease(observer, candidate);

      const committed = phase === 'after-commit';
      expect(await observer.evaluate(() => window.sceneReferences.read('budget'))).toBe(
        committed ? candidate : original.id,
      );
      const prepared = await candidateStorage(observer, candidate);
      expect(prepared.marked).toBe(!committed);
      expect(prepared.counts[0]).toBe(1);
      expect(prepared.counts[1]).toBeGreaterThan(0);

      const reopened = await context.newPage();
      await openBudget(reopened);
      if (committed) {
        expect(await readAttachedWorkbook(reopened)).toMatchObject({
          id: candidate,
          writable: true,
        });
        expect(await candidateStorage(observer, candidate)).toEqual(prepared);
      } else {
        expect(await readAttachedWorkbook(reopened)).toEqual(original);
        await expect
          .poll(() => candidateStorage(observer, candidate))
          .toEqual({ marked: false, counts: [0, 0, 0, 0] });
        await importFile(reopened);
        await expect(reopened.locator('#save-state')).toHaveText('Imported locally · Saved');
        const retried = await readAttachedWorkbook(reopened);
        expect(retried.id).not.toBe(candidate);
        expect(retried.id).not.toBe(original.id);
        expect(retried.writable).toBe(true);
        expect(await observer.evaluate(() => window.sceneReferences.read('budget'))).toBe(
          retried.id,
        );
      }
      await checkImportedFile(reopened);
      expect(await candidateStorage(observer, original.id)).toEqual(originalStorage);
      await openBudget(observer);
      await observer.evaluate((id) => window.opensheet.open(id), original.id);
      expect(await readAttachedWorkbook(observer)).toEqual(original);
    });
  }
}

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
      await pauseReferencePublication(recovery, phase, 'budget');
      await recovery.locator('#restore-backup-file').setInputFiles(file);
      const candidate = await waitForReferencePublication(recovery);
      expect(candidate).not.toBe(original.id);
      await expect(recovery.getByRole('button', { name: 'Cancel restore' })).toBeEnabled();
      if (phase === 'after-commit') {
        expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(candidate);
        expect((await candidateStorage(page, candidate)).marked).toBe(false);
      }
      const expectedBackup = { values: [[21, 42]], formulas: original.formulas };
      if (phase === 'before-commit') {
        // Inspect the staged workbook while the restore lease still protects it from reclamation.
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
      }
      await recovery.close();

      await waitForCandidateRelease(page, candidate);
      const expected = phase === 'before-commit' ? original.id : candidate;
      expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(expected);

      const reopened = await context.newPage();
      await openBudget(reopened);
      expect(await readAttachedWorkbook(reopened)).toMatchObject(
        phase === 'before-commit'
          ? { ...original, writable: false }
          : { ...expectedBackup, id: candidate, writable: true },
      );
      expect(await readAttachedWorkbook(page)).toEqual(original);

      if (phase === 'before-commit') {
        await expect
          .poll(() => candidateStorage(page, candidate))
          .toEqual({
            marked: false,
            counts: [0, 0, 0, 0],
          });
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
      } else {
        expect(await candidateStorage(page, candidate)).toMatchObject({ marked: false });
        // Changing the reference later must not make a previously published backup reclaimable.
        await reopened.close();
        await page.evaluate((id) => window.sceneReferences.write('budget', id), original.id);
        const next = await context.newPage();
        await openBudget(next);
        const afterSwitch = await candidateStorage(page, candidate);
        expect(afterSwitch.marked).toBe(false);
        expect(afterSwitch.counts[0]).toBe(1);
      }
    });
  }
}

for (const operation of ['creation', 'reset'] as const) {
  for (const phase of ['before-commit', 'after-commit'] as const) {
    test(`closing a scene ${operation} ${phase} reclaims only an unpublished workbook`, async ({
      page,
      context,
    }) => {
      await openBudget(page);
      const sample = await readAttachedWorkbook(page);
      await page.evaluate(async () => {
        const sheet = window.opensheet.getWorkbook().getSheets()[0];
        await sheet.range('A40').setValues([[29]]);
        await sheet.range('B40').setFormulas([['A40+11']]);
      });
      const original = await readAttachedWorkbook(page);
      const observer = await context.newPage();
      await openBudget(observer);
      const scene = operation === 'creation' ? 'sales' : 'budget';
      await pauseReferencePublication(page, phase, scene);
      page.on('dialog', (dialog) => void dialog.accept());
      if (operation === 'creation') await page.locator('#scene-select').selectOption(scene);
      else await page.getByRole('button', { name: 'Reset demo' }).click();

      const candidate = await waitForReferencePublication(page);
      expect(candidate).not.toBe(original.id);
      if (phase === 'after-commit') {
        expect(await observer.evaluate((scene) => window.sceneReferences.read(scene), scene)).toBe(
          candidate,
        );
        expect((await candidateStorage(observer, candidate)).marked).toBe(false);
      }
      await page.close();
      await waitForCandidateRelease(observer, candidate);
      const expectedPrior = operation === 'creation' ? null : original.id;
      expect(await observer.evaluate((scene) => window.sceneReferences.read(scene), scene)).toBe(
        phase === 'before-commit' ? expectedPrior : candidate,
      );
      expect((await candidateStorage(observer, candidate)).marked).toBe(phase === 'before-commit');

      const opened = await context.newPage();
      await opened.goto(`/#${scene}`, { waitUntil: 'commit' });
      await expect(opened.locator('#scene-title')).toHaveText(
        operation === 'creation' ? 'Sales Dashboard' : 'Budget Simulator',
        { timeout: 15_000 },
      );
      const current = await readAttachedWorkbook(opened);
      if (phase === 'before-commit') {
        await expect
          .poll(() => candidateStorage(observer, candidate))
          .toEqual({ marked: false, counts: [0, 0, 0, 0] });
        if (operation === 'reset') expect(current).toEqual(original);
        else expect(current.id).not.toBe(candidate);
      } else {
        expect(current.id).toBe(candidate);
        expect((await candidateStorage(observer, candidate)).counts[0]).toBe(1);
      }
      if (operation === 'creation') {
        expect(
          await opened.evaluate(() =>
            window.opensheet.getWorkbook().getSheets()[0].range('A1:B2').getValues(),
          ),
        ).toEqual([
          ['Month', 'Revenue'],
          ['January', 18000],
        ]);
      } else if (phase === 'after-commit') {
        expect(current.values).toEqual(sample.values);
        expect(current.formulas).toEqual(sample.formulas);
      }
      expect(await readAttachedWorkbook(observer)).toEqual({ ...original, writable: false });
      expect(current.writable).toBe(true);
    });
  }
}

for (const scene of ['sales', 'features'] as const) {
  test(`closing while building the ${scene} template leaves it reclaimable`, async ({
    page,
    context,
  }) => {
    await openBudget(page);
    const originalId = await page.evaluate(() => {
      const original = window.opensheet.getWorkbook();
      const prototype = Object.getPrototypeOf(original);
      const toJSON = prototype.toJSON;
      prototype.toJSON = async function (...args: unknown[]) {
        const file = await toJSON.apply(this, args);
        if (this === original) return file;
        prototype.toJSON = toJSON;
        (window as any).interruptedTemplateId = this.id;
        await new Promise(() => {});
        return file;
      };
      return original.id;
    });
    const observer = await context.newPage();
    await openBudget(observer);
    await page.locator('#scene-select').selectOption(scene);
    const templateId = () =>
      page.evaluate(() => (window as any).interruptedTemplateId as string | undefined);
    await expect.poll(templateId, { timeout: 15_000 }).toBeTruthy();
    const template = (await templateId())!;
    const prepared = await candidateStorage(observer, template);
    expect(prepared.marked).toBe(true);
    expect(prepared.counts[0]).toBe(1);
    expect(prepared.counts[1]).toBeGreaterThan(0);
    expect(
      await observer.evaluate((scene) => window.sceneReferences.read(scene), scene),
    ).toBeNull();
    await page.close();
    await waitForCandidateRelease(observer, template);
    const next = await context.newPage();
    await openBudget(next);
    expect(await next.evaluate(() => window.opensheet.getWorkbook().id)).toBe(originalId);
    await expect
      .poll(() => candidateStorage(observer, template))
      .toEqual({ marked: false, counts: [0, 0, 0, 0] });
  });
}

test('startup cleanup skips a restore that still owns its candidate', async ({ page, context }) => {
  await openBudget(page);
  const original = await readAttachedWorkbook(page);
  const json = await page.evaluate(async () =>
    JSON.stringify(await window.opensheet.getWorkbook().toJSON()),
  );
  const recovery = await openRecovery(context, original.id);
  await recovery.evaluate(async (path) => {
    const { Workbook } = await import(/* @vite-ignore */ path);
    const importJSON = Workbook.prototype.importJSON;
    Workbook.prototype.importJSON = async function (...args: unknown[]) {
      const result = await importJSON.apply(this, args);
      Workbook.prototype.importJSON = importJSON;
      await new Promise<void>((resume) => {
        Object.assign(window, { heldRestoreId: this.id, resumeHeldRestore: resume });
      });
      return result;
    };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  await recovery.locator('#restore-backup-file').setInputFiles({
    name: 'backup.json',
    mimeType: 'application/json',
    buffer: Buffer.from(json),
  });
  const heldRestoreId = () =>
    recovery.evaluate(() => (window as any).heldRestoreId as string | undefined);
  await expect.poll(heldRestoreId).toBeTruthy();
  const id = (await heldRestoreId())!;

  const visitor = await context.newPage();
  await openBudget(visitor);
  await runCandidateCleanup(visitor);
  const pending = await candidateStorage(page, id);
  expect(pending.marked).toBe(true);
  expect(pending.counts[0]).toBe(1);
  expect(await readAttachedWorkbook(visitor)).toMatchObject({ id: original.id, writable: false });

  await recovery.evaluate(() => (window as any).resumeHeldRestore());
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await readAttachedWorkbook(recovery)).toMatchObject({ id, writable: true });
  expect(await candidateStorage(page, id)).toMatchObject({ marked: false });
});

test('startup cleanup respects the candidate writer and can later remove records without a head', async ({
  page,
  context,
}) => {
  await openBudget(page);
  const original = await readAttachedWorkbook(page);
  const id = await page.evaluate(async (modulePath) => {
    const { createWorkbookFile, Workbook } = await import(/* @vite-ignore */ modulePath);
    const path = '/src/scene-references.ts';
    const { recordWorkbookCandidate } = await import(/* @vite-ignore */ path);
    const id = `wb_restore_${crypto.randomUUID().replaceAll('-', '')}`;
    await recordWorkbookCandidate(id);
    const book = await new Workbook({ ...createWorkbookFile(), workbookId: id }).ready();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[241]]);
    (window as any).candidateWithWriter = book;
    return id;
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  const before = await candidateStorage(page, id);
  expect(before.marked).toBe(true);
  expect(before.counts[0]).toBe(1);
  expect(before.counts[1]).toBeGreaterThan(0);

  await runCandidateCleanup(page);
  expect(await candidateStorage(page, id)).toEqual(before);

  await page.evaluate(async (id) => {
    await (window as any).candidateWithWriter.close();
    const request = indexedDB.open('opensheet');
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction('heads', 'readwrite');
        tx.objectStore('heads').delete(id);
        tx.oncomplete = () => resolve();
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  }, id);
  expect(await candidateStorage(page, id)).toEqual({
    marked: true,
    counts: [0, ...before.counts.slice(1)],
  });
  const next = await context.newPage();
  await openBudget(next);
  await expect
    .poll(() => candidateStorage(page, id))
    .toEqual({ marked: false, counts: [0, 0, 0, 0] });
  expect(await readAttachedWorkbook(page)).toEqual(original);
});

test('startup reclaims a marked corrupt candidate after an atomic deletion failure', async ({
  page,
  context,
}) => {
  await openBudget(page);
  const original = await readAttachedWorkbook(page);
  const originalStorage = await candidateStorage(page, original.id);
  const id = await page.evaluate(async (modulePath) => {
    const { createWorkbookFile, Workbook } = await import(/* @vite-ignore */ modulePath);
    const referencesPath = '/src/scene-references.ts';
    const { recordWorkbookCandidate } = await import(/* @vite-ignore */ referencesPath);
    const id = `wb_candidate_${crypto.randomUUID().replaceAll('-', '')}`;
    await recordWorkbookCandidate(id);
    const book = await new Workbook({ ...createWorkbookFile(), workbookId: id }).ready();
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([[241]]);
    await book.close();

    const open = indexedDB.open('opensheet');
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      open.onsuccess = () => resolve(open.result);
      open.onerror = () => reject(open.error);
    });
    try {
      const tx = db.transaction(['heads', 'scratch'], 'readwrite');
      tx.objectStore('heads').put(new Uint8Array([9]), id);
      tx.objectStore('scratch').put(new Uint8Array([9]), `${id}/interrupted`);
      await new Promise<void>((resolve, reject) => {
        tx.oncomplete = () => resolve();
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
    return id;
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  const before = await candidateStorage(page, id);
  expect(before.marked).toBe(true);
  expect(before.counts.every((count) => count > 0)).toBe(true);

  const deletionFaultReached = await page.evaluate(async (id) => {
    const path = '/src/workbook-candidates.ts';
    const { reclaimAbandonedWorkbookCandidates } = await import(/* @vite-ignore */ path);
    const originalDelete = IDBObjectStore.prototype.delete;
    let reached = false;
    IDBObjectStore.prototype.delete = function (key) {
      if (
        this.transaction.db.name === 'opensheet' &&
        this.name === 'sizes' &&
        key instanceof IDBKeyRange &&
        key.lower === `${id}/`
      ) {
        reached = true;
        throw new DOMException('Injected candidate ledger failure', 'QuotaExceededError');
      }
      return originalDelete.call(this, key);
    };
    try {
      await reclaimAbandonedWorkbookCandidates();
    } finally {
      IDBObjectStore.prototype.delete = originalDelete;
    }
    return reached;
  }, id);
  expect(deletionFaultReached).toBe(true);
  expect(await candidateStorage(page, id)).toEqual(before);

  const next = await context.newPage();
  await openBudget(next);
  await expect
    .poll(() => candidateStorage(page, id))
    .toEqual({
      marked: false,
      counts: [0, 0, 0, 0],
    });
  expect(await readAttachedWorkbook(page)).toEqual(original);
  expect(await candidateStorage(page, original.id)).toEqual(originalStorage);
  expect(await readAttachedWorkbook(next)).toEqual({ ...original, writable: false });
});
