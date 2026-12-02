import { expect, type BrowserContext, type Page } from '@playwright/test';

export async function openBudget(page: Page) {
  await page.goto('/#budget', { waitUntil: 'commit' });
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
}

export async function openRecovery(context: BrowserContext, originalId: string) {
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

export function readAttachedWorkbook(page: Page) {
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

export function candidateStorage(page: Page, id: string) {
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

type ReferenceBoundary = 'before-commit' | 'after-commit';

export function pauseReferencePublication(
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
          const transaction = this.transaction;
          const complete = transaction.oncomplete;
          transaction.oncomplete = (event) => {
            recordBoundary();
            Object.assign(window, {
              resumeScenePublication: () => complete?.call(transaction, event),
            });
          };
        }
        return request;
      };
    },
    { phase, scene, withholdAbort },
  );
}

export async function waitForReferencePublication(page: Page) {
  const candidateId = () =>
    page.evaluate(() => (window as any).interruptedCandidateId as string | undefined);
  await expect.poll(candidateId, { timeout: 15_000 }).toBeTruthy();
  return (await candidateId())!;
}

export function resumeReferencePublication(page: Page) {
  return page.evaluate(() => {
    const scope = window as Window & { resumeScenePublication?: () => void };
    const resume = scope.resumeScenePublication;
    if (!resume) throw new Error('No committed scene publication to resume');
    delete scope.resumeScenePublication;
    resume();
  });
}
