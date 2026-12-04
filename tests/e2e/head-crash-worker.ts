import type { Page } from '@playwright/test';

export const headCrashWorker = '/head-crash.worker.js';

export async function holdHeadPublication(page: Page, core: string, method: 'execute' | 'history') {
  await page.route(`**${headCrashWorker}`, (route) =>
    route.fulfill({
      contentType: 'text/javascript',
      body: `
import { serveWorker } from ${JSON.stringify(`${core}/worker-runtime.ts`)};
let phase, key, requestId;
const scope = {
  onmessage: null,
  postMessage(message) {
    if (phase !== 'before-ack' || message.id !== requestId || message.error)
      self.postMessage(message);
  },
};
serveWorker(scope);
self.onmessage = (event) => {
  if (event.data.headCrashPhase) {
    phase = event.data.headCrashPhase;
    key = event.data.workbookId;
  } else {
    if (phase && event.data.method === ${JSON.stringify(method)} && requestId === undefined)
      requestId = event.data.id;
    scope.onmessage(event);
  }
};
const put = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (value, recordKey) {
  const target = requestId !== undefined && this.name === 'heads' && key === recordKey;
  if (target && phase === 'head-quota') {
    phase = undefined;
    throw new DOMException('Injected quota at history head write', 'QuotaExceededError');
  }
  const request = put.call(this, value, recordKey);
  if (!target) return request;
  if (phase === 'before-commit') {
    const tx = this.transaction;
    request.addEventListener('success', () => {
      const keepAlive = () => { tx.objectStore('heads').get(key).onsuccess = keepAlive; };
      keepAlive();
      self.postMessage({ headCrashBoundary: phase });
    }, { once: true });
  } else if (phase === 'before-ack') {
    this.transaction.addEventListener('complete', () => {
      self.postMessage({ headCrashBoundary: phase });
    }, { once: true });
  }
  return request;
};
`,
    }),
  );
}
