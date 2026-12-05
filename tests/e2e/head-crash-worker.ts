import type { Page } from '@playwright/test';

export const headCrashWorker = '/head-crash.worker.js';

export async function holdHeadPublication(
  page: Page,
  core: string,
  method:
    | 'execute'
    | 'history'
    | 'clear'
    | 'importJSON'
    | 'importBinary'
    | 'generate'
    | 'confirmValidationWarning',
  { pauseCompaction = false } = {},
) {
  const scratchKind = method === 'importJSON' || method === 'importBinary' ? 'import' : 'sort';
  await page.route(`**${headCrashWorker}`, (route) =>
    route.fulfill({
      contentType: 'text/javascript',
      body: `
import { serveWorker } from ${JSON.stringify(`${core}/worker-runtime.ts`)};
if (${pauseCompaction}) {
  const timeout = self.setTimeout.bind(self);
  self.setTimeout = (callback, delay, ...args) =>
    delay === 100 || delay === 1000 ? 0 : timeout(callback, delay, ...args);
}
let phase, key, requestId, recordLimit, pageWrites = 0;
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
    recordLimit = event.data.recordLimit;
  } else {
    if (phase && event.data.method === ${JSON.stringify(method)} && requestId === undefined)
      requestId = event.data.id;
    scope.onmessage(event);
  }
};
function observeCommit(request, tx) {
  if (phase === 'before-commit') {
    request.addEventListener('success', () => {
      const keepAlive = () => { tx.objectStore('heads').get(key).onsuccess = keepAlive; };
      keepAlive();
      self.postMessage({ headCrashBoundary: phase });
    }, { once: true });
  } else if (phase === 'head-committed') {
    // Retain the old records by withholding transaction completion from the engine.
    tx.oncomplete = () => self.postMessage({ headCrashBoundary: phase });
  } else if (phase === 'before-ack') {
    tx.addEventListener('complete', () => {
      self.postMessage({ headCrashBoundary: phase });
    }, { once: true });
  }
}
if (${JSON.stringify(method === 'clear')}) {
  let deletion;
  const remove = IDBObjectStore.prototype.delete;
  IDBObjectStore.prototype.delete = function (recordKey) {
    const request = remove.call(this, recordKey);
    if (requestId !== undefined && this.name === 'heads' && key === recordKey)
      deletion = this.transaction;
    // Scratch is the final deletion in the same transaction as the head.
    if (this.name === 'scratch' && this.transaction === deletion)
      observeCommit(request, deletion);
    return request;
  };
} else {
  const put = IDBObjectStore.prototype.put;
  let scratchBoundaryQueued = false;
  IDBObjectStore.prototype.put = function (value, recordKey) {
    const target = requestId !== undefined && this.name === 'heads' && key === recordKey;
    if (target && phase === 'head-quota') {
      phase = undefined;
      throw new DOMException('Injected quota at history head write', 'QuotaExceededError');
    }
    const request = put.call(this, value, recordKey);
    if (phase === 'page-committed' && requestId !== undefined && this.name === 'records' &&
        value[0] === 1 && typeof recordKey === 'string' && recordKey.startsWith(key + '/') &&
        ++pageWrites === recordLimit) {
      // Keep the engine suspended just after IndexedDB commits the page and its ledger entry.
      this.transaction.oncomplete = () => self.postMessage({ headCrashBoundary: phase });
    }
    if (phase === 'scratch-committed' && requestId !== undefined && !scratchBoundaryQueued &&
        this.name === 'scratch' && typeof recordKey === 'string' && recordKey.startsWith(key + ${JSON.stringify(`/${scratchKind}/`)})) {
      scratchBoundaryQueued = true;
      // Commit the scratch data while keeping the engine suspended in storage.write().
      this.transaction.oncomplete = () => self.postMessage({ headCrashBoundary: phase });
    }
    if (target) observeCommit(request, this.transaction);
    return request;
  };
}
`,
    }),
  );
}
