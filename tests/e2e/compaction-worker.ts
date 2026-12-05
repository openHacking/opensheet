import type { Page } from '@playwright/test';

export async function holdCompactionWorker(page: Page, core: string) {
  await page.route('**/compaction-test.worker.js*', (route) =>
    route.fulfill({
      contentType: 'text/javascript',
      body: `
import { serveWorker } from ${JSON.stringify(`${core}/worker-runtime.ts`)};
const originalTimeout = self.setTimeout.bind(self);
const originalClearTimeout = self.clearTimeout.bind(self);
let scheduled = 0, token = 0;
const heldTimers = new Map();
self.setTimeout = (callback, delay, ...args) => {
if (delay !== 100 && delay !== 1000) return originalTimeout(callback, delay, ...args);
scheduled++;
const id = --token;
heldTimers.set(id, () => callback(...args));
return id;
};
self.clearTimeout = (id) => {
if (typeof id === 'number' && id < 0) heldTimers.delete(id);
else originalClearTimeout(id);
};
let fault = new URL(self.location.href).searchParams.get('fault');
let compactionHeld = false;
const originalPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (value, key) {
const request = originalPut.call(this, value, key);
if (fault && this.name === 'records' && value instanceof Uint8Array &&
    value[0] === 1 && value[1] === 79 && value[2] === 83 && value[3] === 71) {
  const transaction = this.transaction;
  const phase = fault;
  fault = null;
  const reached = () => {
    compactionHeld = true;
    postMessage({ compactionBoundary: { phase, key } });
  };
  if (phase === 'abort')
    request.addEventListener('success', () => transaction.abort(), { once: true });
  else if (phase === 'before-commit')
    request.addEventListener('success', () => {
      const ledger = transaction.objectStore('sizes');
      const keepAlive = () => { ledger.get(key).onsuccess = keepAlive; };
      const fence = ledger.get(key);
      fence.onsuccess = () => { keepAlive(); reached(); };
    }, { once: true });
  else transaction.oncomplete = reached;
}
return request;
};
serveWorker(self);
const handle = self.onmessage;
self.onmessage = (event) => {
if (event.data.compactionTest === 'inspect') {
  postMessage({ compactionTest: 'inspect', scheduled, pending: heldTimers.size });
} else if (event.data.compactionTest === 'release') {
  const next = heldTimers.entries().next().value;
  if (next) {
    heldTimers.delete(next[0]);
    next[1]();
  }
  postMessage({ compactionTest: 'release', released: !!next });
} else {
  handle.call(self, event);
  if (compactionHeld && event.data.method === 'exportBlock')
    postMessage({ compactionExportQueued: event.data.args });
}
};`,
    }),
  );
}
