import { test as base, type BrowserContext } from '@playwright/test';
import type { SceneReference } from '../../apps/playground/src/scene-references.js';

declare global {
  interface Window {
    sceneReferences: {
      read(scene: string): Promise<string | null>;
      write(scene: string, value: string | null): Promise<void>;
      onRead(scene: string, check: () => void): () => void;
      onWrite(scene: string, check: (value: SceneReference) => void): () => void;
    };
  }
}

export async function installSceneReferenceFixture(context: BrowserContext) {
  await context.addInitScript(() => {
    const database = 'opensheet-playground-references';
    const storeName = 'references';
    const isReferenceStore = (store: IDBObjectStore) =>
      store.transaction.db.name === database && store.name === storeName;
    const open = () =>
      new Promise<IDBDatabase>((resolve, reject) => {
        const request = indexedDB.open(database, 1);
        request.onupgradeneeded = () => request.result.createObjectStore(storeName);
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    window.sceneReferences = {
      async read(scene) {
        const db = await open();
        try {
          return await new Promise<string | null>((resolve, reject) => {
            const request = db.transaction(storeName).objectStore(storeName).get(scene);
            request.onsuccess = () => resolve(request.result?.value ?? null);
            request.onerror = () => reject(request.error);
          });
        } finally {
          db.close();
        }
      },
      async write(scene, value) {
        const db = await open();
        try {
          await new Promise<void>((resolve, reject) => {
            const tx = db.transaction(storeName, 'readwrite');
            const store = tx.objectStore(storeName);
            const request = store.get(scene);
            request.onsuccess = () => {
              store.put({ value, revision: (request.result?.revision ?? -1) + 1 }, scene);
            };
            tx.oncomplete = () => resolve();
            tx.onabort = () => reject(tx.error);
          });
        } finally {
          db.close();
        }
      },
      onRead(scene, check) {
        const get = IDBObjectStore.prototype.get;
        IDBObjectStore.prototype.get = function (key) {
          if (key === scene && isReferenceStore(this)) check();
          return get.call(this, key);
        };
        return () => (IDBObjectStore.prototype.get = get);
      },
      onWrite(scene, check) {
        const put = IDBObjectStore.prototype.put;
        IDBObjectStore.prototype.put = function (value, key) {
          if (key === scene && isReferenceStore(this)) check(value);
          return put.call(this, value, key);
        };
        return () => (IDBObjectStore.prototype.put = put);
      },
    };
  });
}

export const test = base.extend({
  context: async ({ context }, use) => {
    await installSceneReferenceFixture(context);
    await use(context);
  },
});
