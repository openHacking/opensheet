import { expect, test } from '@playwright/test';

const corruptions = {
  'same-length invalid header': 'Unsupported page format',
  'wrong page address': 'Historical page address differs',
  'out-of-axis cell': 'Historical page contains a cell outside the sheet axes',
  'incorrect occupancy': 'Historical page differs from its directory entry',
  'missing ledger': 'Missing or invalid storage ledger',
  'invalid checksum': 'Stored page checksum differs',
} as const;

for (const direction of ['undo', 'redo'] as const) {
  for (const [corruption, message] of Object.entries(corruptions)) {
    test(`${direction} preserves the published revision when an incoming page has ${corruption}`, async ({
      page,
    }) => {
      await page.goto('/');
      const result = await page.evaluate(
        async ({ direction, corruption, root }) => {
          const { createWorkbook, openWorkbook } = await import(
            /* @vite-ignore */ `${root}/index.ts`
          );
          const { encodeBlock } = await import(/* @vite-ignore */ `${root}/block-codec.ts`);
          const { crc32 } = await import(/* @vite-ignore */ `${root}/binary-file.ts`);
          let book = await createWorkbook({ sheets: [{ name: 'History', rows: 70, columns: 3 }] });
          const id = book.id;
          const request = <T>(value: IDBRequest<T>) =>
            new Promise<T>((resolve, reject) => {
              value.onsuccess = () => resolve(value.result);
              value.onerror = () => reject(value.error);
            });
          const db = await request(indexedDB.open('opensheet'));
          const get = (store: string, key: string) =>
            request<Uint8Array>(db.transaction(store).objectStore(store).get(key));
          const decode = (bytes: Uint8Array) =>
            JSON.parse(new TextDecoder().decode(bytes.subarray(1)))[1];
          const history = () => (direction === 'undo' ? book.undo() : book.redo());
          const values = async () => {
            const sheet = book.getSheets()[0];
            return [await sheet.range('A1').getValues(), await sheet.range('A66').getValues()];
          };
          const state = async () => ({
            revision: book.revision,
            undo: book.canUndo,
            redo: book.canRedo,
            values: await values(),
          });
          const captureStorage = async () => {
            const names = ['heads', 'records', 'sizes', 'scratch'];
            const tx = db.transaction(names);
            return Promise.all(
              names.map(async (name) => {
                const store = tx.objectStore(name);
                const range =
                  name === 'heads'
                    ? IDBKeyRange.only(id)
                    : IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);
                const [keys, records] = await Promise.all([
                  request(store.getAllKeys(range)),
                  request<Uint8Array[]>(store.getAll(range)),
                ]);
                return [name, keys.map((key, index) => [key, Array.from(records[index])])];
              }),
            );
          };
          const replace = async (key: string, raw: Uint8Array, ledger: Uint8Array | null) => {
            const tx = db.transaction(['records', 'sizes'], 'readwrite');
            tx.objectStore('records').put(raw, key);
            if (ledger) tx.objectStore('sizes').put(ledger, key);
            else tx.objectStore('sizes').delete(key);
            await new Promise<void>((resolve, reject) => {
              tx.oncomplete = () => resolve();
              tx.onabort = () => reject(tx.error);
            });
          };
          try {
            for (const value of [11, 22]) {
              await book.transaction({}, async (scope: typeof book) => {
                const sheet = scope.getSheets()[0];
                await sheet.range('A1').setValues([[value]]);
                await sheet.range('A66').setValues([[value + 100]]);
              });
            }
            if (direction === 'redo') await book.undo();
            const head = decode(await get('heads', id));
            const entryId = (direction === 'undo' ? head.past : head.future).at(-1);
            const entry = decode(await get('records', entryId));
            const change = entry.changes.find(([address]: [string]) => address.endsWith('/1/0'));
            if (entry.changes.length !== 2 || !change)
              throw new Error('Expected two incoming pages');
            const pointer = change[direction === 'undo' ? 1 : 2];
            const raw = await get('records', pointer.id);
            const ledger = await get('sizes', pointer.id);
            let damaged = raw.slice(),
              damagedLedger: Uint8Array | null = ledger;
            let repairedPage: Uint8Array | undefined;
            const prefix = (bytes: Uint8Array) => {
              const stored = new Uint8Array(bytes.length + 1);
              stored[0] = 1;
              stored.set(bytes, 1);
              return stored;
            };
            if (corruption === 'same-length invalid header') damaged[1] = 0;
            else if (corruption === 'missing ledger') damagedLedger = null;
            else if (corruption === 'invalid checksum') {
              const input = raw.slice(1);
              const packed = new Uint8Array(
                await new Response(
                  new Blob([input]).stream().pipeThrough(new CompressionStream('gzip')),
                ).arrayBuffer(),
              );
              const page = new Uint8Array(packed.length + 12);
              page.set([79, 83, 71, 3]);
              const view = new DataView(page.buffer);
              view.setUint32(4, input.length, true);
              view.setUint32(8, crc32(input) ^ 1, true);
              page.set(packed, 12);
              damaged = prefix(page);
              view.setUint32(8, crc32(input), true);
              repairedPage = prefix(page);
            } else {
              const rowId =
                corruption === 'wrong page address'
                  ? 1
                  : corruption === 'out-of-axis cell'
                    ? 90
                    : 64;
              damaged = prefix(
                encodeBlock(
                  {
                    [`${rowId}:0`]: { rowId, columnId: 0, input: { type: 'number', value: 999 } },
                  },
                  [],
                  [],
                  {},
                ),
              );
            }
            if (damaged.length !== raw.length) {
              const encoded = new TextEncoder().encode(
                JSON.stringify([pointer.id, damaged.length]),
              );
              damagedLedger = new Uint8Array(encoded.length + 1);
              damagedLedger.set(encoded, 1);
            }
            await replace(pointer.id, damaged, damagedLedger);
            const before = await state();
            const storageBefore = await captureStorage();
            const auditError = await book.verifyHistory().then(
              () => ({ code: 'verified', message: '' }),
              ({ code, message }: { code: string; message: string }) => ({ code, message }),
            );
            const rejected = await history().then(
              () => ({ code: 'committed', message: '' }),
              ({ code, message }: { code: string; message: string }) => ({ code, message }),
            );
            const after = await state();
            const sameStorage =
              JSON.stringify(await captureStorage()) === JSON.stringify(storageBefore);
            await replace(pointer.id, repairedPage ?? raw, repairedPage ? damagedLedger : ledger);
            const verified = await book.verifyHistory();
            const retried = await history();
            const restored = await values();
            await book.close();
            book = await openWorkbook(id);
            return {
              before,
              after,
              auditError,
              rejected,
              sameStorage,
              verified,
              retried,
              restored,
              reopened: await values(),
            };
          } finally {
            db.close();
            await book.deleteStorage();
          }
        },
        { direction, corruption, root: `/@fs${process.cwd()}/packages/core/src` },
      );
      const initial = direction === 'undo' ? 22 : 11;
      const restored = direction === 'undo' ? 11 : 22;
      expect(result.before.values).toEqual([[[initial]], [[initial + 100]]]);
      expect(result.after).toEqual(result.before);
      expect(result.rejected.code).toBe('CORRUPT_STORAGE');
      expect(result.rejected.message).toContain(message);
      expect(result.auditError).toEqual(result.rejected);
      expect(result.sameStorage).toBe(true);
      expect(result.verified).toMatchObject({
        revision: result.before.revision,
        undoEntries: direction === 'undo' ? 2 : 1,
        redoEntries: direction === 'undo' ? 0 : 1,
      });
      expect(result.verified.pageChecks).toBeGreaterThanOrEqual(4);
      expect(result.retried).toBe(true);
      expect(result.restored).toEqual([[[restored]], [[restored + 100]]]);
      expect(result.reopened).toEqual(result.restored);
    });
  }
}
