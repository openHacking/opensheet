// Keep large record bytes in the browser while checking their raw contents and ledger.
type History = {
  bytes: number;
  changes: Array<[string, { id: string } | null, { id: string } | null]>;
};

const request = <T>(pending: IDBRequest<T>) =>
  new Promise<T>((resolve, reject) => {
    pending.onsuccess = () => resolve(pending.result);
    pending.onerror = () => reject(pending.error);
  });
const json = (bytes: Uint8Array) => JSON.parse(new TextDecoder().decode(bytes.subarray(1)));
const digest = async (bytes: Uint8Array<ArrayBuffer>) =>
  [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))]
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('');

export async function readHistoryBytes(database: string, id: string) {
  const db = await request(indexedDB.open(database));
  try {
    const tx = db.transaction(['heads', 'records', 'sizes', 'scratch']);
    const range = IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);
    const store = tx.objectStore('records');
    const sizes = tx.objectStore('sizes');
    const [head, keys, records, ledgerKeys, ledger, scratch] = await Promise.all([
      request<Uint8Array<ArrayBuffer>>(tx.objectStore('heads').get(id)),
      request(store.getAllKeys(range)),
      request<Uint8Array<ArrayBuffer>[]>(store.getAll(range)),
      request(sizes.getAllKeys(range)),
      request<Uint8Array<ArrayBuffer>[]>(sizes.getAll(range)),
      request(tx.objectStore('scratch').getAllKeys(range)),
    ]);
    if (!head || keys.length !== ledgerKeys.length) throw new Error('Invalid record inventory');
    const history: Record<string, History> = {};
    let charged = head.length;
    const entries = await Promise.all(
      keys.map(async (key, i) => {
        const record = records[i];
        const [ledgerKey, storedBytes] = json(ledger[i]);
        if (ledgerKeys[i] !== key || ledgerKey !== key || storedBytes !== record.length)
          throw new Error(`Ledger mismatch for ${key}`);
        charged += record.length + ledger[i].length;
        if (record[0] === 0) {
          const [, value] = json(record);
          if (typeof value?.bytes === 'number' && Array.isArray(value.changes))
            history[String(key)] = value;
        }
        return [String(key), await digest(record), await digest(ledger[i])] as const;
      }),
    );
    const [, { past, future, historyBytes }]: [
      string,
      { past: string[]; future: string[]; historyBytes: number },
    ] = json(head);
    const state = { past, future, historyBytes };
    return { state, head: await digest(head), history, entries, charged, scratch };
  } finally {
    db.close();
  }
}
