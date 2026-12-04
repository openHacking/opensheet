const readRequest = <T>(request: IDBRequest<T>) =>
  new Promise<T>((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });

export async function readWorkbookStorage(database: string, id: string) {
  const db = await readRequest(indexedDB.open(database));
  try {
    const tx = db.transaction(['heads', 'records', 'sizes', 'scratch']);
    const range = IDBKeyRange.bound(`${id}/`, `${id}/\uffff`);
    const entries = async (name: string) => {
      const store = tx.objectStore(name);
      const [keys, values] = await Promise.all([
        readRequest(store.getAllKeys(range)),
        readRequest<Uint8Array[]>(store.getAll(range)),
      ]);
      return keys.map((key, i) => [String(key), [...values[i]]] as const);
    };
    const [head, records, sizes, scratch] = await Promise.all([
      readRequest<Uint8Array | undefined>(tx.objectStore('heads').get(id)),
      entries('records'),
      entries('sizes'),
      entries('scratch'),
    ]);
    const ledger = new Map(sizes);
    for (const [key, bytes] of records) {
      const stored = ledger.get(key);
      if (!stored) throw new Error('Missing ledger entry');
      const [name, size] = JSON.parse(new TextDecoder().decode(new Uint8Array(stored.slice(1))));
      if (name !== key || size !== bytes.length) throw new Error('Ledger mismatch');
    }
    if (records.length !== sizes.length) throw new Error('Extra ledger entry');
    const charged =
      (head?.length ?? 0) + [...records, ...sizes].reduce((n, [, bytes]) => n + bytes.length, 0);
    return { head: head ? [...head] : null, records, sizes, scratch, charged };
  } finally {
    db.close();
  }
}

export async function readCompactionStorage(database: string, id: string) {
  const { head, ...storage } = await readWorkbookStorage(database, id);
  if (!head) throw new Error('Missing workbook head');
  return { head, ...storage };
}
