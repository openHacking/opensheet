import { expect, test } from '@playwright/test';

for (const fault of [
  'none',
  'source-edit',
  'cancel',
  'quota',
  'terminate-scratch',
  'terminate-head',
] as const) {
  test(`verified migration publishes atomically with ${fault}`, async ({ page }) => {
    if (fault === 'quota' || fault.startsWith('terminate-')) {
      await page.route(/\/engine\.worker\.[jt]s\?.*worker_file/, async (route) => {
        const response = await route.fetch();
        await route.fulfill({
          response,
          body:
            `
            let migrationFault;
            self.addEventListener('message', (event) => {
              if (event.data?.migrationFault) migrationFault = event.data.migrationFault;
            }, true);
            const put = IDBObjectStore.prototype.put;
            IDBObjectStore.prototype.put = function (...args) {
              if (migrationFault === 'quota' && this.name === 'heads') {
                migrationFault = undefined;
                this.transaction.abort();
                throw new DOMException('Injected migration publication quota', 'QuotaExceededError');
              }
              const request = put.apply(this, args);
              if ((migrationFault === 'terminate-scratch' && this.name === 'scratch') ||
                  (migrationFault === 'terminate-head' && this.name === 'heads')) {
                const reached = migrationFault;
                migrationFault = undefined;
                this.transaction.oncomplete = () => self.postMessage({ migrationFaultReached: reached });
              }
              return request;
            };
          ` + (await response.text()),
        });
      });
    }
    await page.goto('/');
    const result = await page.evaluate(
      async ({ fault, root }) => {
        const { createWorkbook, openWorkbook } = await import(
          /* @vite-ignore */ `${root}/index.ts`
        );
        const source = await createWorkbook({
          sheets: [{ name: 'Original', rows: 6400, columns: 3 }],
        });
        let target = await createWorkbook({
          sheets: [{ name: 'Destination', rows: 6, columns: 3 }],
        });
        const sourceSheet = source.getSheets()[0];
        const targetId = target.id;
        const request = <T>(input: IDBRequest<T>) =>
          new Promise<T>((resolve, reject) => {
            input.onsuccess = () => resolve(input.result);
            input.onerror = () => reject(input.error);
          });
        const db = await request(indexedDB.open('opensheet'));
        const storedHead = async (id: string) =>
          Array.from(
            await request<Uint8Array>(db.transaction('heads').objectStore('heads').get(id)),
          );
        const targetStorage = async () => {
          const stores = ['heads', 'records', 'sizes', 'scratch'];
          const tx = db.transaction(stores);
          return Promise.all(
            stores.map(async (name) => {
              const store = tx.objectStore(name);
              const range =
                name === 'heads'
                  ? IDBKeyRange.only(targetId)
                  : IDBKeyRange.bound(`${targetId}/`, `${targetId}/\uffff`);
              const [keys, data] = await Promise.all([
                request(store.getAllKeys(range)),
                request<Uint8Array[]>(store.getAll(range)),
              ]);
              return keys.map((key, i) => [key, Array.from(data[i])]);
            }),
          );
        };
        const save = async () => {
          const chunks: BlobPart[] = [];
          for await (const chunk of source.streamBinary()) chunks.push(chunk as BlobPart);
          return new Blob(chunks);
        };
        try {
          await sourceSheet.range('A1:A6400').fillSeries({ start: 1, step: 1 });
          await sourceSheet.range('B1').setFormulas([['SUM(A1:A6400)']]);
          await sourceSheet.range('B2').setValues([['redo marker']]);
          await source.undo();
          const sourceRevision = source.revision;
          const sourceHead = await storedHead(source.id);
          const backup = await save();
          const targetSheet = target.getSheets()[0];
          await targetSheet.range('A1').setValues([['prior destination']]);
          const before = await targetStorage();
          const oldRevision = target.revision;
          const controller = new AbortController();
          const upgradeToNamedRanges = fault !== 'none';
          const interrupted = fault.startsWith('terminate-');
          let faultReached: string | undefined;
          if (fault === 'quota' || interrupted) {
            const worker = (target as unknown as { worker: Worker }).worker;
            worker.addEventListener('message', ({ data }) => {
              if (!data.migrationFaultReached) return;
              faultReached = data.migrationFaultReached;
              target.dispose();
            });
            worker.postMessage({ migrationFault: fault });
          }
          let sourceEdit: Promise<unknown> | undefined;
          const remove = target.onProgress((progress: { phase: string; completed: number }) => {
            if (progress.phase !== 'import-store' || progress.completed !== 1) return;
            if (fault === 'source-edit' && !sourceEdit)
              sourceEdit = sourceSheet.range('A1').setValues([[1001]]);
            if (fault === 'cancel') controller.abort();
          });
          const code = await target
            .importMigrationBackup(source, backup, {
              signal: controller.signal,
              upgradeToNamedRanges,
            })
            .then(
              () => 'committed',
              (error: { code: string }) => error.code,
            );
          remove();
          await sourceEdit;
          if (interrupted) target = await openWorkbook(targetId);
          const failedCleanly = JSON.stringify(await targetStorage()) === JSON.stringify(before);
          const sourceUnchanged =
            JSON.stringify(await storedHead(source.id)) === JSON.stringify(sourceHead);
          const committed = code === 'committed' || fault === 'terminate-head';
          const failureValue = !committed
            ? await target.getSheets()[0].range('A1').getValues()
            : undefined;
          const failedRevision = target.revision;
          if (!committed) {
            if (!interrupted) {
              await target.close();
              target = await openWorkbook(targetId);
            }
            await target.importMigrationBackup(
              source,
              fault === 'source-edit' ? await save() : backup,
              { upgradeToNamedRanges },
            );
          }
          const lastRevision = target.revision;
          await target.close();
          target = await openWorkbook(targetId);
          const migrated = target.getSheets()[0];
          return {
            code,
            faultReached,
            failedCleanly,
            failureValue,
            failedRevision,
            oldRevision,
            sourceUnchanged,
            sourceRevision,
            currentSourceRevision: source.revision,
            sourceCanRedo: source.canRedo,
            sourceUsesNames: source.usesNamedFormulas(),
            targetUsesNames: target.usesNamedFormulas(),
            targetCanUndo: target.canUndo,
            targetCanRedo: target.canRedo,
            lastRevision,
            reopenedRevision: target.revision,
            name: migrated.name,
            values: await migrated.range('A1:B1').getValues(),
            formula: await migrated.range('B1').getFormulas(),
          };
        } finally {
          db.close();
          await target.deleteStorage();
          await source.deleteStorage();
        }
      },
      { fault, root: `/@fs${process.cwd()}/packages/core/src` },
    );
    expect(result.code).toBe(
      {
        none: 'committed',
        'source-edit': 'REVISION_CONFLICT',
        cancel: 'ABORTED',
        quota: 'QuotaExceededError',
        'terminate-scratch': 'DISPOSED',
        'terminate-head': 'DISPOSED',
      }[fault],
    );
    if (fault.startsWith('terminate-')) expect(result.faultReached).toBe(fault);
    if (fault !== 'none' && fault !== 'terminate-head') {
      expect(result.failedCleanly).toBe(true);
      expect(result.failedRevision).toBe(result.oldRevision);
      expect(result.failureValue).toEqual([['prior destination']]);
    }
    expect(result.lastRevision).toBe(result.oldRevision + 1);
    expect(result.reopenedRevision).toBe(result.lastRevision);
    expect(result.name).toBe('Original');
    expect(result.values).toEqual(fault === 'source-edit' ? [[1001, 20484200]] : [[1, 20483200]]);
    expect(result.formula).toEqual([['SUM(A1:A6400)']]);
    expect(result.targetCanUndo).toBe(false);
    expect(result.targetCanRedo).toBe(false);
    expect(result.sourceUsesNames).toBe(false);
    expect(result.targetUsesNames).toBe(fault !== 'none');
    expect(result.sourceUnchanged).toBe(fault !== 'source-edit');
    expect(result.currentSourceRevision).toBe(
      result.sourceRevision + Number(fault === 'source-edit'),
    );
    expect(result.sourceCanRedo).toBe(fault !== 'source-edit');
  });
}
