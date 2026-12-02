import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

const core = `/@fs${fileURLToPath(new URL('../../packages/core/src/', import.meta.url))}`;

test('verifies and atomically restores a streamed provisional validation upgrade', async ({
  page,
}) => {
  await page.route('**/verified-validation-upgrade.worker.js', (route) =>
    route.fulfill({
      contentType: 'text/javascript',
      body: `
        import { Engine } from ${JSON.stringify(core + 'engine.ts')};
        import { Database } from ${JSON.stringify(core + 'storage.ts')};
        self.onmessage = async ({ data }) => {
          const { database, targetId, sourceId, revision, backup, candidate, invalid } = data;
          const db = await Database.open(database);
          const engine = new Engine(db, targetId);
          try {
            const old = await engine.open();
            const capture = () => {
              const stores = ['heads', 'records', 'sizes', 'scratch'];
              const tx = db.db.transaction(stores);
              const request = (get) => new Promise((resolve, reject) => {
                get.onsuccess = () => resolve(get.result);
                get.onerror = () => reject(get.error);
              });
              return Promise.all(stores.map(async (name) => {
                const range = name === 'heads'
                  ? IDBKeyRange.only(targetId)
                  : IDBKeyRange.bound(targetId + '/', targetId + '/\uffff');
                const store = tx.objectStore(name);
                const [keys, raw] = await Promise.all([
                  request(store.getAllKeys(range)),
                  request(store.getAll(range)),
                ]);
                return keys.map((key, index) => [key, Array.from(raw[index])]);
              }));
            };
            const before = JSON.stringify(await capture());
            const results = [];
            for (const file of invalid) {
              const error = await engine.importVerifiedValidationUpgrade(sourceId, revision, backup, file)
                .then(() => 'published', (error) => error.code);
              results.push({ error, revision: engine.view().revision, unchanged: JSON.stringify(await capture()) === before });
            }
            const published = await engine.importVerifiedValidationUpgrade(sourceId, revision, backup, candidate);
            await engine.close();
            self.postMessage({ results, oldRevision: old.revision, newRevision: published.revision });
          } catch (error) {
            await engine.close();
            self.postMessage({ error: String(error) });
          }
        };
      `,
    }),
  );
  await page.goto('/');
  const result = await page.evaluate(async (path) => {
    const { Workbook, createWorkbook, createWorkbookFile, openWorkbook } = await import(
      /* @vite-ignore */ path + 'index.ts'
    );
    const { streamValidationUpgrade } = await import(
      /* @vite-ignore */ path + 'rule-free-validation-backup.ts'
    );
    const database = 'validation-conversion-' + crypto.randomUUID();
    const file = createWorkbookFile({
      sheets: [{ name: 'Data', rows: 70, columns: 3 }, { name: 'Rates' }],
    });
    file.dateSystem = '1904';
    file.extensions = { fixture: { conversion: true } };
    file.sheets[1].hidden = true;
    const source = await new Workbook(file, { database }).ready();
    let target = await createWorkbook({}, { database });
    const targetId = target.id;
    try {
      const [sheet, rates] = source.getSheets();
      await sheet.range('A1').setValues([[-0]]);
      await sheet.range('A66').setValues([[19]]);
      await rates.range('B1').setValues([[23]]);
      await sheet.range('B1').setFormulas([['A66+Rates!B1']]);
      await sheet.range('B1').setStyle({ bold: true, numberFormat: '0.00' });
      await sheet.range('C3').setValues([['redo marker']]);
      await source.undo();
      const revision = source.revision;
      const pieces: BlobPart[] = [];
      for await (const chunk of source.streamBinary()) pieces.push(chunk as BlobPart);
      const backup = new Blob(pieces);
      const controller = new AbortController();
      const interrupted = streamValidationUpgrade(backup, controller.signal);
      await interrupted.next();
      controller.abort();
      const cancellation = await interrupted.next().then(
        () => 'continued',
        (error: Error) => error.name,
      );
      const chunks: string[] = [];
      for await (const chunk of streamValidationUpgrade(backup)) chunks.push(chunk);
      const candidate = new Blob(chunks);
      const content = JSON.parse(await candidate.text());
      const activeRule = structuredClone(content);
      activeRule.sheets[0].validation = [
        {
          id: 'required',
          range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
          rule: { kind: 'list', values: [42], allowBlank: false, policy: 'reject' },
        },
      ];
      const changed = structuredClone(content);
      changed.sheets[0].blocks[1].data.numbers.values[0] = 999;
      const missing = structuredClone(content);
      missing.sheets[1].blocks.pop();
      const invalid = [activeRule, changed, missing].map(
        (input) => new Blob([JSON.stringify(input)]),
      );
      const legacy = await target.importJSON(candidate).then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
      await target.close();
      const imported = await new Promise((resolve, reject) => {
        const worker = new Worker('/verified-validation-upgrade.worker.js', { type: 'module' });
        worker.onmessage = ({ data }) => {
          worker.terminate();
          resolve(data);
        };
        worker.onerror = (error) => {
          worker.terminate();
          reject(new Error(error.message));
        };
        worker.postMessage({
          database,
          targetId,
          sourceId: source.id,
          revision,
          backup,
          candidate,
          invalid,
        });
      });
      target = await openWorkbook(targetId, { database });
      const restored = target.getSheets()[0];
      return {
        imported,
        legacy,
        cancellation,
        version: content.schemaVersion,
        validation: content.sheets.map((sheet: { validation: unknown }) => sheet.validation),
        negativeZero: Object.is((await restored.range('A1').getValues())[0][0], -0),
        formula: await restored.range('B1').getFormulas(),
        display: await restored.range('B1').getDisplayValues(),
        dateSystem: target.metadata.dateSystem,
        extensions: target.metadata.extensions,
        sourceStillIntact: source.revision === revision && source.canRedo,
      };
    } finally {
      await target.deleteStorage();
      await source.deleteStorage();
    }
  }, core);
  expect(result.imported).toEqual({
    results: [
      { error: 'UNSUPPORTED_FEATURE', revision: 0, unchanged: true },
      { error: 'BACKUP_MISMATCH', revision: 0, unchanged: true },
      { error: 'BACKUP_MISMATCH', revision: 0, unchanged: true },
    ],
    oldRevision: 0,
    newRevision: 1,
  });
  expect(result).toMatchObject({
    legacy: 'UNSUPPORTED_VERSION',
    cancellation: 'AbortError',
    version: 4,
    validation: [[], []],
    negativeZero: true,
    formula: [['A66+Rates!B1']],
    display: [['42.00']],
    dateSystem: '1904',
    extensions: { fixture: { conversion: true } },
    sourceStillIntact: true,
  });
});
