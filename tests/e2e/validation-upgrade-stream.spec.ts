import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

const core = `/@fs${fileURLToPath(new URL('../../packages/core/src/', import.meta.url))}`;

for (const retainRules of [false, true])
  test(`verifies and atomically restores a provisional validation upgrade with retainRules=${retainRules}`, async ({
    page,
  }) => {
    await page.route('**/verified-validation-upgrade.worker.js', (route) =>
      route.fulfill({
        contentType: 'text/javascript',
        body: `
        import { Engine } from ${JSON.stringify(core + 'engine.ts')};
        import { Database } from ${JSON.stringify(core + 'storage.ts')};
        self.onmessage = async ({ data }) => {
          const { database, targetId, sourceId, revision, backup, candidate, invalid, retainRules } = data;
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
            if (retainRules) {
              const error = await engine.importVerifiedValidationUpgrade(sourceId, revision, backup, invalid[0], true)
                .then(() => 'published', (error) => error.code);
              results.push({ error, revision: engine.view().revision, unchanged: JSON.stringify(await capture()) === before });
            }
            const published = await engine.importVerifiedValidationUpgrade(sourceId, revision, backup, candidate, retainRules);
            const head = await db.get('heads', targetId);
            const stored = await db.get('records', head.meta);
            await engine.close();
            self.postMessage({ results, oldRevision: old.revision, newRevision: published.revision, engineVersion: head.engineFormatVersion, storedVersion: stored.snapshot.schemaVersion });
          } catch (error) {
            await engine.close();
            self.postMessage({ error: String(error) });
          }
        };
      `,
      }),
    );
    await page.goto('/');
    const result = await page.evaluate(
      async ({ path, retainRules }) => {
        const { Workbook, createWorkbook, createWorkbookFile, openWorkbook, validateWorkbookFile } =
          await import(/* @vite-ignore */ path + 'index.ts');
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
          let legacy = 'accepted';
          try {
            validateWorkbookFile(content);
          } catch (error) {
            legacy = (error as { code: string }).code;
          }
          const ruleBearing = structuredClone(content);
          ruleBearing.sheets[0].validation = [
            {
              id: 'subtotal',
              range: { startRow: 0, startColumn: 1, endRow: 1, endColumn: 2 },
              rule: {
                kind: 'formula',
                expression: 'B1<50',
                allowBlank: false,
                policy: 'reject',
              },
            },
            {
              id: 'quantity',
              range: { startRow: 65, startColumn: 0, endRow: 66, endColumn: 1 },
              rule: {
                kind: 'number',
                operator: 'lte',
                first: 20,
                allowBlank: false,
                policy: 'warn',
              },
            },
          ];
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
              candidate: retainRules ? new Blob([JSON.stringify(ruleBearing)]) : candidate,
              invalid,
              retainRules,
            });
          });
          target = await openWorkbook(targetId, { database });
          const restored = target.getSheets()[0];
          const initial = {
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
          if (!retainRules) return { ...initial, enforcement: undefined };
          const reject = (pending: Promise<unknown>) =>
            pending.then(
              () => 'accepted',
              (error: { code: string }) => error.code,
            );
          const startingRevision = target.revision;
          const warning = await reject(restored.range('A66').setValues([[21]]));
          const dependentReject = await reject(
            target
              .getSheets()[1]
              .range('B1')
              .setValues([[40]]),
          );
          const nativeExport = await reject(target.toJSON());
          const binaryExport = await reject(target.streamBinary().next());
          const failedRevision = target.revision;
          await restored.range('A66').setValues([[20]]);
          await restored.insertRows(0, 1);
          const shiftedReject = await reject(restored.range('A67').setValues([[40]]));
          await target.undo();
          const undone = await restored.range('B1').getDisplayValues();
          const undoneReject = await reject(restored.range('A66').setValues([[40]]));
          await target.redo();
          await target.close();
          target = await openWorkbook(targetId, { database });
          const reopened = target.getSheets()[0];
          const reopenReject = await reject(reopened.range('A67').setValues([[40]]));
          const audited = await target.verifyHistory();
          return {
            ...initial,
            enforcement: {
              warning,
              dependentReject,
              nativeExport,
              binaryExport,
              failedRevision,
              startingRevision,
              shiftedReject,
              undone,
              undoneReject,
              reopenReject,
              auditRevision: audited.revision,
              reopened: await reopened.range('B2').getDisplayValues(),
            },
          };
        } finally {
          await target.deleteStorage();
          await source.deleteStorage();
        }
      },
      { path: core, retainRules },
    );
    expect(result.imported).toEqual({
      results: [
        { error: 'UNSUPPORTED_FEATURE', revision: 0, unchanged: true },
        { error: 'BACKUP_MISMATCH', revision: 0, unchanged: true },
        { error: 'BACKUP_MISMATCH', revision: 0, unchanged: true },
        ...(retainRules ? [{ error: 'VALIDATION_REJECTED', revision: 0, unchanged: true }] : []),
      ],
      oldRevision: 0,
      newRevision: 1,
      engineVersion: retainRules ? 2 : 1,
      storedVersion: retainRules ? 4 : 3,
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
    if (retainRules)
      expect(result.enforcement).toEqual({
        warning: 'VALIDATION_WARNING',
        dependentReject: 'VALIDATION_REJECTED',
        nativeExport: 'UNSUPPORTED_FEATURE',
        binaryExport: 'UNSUPPORTED_FEATURE',
        failedRevision: 1,
        startingRevision: 1,
        shiftedReject: 'VALIDATION_REJECTED',
        undone: [['43.00']],
        undoneReject: 'VALIDATION_REJECTED',
        reopenReject: 'VALIDATION_REJECTED',
        auditRevision: 5,
        reopened: [['43.00']],
      });
  });
