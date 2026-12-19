import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { createServer } from 'node:http';
import { copyFileSync, mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { chromium, firefox, webkit } from '@playwright/test';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';
import { fetchReviewedArchives } from './reviewed-archives.mjs';

const output = process.argv[2];
const args = process.argv.slice(3);
const injectHeadAbort = args.includes('--head-abort');
const namedCopy = args.includes('--named-copy');
const namedUpgrade = args.includes('--named-upgrade');
const packLocal = args.includes('--pack-local');
const artifactOptions = args.filter((arg) => arg.startsWith('--artifacts='));
const reviewOptions = args.filter((arg) => arg.startsWith('--api-review='));
if (
  reviewOptions.length > 1 ||
  reviewOptions.includes('--api-review=') ||
  artifactOptions.length > 1 ||
  (packLocal && artifactOptions.length) ||
  (namedUpgrade && !namedCopy) ||
  new Set(args).size !== args.length ||
  args.some(
    (arg) =>
      !['--head-abort', '--named-copy', '--named-upgrade', '--pack-local'].includes(arg) &&
      !arg.startsWith('--artifacts=') &&
      !arg.startsWith('--api-review='),
  )
)
  throw new Error('Unknown or duplicate option');
const artifacts = resolve(
  artifactOptions[0]?.slice('--artifacts='.length) ?? 'artifacts/opensheet-0.2.0-dev.0',
);
const review =
  reviewOptions[0]?.slice('--api-review='.length) ??
  fileURLToPath(
    new URL('../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-04.json', import.meta.url),
  );
if (!output)
  throw new Error(
    'Usage: node scripts/historical-upgrade-acceptance.mjs NEW_REPORT.json [--named-copy [--named-upgrade]] [--head-abort] [--pack-local | --artifacts=DIRECTORY] [--api-review=REVIEWED_REPORT.json]',
  );
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const report = {
  startedAt: new Date().toISOString(),
  source: sourceFingerprint(),
  node: process.version,
  results: [],
  injectHeadAbort,
  namedCopy,
  namedUpgrade,
  artifactDirectory: packLocal ? null : artifacts,
  scope:
    'Published npm core 0.1.1 and candidate archives, separately installed and esbuild-bundled in one localhost origin. A historical workbook per browser covers upgrade, worksheet metadata backup compatibility and rollback. Optional head-transaction abort is injected into the served candidate Worker. Physical crash recovery and in-place downgrade are outside this run.',
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');
const temp = mkdtempSync(join(tmpdir(), 'opensheet-upgrade-'));
let server;
try {
  const archives = join(temp, 'archives');
  mkdirSync(archives);
  const historical = join(temp, 'historical');
  const packageNames = ['@opensheetjs/core', '@opensheetjs/formula'];
  const pinned = fetchReviewedArchives(review, historical, packageNames);
  const historicalPackages = packageNames.map((name) => {
    const { file, version, integrity } = pinned[name];
    assert.equal(version, '0.1.1', `${name}: the workbook fixture requires 0.1.1`);
    return { name, version, integrity, sha256: hash(readFileSync(join(historical, file))) };
  });
  const [core, formula] = historicalPackages;
  report.historical = { ...core, formula, review };
  const candidateManifest = packLocal
    ? null
    : JSON.parse(readFileSync(join(artifacts, 'manifest.json'), 'utf8'));
  for (const folder of ['core', 'formula']) {
    const filename = `${folder}.tgz`;
    const archive = join(archives, filename);
    if (packLocal) {
      execFileSync(process.execPath, ['scripts/pack-candidate.mjs', folder, archive], {
        encoding: 'utf8',
        timeout: 120_000,
      });
    } else {
      copyFileSync(join(artifacts, filename), archive);
      assert.equal(
        hash(readFileSync(archive)),
        candidateManifest.packages.find((item) => item.file === filename)?.sha256,
        `${folder}: candidate archive mismatch`,
      );
    }
  }
  report.candidate = {
    coreSha256: hash(readFileSync(join(archives, 'core.tgz'))),
    formulaSha256: hash(readFileSync(join(archives, 'formula.tgz'))),
  };
  for (const version of ['old', 'new']) {
    const dir = join(temp, version);
    mkdirSync(dir);
    const dependencies = Object.fromEntries(
      packageNames.map((name) => [
        name,
        version === 'old'
          ? `file:../historical/${pinned[name].file}`
          : `file:../archives/${name.split('/')[1]}.tgz`,
      ]),
    );
    writeFileSync(
      join(dir, 'package.json'),
      JSON.stringify({
        private: true,
        type: 'module',
        dependencies,
        pnpm: { overrides: dependencies },
      }),
    );
    execFileSync(
      'pnpm',
      ['install', '--prefer-offline', '--ignore-scripts', '--strict-peer-dependencies'],
      { cwd: dir, encoding: 'utf8', stdio: 'pipe', timeout: 120000 },
    );
    const dist = join(dir, 'node_modules/@opensheetjs/core/dist');
    for (const [input, name] of [
      ['index.js', 'main.js'],
      ['engine.worker.js', 'engine.worker.js'],
    ])
      await build({
        entryPoints: [join(dist, input)],
        bundle: true,
        platform: 'browser',
        format: 'esm',
        target: 'es2022',
        outfile: join(dir, name),
      });
    const lock = readFileSync(join(dir, 'pnpm-lock.yaml'));
    const lockPath = output.replace(/\.json$/, '') + `.${version}-consumer-lock.yaml`;
    writeFileSync(lockPath, lock, { flag: 'wx' });
    report[`${version}Assets`] = {
      main: hash(readFileSync(join(dir, 'main.js'))),
      worker: hash(readFileSync(join(dir, 'engine.worker.js'))),
      lock: { path: lockPath, sha256: hash(lock) },
    };
  }
  const injection = `
let abortNextHead = false;
addEventListener('message', event => { if (event.data.armHeadAbort) { abortNextHead = true; postMessage({headFaultArmed:true}); } });
const originalHeadPut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function(...args) {
 if (abortNextHead && this.name === 'heads') { abortNextHead=false; this.transaction.abort(); postMessage({headFaultTriggered:true}); throw new DOMException('Injected head transaction abort','AbortError'); }
 return originalHeadPut.apply(this,args);
};`;
  const candidateWorker = readFileSync(join(temp, 'new', 'engine.worker.js'));
  const servedCandidateWorker = injectHeadAbort
    ? Buffer.concat([candidateWorker, Buffer.from(injection)])
    : candidateWorker;
  report.newAssets.servedWorker = hash(servedCandidateWorker);
  server = createServer((req, res) => {
    const path = req.url;
    if (path === '/') {
      res.writeHead(200, { 'Content-Type': 'text/html' });
      res.end('<!doctype html><body>Upgrade test</body>');
      return;
    }
    const match = /^\/(old|new)\/(main|engine\.worker)\.js$/.exec(path);
    if (!match) {
      res.writeHead(404);
      res.end();
      return;
    }
    res.writeHead(200, { 'Content-Type': 'text/javascript' });
    const bytes = readFileSync(join(temp, match[1], `${match[2]}.js`));
    res.end(
      injectHeadAbort && match[1] === 'new' && match[2] === 'engine.worker'
        ? servedCandidateWorker
        : bytes,
    );
  });
  await new Promise((done) => server.listen(0, '127.0.0.1', done));
  const url = `http://127.0.0.1:${server.address().port}/`;
  for (const [engine, launcher] of Object.entries({ chromium, firefox, webkit })) {
    const browser = await launcher.launch();
    try {
      const page = await browser.newPage();
      await page.goto(url);
      const result = await page.evaluate(
        async ({ injectHeadAbort, namedCopy, namedUpgrade }) => {
          const old = await import('/old/main.js'),
            next = await import('/new/main.js');
          const database = 'upgrade-' + crypto.randomUUID();
          const book = await old.createWorkbook(
            {
              sheets: [
                { name: 'Data', rows: 16, columns: 3 },
                { name: 'Rates', rows: 16, columns: 3 },
              ],
            },
            { database },
          );
          const id = book.id,
            [sheet, rates] = book.getSheets();
          await sheet.range('A1:B1').setValues([[7, 5]]);
          await sheet.range('C1').setFormulas([['A1+B1']]);
          await sheet.range('B1').setStyle({ bold: true, numberFormat: '0.00' });
          await rates.range('A1').setValues([[3]]);
          await rates.range('B1').setFormulas([['Data!A1+3']]);
          await sheet.range('A3:A14').setValues(Array.from({ length: 12 }, () => ['重复文本🙂']));
          await rates.range('A3:A14').setValues(Array.from({ length: 12 }, () => ['repeat-text']));
          await sheet.range('B2').setValues([['merged']]);
          await sheet.range('B2:C2').merge();
          await sheet.setRowHeight(2, 37);
          await sheet.setRowHidden(3, true);
          await sheet.setColumnWidth(1, 143);
          await sheet.setFreeze(1, 1);
          await sheet.range('A1').setValues([[8]]);
          if (!(await book.undo())) throw Error('old undo unavailable');
          const oldValues = await sheet.range('A1:C1').getValues();
          const metadata = async (workbook) => {
            const sheets = workbook.getSheets(),
              data = workbook.sheetData(sheets[0].id);
            return {
              names: sheets.map((entry) => entry.name),
              rates: await sheets[1].range('A1:B1').getValues(),
              rateFormula: (await sheets[1].range('B1').getFormulas())[0][0],
              mainFormula: (await sheets[0].range('C1').getFormulas())[0][0],
              mergedValue: (await sheets[0].range('B2').getValues())[0][0],
              unicodeStrings: await sheets[0].range('A3:A14').getValues(),
              repeatedStrings: await sheets[1].range('A3:A14').getValues(),
              merges: data.merges,
              freeze: data.freeze,
              rowSize: data.rows[data.rowOrder[2]]?.size,
              rowHidden: data.rows[data.rowOrder[3]]?.hidden,
              columnSize: data.columns[data.columnOrder[1]]?.size,
            };
          };
          const oldMetadata = await metadata(book);
          const file = await book.toJSON();
          const parts = [];
          for await (const part of book.streamBinary()) parts.push(part);
          const historicalBinary = new Blob(parts);
          await book.close();
          const snapshot = async (workbookId) => {
            const db = await new Promise((resolveDb, reject) => {
              const r = indexedDB.open(database);
              r.onsuccess = () => resolveDb(r.result);
              r.onerror = () => reject(r.error);
            });
            try {
              const stores = [...db.objectStoreNames].sort(),
                out = {};
              for (const name of stores) {
                const tx = db.transaction(name, 'readonly'),
                  store = tx.objectStore(name);
                const keys = await new Promise((resolveKeys, reject) => {
                  const q = store.getAllKeys();
                  q.onsuccess = () => resolveKeys(q.result);
                  q.onerror = () => reject(q.error);
                });
                const values = await new Promise((resolveValues, reject) => {
                  const q = store.getAll();
                  q.onsuccess = () => resolveValues(q.result);
                  q.onerror = () => reject(q.error);
                });
                out[name] = keys
                  .map((key, i) => [
                    key,
                    values[i] instanceof Uint8Array ? Array.from(values[i]) : values[i],
                  ])
                  .filter(
                    ([key]) =>
                      !workbookId || key === workbookId || key.startsWith(workbookId + '/'),
                  );
              }
              return JSON.stringify(out);
            } finally {
              db.close();
            }
          };
          const armHeadAbort = async (workbook) => {
            const worker = workbook.worker;
            let triggered = false;
            worker.addEventListener('message', (event) => {
              if (event.data.headFaultTriggered) triggered = true;
            });
            await new Promise((resolveArmed) => {
              worker.addEventListener('message', function handler(event) {
                if (event.data.headFaultArmed) {
                  worker.removeEventListener('message', handler);
                  resolveArmed();
                }
              });
              worker.postMessage({ method: 'cancelRequest', args: [-1], armHeadAbort: true });
            });
            return () => triggered;
          };
          let json;
          try {
            const reader = new next.FileReader(file);
            try {
              const range = reader.getSheetById(file.sheets[0].id).range('A1:C1');
              json = { values: range.getValues(), display: range.getDisplayValues() };
            } finally {
              reader.dispose();
            }
          } catch (error) {
            json = { error: { code: error.code, message: error.message } };
          }
          const imports = {};
          for (const format of ['json', 'binary']) {
            let target = await next.createWorkbook(
              { sheets: [{ name: 'Target', rows: 4, columns: 3 }] },
              { database },
            );
            try {
              let targetSheet = target.getSheets()[0];
              await targetSheet.range('A1').setValues([['keep']]);
              const revision = target.revision;
              let invalid;
              if (format === 'json') invalid = { ...file, schemaVersion: 99 };
              else {
                invalid = new Uint8Array(await historicalBinary.arrayBuffer());
                invalid[3] = 99;
              }
              let error;
              try {
                if (format === 'json') await target.importJSON(invalid);
                else await target.importBinary(invalid);
              } catch (failure) {
                error = failure.code;
              }
              const rejected = {
                error,
                revisionUnchanged: target.revision === revision,
                value: (await targetSheet.range('A1').getValues())[0][0],
              };
              const rejectedId = target.id;
              await target.close();
              target = await next.openWorkbook(rejectedId, { database });
              targetSheet = target.getSheets()[0];
              rejected.reopenedRevisionUnchanged = target.revision === revision;
              rejected.reopenedValue = (await targetSheet.range('A1').getValues())[0][0];
              rejected.undo = await target.undo();
              rejected.redo = await target.redo();
              rejected.afterRedo = (await targetSheet.range('A1').getValues())[0][0];
              if (format === 'json') await target.importJSON(file);
              else await target.importBinary(historicalBinary);
              let active = target.getSheets()[0];
              const values = await active.range('A1:C1').getValues(),
                display = await target.display(active.id, 0, 1);
              const importedId = target.id;
              await target.close();
              target = await next.openWorkbook(importedId, { database });
              active = target.getSheets()[0];
              imports[format] = {
                rejected,
                values,
                display,
                reopened: await active.range('A1:C1').getValues(),
                metadata: await metadata(target),
              };
            } finally {
              await target.deleteStorage();
              target.dispose();
            }
          }
          const printSettings = {
            range: { startRow: 0, startColumn: 0, endRow: 14, endColumn: 3 },
            paper: 'A5',
            orientation: 'landscape',
            scale: 75,
            repeatRows: [0, 1],
            rowBreaks: [7],
          };
          const checkMetadataCompatibility = async (field, apply, clear) => {
            const source = await next.createWorkbook({}, { database });
            const target = await old.createWorkbook({}, { database });
            const backup = async () => {
              const json = await source.toNativeJSON();
              const chunks = [];
              for await (const chunk of source.streamBinary()) chunks.push(chunk);
              return { json, binary: new Blob(chunks) };
            };
            try {
              await source.importBinary(historicalBinary);
              const sheet = source.getSheets()[0];
              await apply(sheet);
              const { json, binary } = await backup();
              await next.verifyJSON(JSON.stringify(json));
              await next.verifyBinary(binary);

              const targetSheet = target.getSheets()[0];
              await targetSheet.range('A1').setValues([['before']]);
              await targetSheet.range('A1').setValues([['after']]);
              if (!(await target.undo()))
                throw Error('Worksheet metadata redo fixture unavailable');
              const revision = target.revision;
              const previous = await snapshot(target.id);
              const rejected = {};
              for (const [format, restore] of [
                ['json', () => target.importJSON(json)],
                ['binary', () => target.importBinary(binary)],
              ]) {
                try {
                  await restore();
                  rejected[format] = 'accepted';
                } catch (error) {
                  rejected[format] = error.code;
                }
              }
              const compatibility = {
                schema: json.schemaVersion,
                osb: await binary.slice(0, 4).text(),
                settings: json.sheets[0][field],
                rejected,
                storesUnchanged: (await snapshot(target.id)) === previous,
                revisionUnchanged: target.revision === revision,
                value: (await targetSheet.range('A1').getValues())[0][0],
                redo: await target.redo(),
                redone: (await targetSheet.range('A1').getValues())[0][0],
                afterClearing: {},
              };
              await clear(sheet);
              const compatible = await backup();
              for (const [format, restore] of [
                ['json', () => target.importJSON(compatible.json)],
                ['binary', () => target.importBinary(compatible.binary)],
              ]) {
                await restore();
                compatibility.afterClearing[format] = await target
                  .getSheets()[0]
                  .range('A1:C1')
                  .getValues();
              }
              return compatibility;
            } finally {
              await target.deleteStorage();
              await source.deleteStorage();
              target.dispose();
              source.dispose();
            }
          };
          const printCompatibility = await checkMetadataCompatibility(
            'printSettings',
            (sheet) => sheet.setPrintSettings(printSettings),
            (sheet) => sheet.setPrintSettings(null),
          );
          const viewCompatibility = {};
          for (const [field, setter, value, defaultValue] of [
            ['tabColor', 'setTabColor', '#306090', null],
            ['showGridLines', 'setGridLinesVisible', false, true],
            ['showFormulas', 'setFormulasVisible', true, false],
            ['showZeros', 'setZerosVisible', false, true],
            ['showRowColHeaders', 'setHeadersVisible', false, true],
            ['zoomScale', 'setViewZoom', 135, null],
            ['veryHidden', 'setHidden', 'veryHidden', false],
          ]) {
            viewCompatibility[field] = await checkMetadataCompatibility(
              field,
              (sheet) => sheet[setter](value),
              (sheet) => sheet[setter](defaultValue),
            );
          }
          let namedMigration;
          if (namedCopy) {
            const original = await snapshot(id);
            const source = await next.openWorkbook(id, { database });
            let copy = await next.createWorkbook(
              { sheets: [{ name: 'Destination', rows: 4, columns: 3 }] },
              { database },
            );
            const copyId = copy.id;
            const persistedEngineFormat = async () => {
              const [[key, encoding]] = JSON.parse(await snapshot(copyId)).heads;
              if (encoding[0] !== 0) throw Error('Unexpected head encoding');
              const [recordKey, head] = JSON.parse(
                new TextDecoder().decode(Uint8Array.from(encoding.slice(1))),
              );
              if (recordKey !== key) throw Error('Head key mismatch');
              return head.engineFormatVersion;
            };
            try {
              const audit = await source.verifyMigrationBackup(historicalBinary);
              let interruptedImport;
              if (injectHeadAbort) {
                await copy
                  .getSheets()[0]
                  .range('A1')
                  .setValues([['keep']]);
                const beforeImport = await snapshot();
                const revision = copy.revision;
                const triggered = await armHeadAbort(copy);
                let error;
                try {
                  await copy.importMigrationBackup(source, historicalBinary, {
                    upgradeToNamedRanges: namedUpgrade,
                  });
                } catch (failure) {
                  error = failure.code;
                }
                await copy.close();
                const storesUnchanged = (await snapshot()) === beforeImport;
                copy = await next.openWorkbook(copyId, { database });
                interruptedImport = {
                  triggered: triggered(),
                  error,
                  storesUnchanged,
                  revisionUnchanged: copy.revision === revision,
                  value: (await copy.getSheets()[0].range('A1').getValues())[0][0],
                };
              }
              await copy.importMigrationBackup(source, historicalBinary, {
                upgradeToNamedRanges: namedUpgrade,
              });
              const initialSchema = (await copy.toNativeJSON()).schemaVersion;
              const initialEngineFormat = await persistedEngineFormat();
              const [data, rates] = copy.getSheets();
              const restored = await data.range('A1:C1').getValues();
              const display = await copy.display(data.id, 0, 1);
              const metadataBeforeNaming = await metadata(copy);
              const newHistory = !copy.canUndo && !copy.canRedo;
              await copy.setNamedRanges([
                {
                  id: 'rate',
                  name: 'UnitRate',
                  scopeSheetId: null,
                  target: { sheetId: rates.id, range: rates.range('A1').bounds },
                },
              ]);
              await data.range('C1').setFormulas([['A1+B1+UnitRate']]);
              const schema6 = await copy.toNativeJSON();
              const jsonAudit = await next.verifyJSON(JSON.stringify(schema6));
              const jsonReader = new next.FileReader(schema6);
              let jsonValues;
              try {
                jsonValues = jsonReader.getSheetById(data.id).range('A1:C1').getValues();
              } finally {
                jsonReader.dispose();
              }
              const chunks = [];
              for await (const chunk of copy.streamBinary()) chunks.push(chunk);
              const binary = new Blob(chunks);
              const binaryAudit = await next.verifyBinary(binary);
              const undo = await copy.undo();
              const undone = await data.range('A1:C1').getValues();
              const undoName = await copy.undo();
              const undoneNames = await copy.getNamedRanges();
              const engineFormatAfterUndo = await persistedEngineFormat();
              const redoName = await copy.redo();
              const redo = await copy.redo();
              const redone = await data.range('A1:C1').getValues();
              const oldRejection = {};
              for (const [format, inspect] of [
                ['json', () => old.validateWorkbookFile(schema6)],
                ['binary', () => old.BinaryReader.open(binary)],
              ]) {
                try {
                  await inspect();
                  oldRejection[format] = 'accepted';
                } catch (error) {
                  oldRejection[format] = { code: error.code, message: error.message };
                }
              }
              namedMigration = {
                distinctWorkbook: copyId !== id && copy.id === copyId,
                audit,
                interruptedImport,
                initialSchema,
                initialEngineFormat,
                restored,
                display,
                metadataBeforeNaming,
                newHistory,
                undo,
                undone,
                undoName,
                undoneNames,
                engineFormatAfterUndo,
                redoName,
                redo,
                redone,
                engineFormat: await persistedEngineFormat(),
                schema: schema6.schemaVersion,
                jsonAudit: {
                  identityMatches: jsonAudit.workbookId === copyId,
                  sheets: jsonAudit.sheets,
                  pages: jsonAudit.pages,
                  cells: jsonAudit.cells,
                  values: jsonValues,
                },
                osb: await binary.slice(0, 4).text(),
                binaryAudit: {
                  identityMatches: binaryAudit.workbookId === copyId,
                  sheets: binaryAudit.sheets,
                  pages: binaryAudit.pages,
                  cells: binaryAudit.cells,
                },
                oldRejection,
              };
            } finally {
              await copy.close();
              await source.close();
            }
            const reopenedCopy = await next.openWorkbook(copyId, { database });
            try {
              namedMigration.reopened = await reopenedCopy
                .getSheets()[0]
                .range('A1:C1')
                .getValues();
              const [name] = await reopenedCopy.getNamedRanges();
              namedMigration.reopenedName = {
                name: name.name,
                scope: name.scopeSheetId,
                target: reopenedCopy.sheetData(name.target.sheetId).name,
                range: name.target.range,
              };
              namedMigration.sourceStoresUnchanged = (await snapshot(id)) === original;
            } finally {
              await reopenedCopy.deleteStorage();
              reopenedCopy.dispose();
            }
            namedMigration.databaseRestored = (await snapshot()) === original;
            const rollback = await old.openWorkbook(id, { database });
            try {
              namedMigration.rollback = {
                values: await rollback.getSheets()[0].range('A1:C1').getValues(),
                redo: await rollback.redo(),
                redone: await rollback.getSheets()[0].range('A1:C1').getValues(),
                undo: await rollback.undo(),
                restored: await rollback.getSheets()[0].range('A1:C1').getValues(),
              };
            } finally {
              await rollback.close();
            }
          }
          const before = await snapshot();
          let fault;
          if (injectHeadAbort) {
            const candidate = await next.openWorkbook(id, { database });
            const revision = candidate.revision;
            const triggered = await armHeadAbort(candidate);
            let error;
            try {
              await candidate
                .getSheets()[0]
                .range('A1')
                .setValues([[99]]);
            } catch (failure) {
              error = failure.code;
            }
            const revisionUnchanged = candidate.revision === revision;
            await candidate.close();
            const unchanged = (await snapshot()) === before;
            const historical = await old.openWorkbook(id, { database });
            let values;
            try {
              values = await historical.getSheets()[0].range('A1:C1').getValues();
            } finally {
              await historical.close();
            }
            fault = {
              triggered: triggered(),
              error,
              revisionUnchanged,
              unchanged,
              historicalValues: values,
            };
          }
          let upgrade;
          try {
            const opened = await next.openWorkbook(id, { database });
            try {
              const active = opened.getSheets()[0],
                values = await active.range('A1:C1').getValues(),
                redo = await opened.redo(),
                redone = await active.range('A1:C1').getValues(),
                redoneRates = await opened.getSheets()[1].range('A1:B1').getValues(),
                undo = await opened.undo(),
                restored = await active.range('A1:C1').getValues();
              const cell = await opened.getCell(active.id, 0, 1);
              upgrade = {
                values,
                redo,
                redone,
                redoneRates,
                undo,
                restored,
                style: opened.getStyle(cell?.styleId),
                display: await opened.display(active.id, 0, 1),
              };
            } finally {
              await opened.close();
            }
            const reopened = await next.openWorkbook(id, { database });
            try {
              upgrade.reopened = await reopened.getSheets()[0].range('A1:C1').getValues();
              upgrade.metadata = await metadata(reopened);
            } finally {
              await reopened.close();
            }
          } catch (error) {
            upgrade = {
              error: { code: error.code, message: error.message },
              unchanged: (await snapshot()) === before,
            };
          }
          let oldReopen;
          try {
            const reopened = await old.openWorkbook(id, { database });
            try {
              oldReopen = {
                values: await reopened.getSheets()[0].range('A1:C1').getValues(),
                metadata: await metadata(reopened),
              };
            } finally {
              await reopened.close();
            }
          } catch (error) {
            oldReopen = { error: { code: error.code, message: error.message } };
          }
          indexedDB.deleteDatabase(database);
          return {
            oldValues,
            oldMetadata,
            schemaVersion: file.schemaVersion,
            json,
            imports,
            printCompatibility,
            viewCompatibility,
            namedMigration,
            fault,
            upgrade,
            oldReopen,
          };
        },
        { injectHeadAbort, namedCopy, namedUpgrade },
      );
      report.results.push({ engine, browser: browser.version(), ...result });
      save();
      const expectedMetadata = {
        names: ['Data', 'Rates'],
        rates: [[3, 10]],
        rateFormula: 'Data!A1+3',
        mainFormula: 'A1+B1',
        mergedValue: 'merged',
        unicodeStrings: Array.from({ length: 12 }, () => ['重复文本🙂']),
        repeatedStrings: Array.from({ length: 12 }, () => ['repeat-text']),
        merges: [{ startRow: 1, endRow: 2, startColumn: 1, endColumn: 3 }],
        freeze: { rows: 1, columns: 1 },
        rowSize: 37,
        rowHidden: true,
        columnSize: 143,
      };
      assert.deepEqual(result.oldValues, [[7, 5, 12]], `${engine}: historical values`);
      assert.deepEqual(result.oldMetadata, expectedMetadata, `${engine}: historical metadata`);
      assert.equal(result.schemaVersion, 3, `${engine}: historical schema`);
      assert.deepEqual(
        result.json,
        { values: [[7, 5, 12]], display: [['7', '5.00', '12']] },
        `${engine}: JSON reader`,
      );
      for (const format of ['json', 'binary']) {
        assert.deepEqual(
          result.imports[format],
          {
            rejected: {
              error: 'UNSUPPORTED_VERSION',
              revisionUnchanged: true,
              value: 'keep',
              reopenedRevisionUnchanged: true,
              reopenedValue: 'keep',
              undo: true,
              redo: true,
              afterRedo: 'keep',
            },
            values: [[7, 5, 12]],
            display: '5.00',
            reopened: [[7, 5, 12]],
            metadata: expectedMetadata,
          },
          `${engine}: ${format} import and rollback`,
        );
      }
      const expectedCompatibility = {
        schema: 3,
        osb: 'OSB\u0003',
        rejected: { json: 'INVALID_ARGUMENT', binary: 'INVALID_ARGUMENT' },
        storesUnchanged: true,
        revisionUnchanged: true,
        value: 'before',
        redo: true,
        redone: 'after',
        afterClearing: { json: [[7, 5, 12]], binary: [[7, 5, 12]] },
      };
      assert.deepEqual(
        result.printCompatibility,
        {
          ...expectedCompatibility,
          settings: {
            range: { startRow: 0, startColumn: 0, endRow: 14, endColumn: 3 },
            paper: 'A5',
            orientation: 'landscape',
            scale: 75,
            repeatRows: [0, 1],
            rowBreaks: [7],
          },
        },
        `${engine}: saved print configuration and old-reader rollback`,
      );
      assert.deepEqual(
        result.viewCompatibility,
        Object.fromEntries(
          Object.entries({
            tabColor: '#306090',
            showGridLines: false,
            showFormulas: true,
            showZeros: false,
            showRowColHeaders: false,
            zoomScale: 135,
            veryHidden: true,
          }).map(([field, settings]) => [field, { ...expectedCompatibility, settings }]),
        ),
        `${engine}: saved worksheet views and old-reader rollback`,
      );
      if (namedCopy) {
        const migration = result.namedMigration;
        assert.deepEqual(
          migration,
          {
            distinctWorkbook: true,
            audit: { revision: 15, undoEntries: 13, redoEntries: 1, pageChecks: 19 },
            interruptedImport: injectHeadAbort
              ? {
                  triggered: true,
                  error: 'AbortError',
                  storesUnchanged: true,
                  revisionUnchanged: true,
                  value: 'keep',
                }
              : undefined,
            restored: [[7, 5, 12]],
            initialSchema: namedUpgrade ? 6 : 3,
            initialEngineFormat: namedUpgrade ? 4 : 1,
            display: '5.00',
            metadataBeforeNaming: expectedMetadata,
            newHistory: true,
            undo: true,
            undone: [[7, 5, 12]],
            undoName: true,
            undoneNames: [],
            engineFormatAfterUndo: 4,
            redoName: true,
            redo: true,
            redone: [[7, 5, 15]],
            engineFormat: 4,
            schema: 6,
            jsonAudit: {
              identityMatches: true,
              sheets: 2,
              pages: 2,
              cells: 30,
              values: [[7, 5, 15]],
            },
            osb: 'OSB\u0006',
            binaryAudit: { identityMatches: true, sheets: 2, pages: 2, cells: 30 },
            oldRejection: {
              json: {
                code: 'INVALID_ARGUMENT',
                message: 'Invalid workbook file (schemaVersion 3 required)',
              },
              binary: { code: 'INVALID_ARGUMENT', message: 'Unsupported binary format' },
            },
            reopened: [[7, 5, 15]],
            reopenedName: {
              name: 'UnitRate',
              scope: null,
              target: 'Rates',
              range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
            },
            sourceStoresUnchanged: true,
            databaseRestored: true,
            rollback: {
              values: [[7, 5, 12]],
              redo: true,
              redone: [[8, 5, 13]],
              undo: true,
              restored: [[7, 5, 12]],
            },
          },
          `${engine}: verified named-range copy and source rollback`,
        );
      }
      assert.deepEqual(result.upgrade?.values, [[7, 5, 12]], `${engine}: upgrade values`);
      assert.equal(result.upgrade?.redo, true, `${engine}: redo`);
      assert.deepEqual(result.upgrade?.redone, [[8, 5, 13]], `${engine}: redone values`);
      assert.deepEqual(
        result.upgrade?.redoneRates,
        [[3, 11]],
        `${engine}: redone cross-sheet formula`,
      );
      assert.equal(result.upgrade?.undo, true, `${engine}: undo`);
      assert.deepEqual(result.upgrade?.restored, [[7, 5, 12]], `${engine}: undo values`);
      assert.deepEqual(result.upgrade?.reopened, [[7, 5, 12]], `${engine}: reopened values`);
      assert.deepEqual(result.upgrade?.metadata, expectedMetadata, `${engine}: upgraded metadata`);
      assert.equal(result.upgrade?.style?.bold, true, `${engine}: bold style`);
      assert.equal(result.upgrade?.display, '5.00', `${engine}: formatted value`);
      assert.deepEqual(result.oldReopen?.values, [[7, 5, 12]], `${engine}: historical reopen`);
      assert.deepEqual(
        result.oldReopen?.metadata,
        expectedMetadata,
        `${engine}: historical metadata reopen`,
      );
      if (injectHeadAbort)
        assert.deepEqual(
          result.fault,
          {
            triggered: true,
            error: 'AbortError',
            revisionUnchanged: true,
            unchanged: true,
            historicalValues: [[7, 5, 12]],
          },
          `${engine}: interrupted publication`,
        );
      console.log(`${engine}: ${JSON.stringify(result)}`);
    } finally {
      await browser.close();
    }
  }
  report.finishedAt = new Date().toISOString();
  save();
} catch (error) {
  report.error = String(error);
  if (error.stdout) report.stdout = String(error.stdout).slice(-5000);
  if (error.stderr) report.stderr = String(error.stderr).slice(-5000);
  save();
  throw error;
} finally {
  if (server) await new Promise((done) => server.close(done));
  rmSync(temp, { recursive: true, force: true });
}
