import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  copyFileSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  realpathSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { isAbsolute, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { BinaryReader, createWorkbookFile, encodeFileCells } from '../packages/core/dist/index.js';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const [output, mode, ...extra] = process.argv.slice(2);
if (!output || (mode !== undefined && mode !== '--online') || extra.length)
  throw new Error('Usage: node scripts/node-consumer-acceptance.mjs NEW_REPORT.json [--online]');
const initialOnline = mode === '--online';
const root = resolve('.');
const { packageManager } = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));
const hash = (data) => createHash('sha256').update(data).digest('hex');
const report = {
  startedAt: new Date().toISOString(),
  node: process.version,
  source: sourceFingerprint(),
  scope:
    'Isolated temporary consumer installs locally packed formula and core tarballs, then reinstalls offline with the frozen consumer lock. It exercises pure JSON and OSB6 file utilities with browser globals absent.',
  initialInstall: initialOnline ? 'online' : 'offline',
  packages: [],
};
writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
const consumer = mkdtempSync(join(tmpdir(), 'opensheet-node-consumer-'));
try {
  mkdirSync(join(consumer, 'tarballs'));
  const dependencies = {},
    overrides = {};
  for (const folder of ['formula', 'core']) {
    const directory = join(root, 'packages', folder);
    const manifest = JSON.parse(readFileSync(join(directory, 'package.json'), 'utf8'));
    const archive = join(consumer, 'tarballs', `${folder}.tgz`);
    execFileSync('pnpm', ['pack', '--out', archive], {
      cwd: directory,
      stdio: 'pipe',
    });
    const reference = `file:./tarballs/${folder}.tgz`;
    dependencies[manifest.name] = overrides[manifest.name] = reference;
    report.packages.push({
      name: manifest.name,
      version: manifest.version,
      sha256: hash(readFileSync(archive)),
    });
  }
  writeFileSync(
    join(consumer, 'package.json'),
    JSON.stringify(
      {
        name: 'node-reader-consumer',
        private: true,
        type: 'module',
        packageManager,
        dependencies,
        pnpm: { overrides },
      },
      null,
      2,
    ),
  );
  execFileSync(
    'pnpm',
    [
      'install',
      ...(initialOnline ? [] : ['--offline']),
      '--ignore-scripts',
      '--strict-peer-dependencies',
    ],
    { cwd: consumer, encoding: 'utf8', timeout: 120000 },
  );
  const lock = readFileSync(join(consumer, 'pnpm-lock.yaml'));
  const lockPath = output.replace(/\.json$/, '') + '.consumer-lock.yaml';
  writeFileSync(lockPath, lock, { flag: 'wx' });
  report.lock = { file: lockPath, sha256: hash(lock) };
  rmSync(join(consumer, 'node_modules'), { recursive: true });
  execFileSync(
    'pnpm',
    ['install', '--offline', '--ignore-scripts', '--strict-peer-dependencies', '--frozen-lockfile'],
    { cwd: consumer, encoding: 'utf8', timeout: 120000 },
  );
  assert.deepEqual(readFileSync(join(consumer, 'pnpm-lock.yaml')), lock);
  const example = join(consumer, 'node-file-reader.mjs');
  copyFileSync(join(root, 'examples/node-file-reader.mjs'), example);
  report.exampleSha256 = hash(readFileSync(example));
  const file = createWorkbookFile({
    sheets: [
      { name: 'Data', rows: 3, columns: 3 },
      { name: 'Notes', rows: 3, columns: 3 },
    ],
  });
  file.workbookId = 'wb_node_consumer';
  file.sheets[0].id = 'data';
  file.sheets[1].id = 'notes';
  file.sheets[0].blocks = [
    {
      row: 0,
      column: 0,
      data: encodeFileCells(
        [
          { rowId: 0, columnId: 0, input: { type: 'number', value: 2 } },
          { rowId: 0, columnId: 1, input: { type: 'number', value: 3 } },
          { rowId: 0, columnId: 2, input: { type: 'formula', expression: 'SUM(A1:B1)' } },
        ],
        new Map(),
      ),
    },
  ];
  const fixture = join(consumer, 'book.json');
  writeFileSync(fixture, JSON.stringify(file));
  const read = execFileSync(process.execPath, [example, fixture, 'data', 'A1:C1'], {
    cwd: consumer,
    encoding: 'utf8',
  });
  assert.deepEqual(JSON.parse(read), { sheet: 'Data', range: 'A1:C1', values: [[2, 3, 5]] });
  for (const [name, range, expected] of [
    ['missing', 'A1', /Unknown sheet/],
    ['Data', 'A1:A10001', /at most 10,000 cells/],
  ]) {
    const result = spawnSync(process.execPath, [example, fixture, name, range], {
      cwd: consumer,
      encoding: 'utf8',
    });
    assert.notEqual(result.status, 0);
    assert.match(result.stderr, expected);
  }
  const runtime = JSON.parse(
    execFileSync(
      process.execPath,
      [
        '--input-type=module',
        '-e',
        `
    import { readFileSync } from 'node:fs';
    import { createWorkbook, FileReader } from '@opensheetjs/core';
    const globals = { document: typeof globalThis.document, Worker: typeof globalThis.Worker, indexedDB: typeof globalThis.indexedDB };
    const file = JSON.parse(readFileSync('book.json','utf8'));
    const reader = new FileReader(file);
    const batches = [...reader.getSheetById(file.sheets[0].id).range('A1:C3').batches({maxCells:3})];
    reader.dispose();
    let code;
    try { await createWorkbook(); code = 'unexpected success'; } catch (error) { code = error.code; }
    console.log(JSON.stringify({ globals, code, batches, resolved: import.meta.resolve('@opensheetjs/core') }));
  `,
      ],
      { cwd: consumer, encoding: 'utf8' },
    ),
  );
  assert.deepEqual(runtime.globals, {
    document: 'undefined',
    Worker: 'undefined',
    indexedDB: 'undefined',
  });
  assert.equal(runtime.code, 'WORKER_UNAVAILABLE');
  assert.deepEqual(
    runtime.batches.map((item) => item.values),
    [[[2, 3, 5]], [[null, null, null]], [[null, null, null]]],
  );
  const resolvedPath = realpathSync(fileURLToPath(runtime.resolved));
  const fromConsumer = relative(realpathSync(consumer), resolvedPath);
  assert.ok(fromConsumer && !fromConsumer.startsWith('..') && !isAbsolute(fromConsumer));
  const binaryExample = join(consumer, 'node-binary-backup.mjs');
  copyFileSync(join(root, 'examples/node-binary-backup.mjs'), binaryExample);
  const binary = join(consumer, 'backup.opensheet');
  execFileSync(
    process.execPath,
    [
      '--input-type=module',
      '-e',
      `
      import { readFileSync, writeFileSync, createWriteStream } from 'node:fs';
      import { pipeline } from 'node:stream/promises';
      import { encodeFileCells, streamNamedRangeBinary } from '@opensheetjs/core';
      const file = JSON.parse(readFileSync('book.json', 'utf8'));
      file.sheets[0].blocks[0].data = encodeFileCells([
        { rowId: 0, columnId: 0, input: { type: 'number', value: 2 } },
        { rowId: 0, columnId: 1, input: { type: 'number', value: 3 } },
        { rowId: 0, columnId: 2, input: { type: 'formula', expression: 'SUM(Amounts)*2' } },
      ], new Map());
      file.sheets[1].blocks = [{
        row: 0,
        column: 0,
        data: encodeFileCells([
          { rowId: 0, columnId: 0, input: { type: 'string', value: 'repeat '.repeat(2000) } }
        ], new Map()),
      }];
      const native = {
        ...file, schemaVersion: 6, namedRanges: [{
          id: 'amounts', name: 'Amounts', scopeSheetId: null, target: {
            sheetId: 'data', range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
          },
        }],
        sheets: file.sheets.map(sheet => ({
          ...sheet, validation: [], conditionalFormats: [],
        })),
      };
      writeFileSync('book-v6.json', JSON.stringify(native));
      await pipeline(streamNamedRangeBinary(native), createWriteStream('backup.opensheet'));
      `,
    ],
    { cwd: consumer, timeout: 30_000 },
  );
  const namedRead = execFileSync(process.execPath, [example, 'book-v6.json', 'data', 'A1:C1'], {
    cwd: consumer,
    encoding: 'utf8',
    timeout: 30_000,
  });
  assert.deepEqual(JSON.parse(namedRead), { sheet: 'Data', range: 'A1:C1', values: [[2, 3, 10]] });
  const binaryBytes = readFileSync(binary);
  const directory = await BinaryReader.open(binaryBytes);
  const [first, second] = directory.directory;
  assert.equal(directory.directory.length, 2);
  assert.equal(binaryBytes.readUInt32LE(second.offset + 12), 1, 'second page uses gzip');
  const corrupt = join(consumer, 'corrupt.opensheet');
  const damagedBytes = Buffer.from(binaryBytes);
  damagedBytes[second.offset + 28] ^= 1;
  writeFileSync(corrupt, damagedBytes);
  const runBinary = (...args) =>
    spawnSync(process.execPath, [binaryExample, ...args], {
      cwd: consumer,
      encoding: 'utf8',
      timeout: 30_000,
    });
  const readBinaryResult = (...args) => {
    const result = runBinary(...args);
    assert.equal(result.status, 0, result.stderr || String(result.error));
    return JSON.parse(result.stdout);
  };
  const verified = readBinaryResult(binary);
  assert.deepEqual(verified, { workbookId: file.workbookId, sheets: 2, pages: 2, cells: 4 });
  const firstPage = readBinaryResult(binary, '0');
  assert.deepEqual(firstPage, {
    schemaVersion: 6,
    pages: 2,
    page: {
      index: 0,
      sheet: 'Data',
      blockRow: 0,
      blockColumn: 0,
      decodedBytes: binaryBytes.readUInt32LE(first.offset + 20),
    },
  });
  assert.deepEqual(readBinaryResult(corrupt, '0'), firstPage);
  const secondPage = readBinaryResult(binary, '1');
  assert.equal(secondPage.page.sheet, 'Notes');
  assert.ok(secondPage.page.decodedBytes > 10000);
  for (const [args, expected] of [
    [[corrupt], /Page checksum differs/],
    [[corrupt, '1'], /Invalid page frame/],
    [[binary, '2'], /Unknown page/],
    [[binary, '1.5'], /PAGE_INDEX must be a nonnegative integer/],
  ]) {
    const result = runBinary(...args);
    assert.equal(result.status, 1, result.stderr);
    assert.equal(result.stdout, '');
    assert.match(result.stderr, expected);
  }
  report.results = {
    example: 'passed',
    schema6NamedFormula: 'passed',
    invalidSheet: 'rejected',
    oversizedRange: 'rejected',
    batches: 'passed',
    frozenReinstall: 'passed',
    runtime: { globals: runtime.globals, errorCode: runtime.code },
    binary: {
      exampleSha256: hash(readFileSync(binaryExample)),
      fixtureSha256: hash(binaryBytes),
      verified,
      pages: [firstPage.page, secondPage.page],
      corruptUnrequestedPage: 'first page readable',
      corruptRequestedPage: 'rejected',
      corruptFullBackup: 'rejected',
      unknownPage: 'rejected',
      fractionalPageIndex: 'rejected',
    },
  };
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n');
  console.log(JSON.stringify(report.results));
} catch (error) {
  report.error = String(error);
  if (error?.stdout) report.stdout = String(error.stdout);
  if (error?.stderr) report.stderr = String(error.stderr);
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n');
  throw error;
} finally {
  rmSync(consumer, { recursive: true, force: true });
}
