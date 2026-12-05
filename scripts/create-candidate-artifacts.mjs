import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { sourceFingerprint, localBuildFingerprint } from './benchmark-fingerprint.mjs';
import {
  readVerifiedEvidence,
  readReleaseEvidence,
  verifyApiArchiveEvidence,
  verifyArchiveEvidence,
} from './candidate-release-evidence.mjs';

const [destinationArg, cleanReportArg, consumerReportArg, mode, ...extra] = process.argv.slice(2);
const releaseEvidence = mode === '--release-evidence';
if (
  !destinationArg ||
  !cleanReportArg ||
  !consumerReportArg ||
  extra.length ||
  (mode !== undefined && !releaseEvidence)
)
  throw new Error(
    'Usage: node scripts/create-candidate-artifacts.mjs NEW_DIRECTORY CLEAN_REPORT CONSUMER_REPORT [--release-evidence]',
  );
const destination = resolve(destinationArg);
const root = process.cwd();
const cleanBytes = readFileSync(cleanReportArg);
const consumerBytes = readFileSync(consumerReportArg);
const clean = JSON.parse(cleanBytes),
  consumer = JSON.parse(consumerBytes);
const version = JSON.parse(readFileSync('package.json', 'utf8')).version;
assert.equal(clean.identical, true, 'Independent-directory build did not pass');
if (clean.commit !== undefined)
  assert.match(clean.commit, /^(?:[0-9a-f]{40}|[0-9a-f]{64})$/, 'Invalid clean-build commit');
assert.equal(consumer.version, version, 'Consumer report version differs');
assert.equal(consumer.consumer?.types, 'passed', 'Consumer type check did not pass');
const directories = readdirSync('packages', { withFileTypes: true })
  .filter((entry) => entry.isDirectory())
  .map((entry) => entry.name)
  .sort();
assert.equal(clean.runs?.length, 2, 'Expected two build runs');
assert.equal(consumer.packages?.length, directories.length, 'Consumer package count differs');
for (const run of clean.runs)
  assert.equal(run.packages?.length, directories.length, 'Build package count differs');
const reports = new Map();
let api;
if (releaseEvidence) {
  assert.ok(
    clean.commit && clean.finishedAt && !clean.error,
    'A finished named clean build is required',
  );
  reports.set('clean.json', cleanBytes);
  reports.set('consumer.json', consumerBytes);
  api = readReleaseEvidence(consumer, (file, report) => {
    const path = report?.path ?? report?.file;
    assert.ok(path, `${file}: missing consumer evidence path`);
    const bytes = readVerifiedEvidence(path, report.sha256);
    reports.set(file, bytes);
    return bytes;
  });
}
const sha256 = (data) => createHash('sha256').update(data).digest('hex');
const manifest = {
  version,
  createdAt: new Date().toISOString(),
  source: sourceFingerprint(),
  build: localBuildFingerprint(),
  evidence: {
    clean: {
      path: releaseEvidence ? 'evidence/clean.json' : cleanReportArg,
      sha256: sha256(cleanBytes),
      ...(clean.commit ? { commit: clean.commit } : {}),
    },
    consumer: {
      path: releaseEvidence ? 'evidence/consumer.json' : consumerReportArg,
      sha256: sha256(consumerBytes),
    },
    ...(releaseEvidence ? { bundled: true } : {}),
  },
  scope: releaseEvidence
    ? 'Unpublished development archives tied to a named commit and bundled same-host build, installed contract, reviewed API, historical upgrade and browser consumer evidence.'
    : 'Unpublished development archives verified against same-host independent-directory builds and installed-consumer results; no signing, registry publication, cross-platform or release approval.',
  packages: [],
};
// mkdir without recursive is intentional: a failure never removes user-owned content.
mkdirSync(destination);
try {
  if (releaseEvidence) {
    const evidenceDir = join(destination, 'evidence');
    mkdirSync(evidenceDir);
    for (const [file, bytes] of reports)
      writeFileSync(join(evidenceDir, file), bytes, { flag: 'wx' });
  }
  for (const folder of directories) {
    const packageManifest = JSON.parse(
      readFileSync(join('packages', folder, 'package.json'), 'utf8'),
    );
    assert.equal(packageManifest.version, version, `${folder}: version mismatch`);
    const file = `${folder}.tgz`,
      output = join(destination, file);
    execFileSync(process.execPath, [join(root, 'scripts/pack-candidate.mjs'), folder, output], {
      cwd: root,
      encoding: 'utf8',
      stdio: 'pipe',
      timeout: 120000,
    });
    const bytes = readFileSync(output),
      hash = sha256(bytes);
    const entry = {
      name: packageManifest.name,
      version,
      file,
      bytes: bytes.length,
      sha256: hash,
    };
    verifyArchiveEvidence(clean, consumer, entry);
    if (api) verifyApiArchiveEvidence(api, entry, bytes);
    manifest.packages.push(entry);
    console.log(`${packageManifest.name}: verified`);
  }
  writeFileSync(join(destination, 'manifest.json'), JSON.stringify(manifest, null, 2) + '\n', {
    flag: 'wx',
  });
  writeFileSync(
    join(destination, 'SHA256SUMS'),
    manifest.packages.map((item) => `${item.sha256}  ${item.file}`).join('\n') + '\n',
    { flag: 'wx' },
  );
} catch (error) {
  rmSync(destination, { recursive: true, force: true });
  throw error;
}
