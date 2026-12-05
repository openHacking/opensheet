import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { parseArgs } from 'node:util';
import { observeCandidateVersion, registry } from './candidate-registry.mjs';
import { createRegistrySignatureVerifier } from './candidate-registry-signatures.mjs';
import {
  readVerifiedEvidence,
  readReleaseEvidence,
  verifyApiArchiveEvidence,
  verifyArchiveEvidence,
} from './candidate-release-evidence.mjs';
import {
  canRecordTagBaseline,
  findTagChanges,
  observeCandidateTags,
  readTagBaseline,
} from './candidate-registry-tags.mjs';

const { positionals, values } = parseArgs({
  allowPositionals: true,
  options: {
    'verify-registry-signatures': { type: 'boolean' },
    'record-tags': { type: 'boolean' },
    'check-tags': { type: 'string' },
    'check-restored-tags': { type: 'string' },
  },
});
const [directory, output] = positionals;
const tagModes = ['record-tags', 'check-tags', 'check-restored-tags'].filter(
  (mode) => values[mode] !== undefined,
);
if (
  positionals.length !== 2 ||
  !directory ||
  !output ||
  tagModes.length > 1 ||
  tagModes.some((mode) => values[mode] === '')
)
  throw new Error(
    'Usage: node scripts/rehearse-candidate-publication.mjs CANDIDATE_DIRECTORY NEW_REPORT.json [--verify-registry-signatures] [--record-tags | --check-tags=BASELINE | --check-restored-tags=BASELINE]',
  );
const verifySignature = values['verify-registry-signatures']
  ? createRegistrySignatureVerifier()
  : undefined;
const [tagMode] = tagModes;

const tag = 'next';
const repository = 'git+https://github.com/openHacking/opensheet.git';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const manifestBytes = readFileSync(join(directory, 'manifest.json'));
const manifest = JSON.parse(manifestBytes);
const commit = manifest.evidence?.clean?.commit ?? '';
const identity = { commit, manifestSha256: sha256(manifestBytes), registry, tag };
assert.match(commit, /^[0-9a-f]{40}$/, 'A full named build commit is required');
assert.match(manifest.version, /^\d+\.\d+\.\d+-[0-9A-Za-z.-]+$/, 'Expected a prerelease candidate');
let api;
if (manifest.evidence.bundled === true) {
  const evidenceDir = join(directory, 'evidence');
  const clean = JSON.parse(
    readVerifiedEvidence(join(evidenceDir, 'clean.json'), manifest.evidence.clean.sha256),
  );
  assert.equal(clean.commit, commit, 'Bundled clean build targets a different commit');
  assert.equal(clean.identical, true, 'Independent-directory build did not pass');
  assert.equal(clean.runs?.length, 2, 'Expected two build runs');
  const consumer = JSON.parse(
    readVerifiedEvidence(join(evidenceDir, 'consumer.json'), manifest.evidence.consumer.sha256),
  );
  assert.equal(consumer.version, manifest.version, 'Consumer report version differs');
  assert.equal(consumer.consumer?.types, 'passed', 'Consumer type check did not pass');
  api = readReleaseEvidence(consumer, (file, report) =>
    readVerifiedEvidence(join(evidenceDir, file), report?.sha256),
  );
  for (const entry of manifest.packages) verifyArchiveEvidence(clean, consumer, entry);
}

const folders = execFileSync('git', ['ls-tree', '-d', '--name-only', `${commit}:packages`], {
  encoding: 'utf8',
})
  .trim()
  .split('\n');
assert.deepEqual(
  manifest.packages.map(({ file }) => file).sort(),
  folders.map((folder) => `${folder}.tgz`).sort(),
  'Archive set differs from the named commit',
);
const checksums = manifest.packages.map(({ file, sha256 }) => `${sha256}  ${file}\n`).join('');
assert.equal(readFileSync(join(directory, 'SHA256SUMS'), 'utf8'), checksums);

const packages = new Map();
for (const entry of manifest.packages) {
  const path = resolve(directory, entry.file);
  const bytes = readFileSync(path);
  assert.equal(bytes.length, entry.bytes, `${entry.file}: size mismatch`);
  assert.equal(sha256(bytes), entry.sha256, `${entry.file}: SHA-256 mismatch`);
  if (api) verifyApiArchiveEvidence(api, entry, bytes);
  const packed = JSON.parse(
    execFileSync('tar', ['-xOf', path, 'package/package.json'], { encoding: 'utf8' }),
  );
  const folder = entry.file.slice(0, -4);
  const source = JSON.parse(
    execFileSync('git', ['show', `${commit}:packages/${folder}/package.json`], {
      encoding: 'utf8',
    }),
  );
  assert.equal(packed.name, source.name);
  assert.equal(packed.name, entry.name);
  assert.equal(packed.version, source.version);
  assert.equal(packed.version, entry.version);
  assert.equal(packed.version, manifest.version);
  assert.equal(packed.repository?.url, repository);
  assert.equal(packed.repository?.directory, `packages/${folder}`);
  assert.ok(!packed.private && !packages.has(packed.name), `${packed.name}: invalid candidate`);
  const dependencies = new Set();
  for (const field of [
    'dependencies',
    'optionalDependencies',
    'peerDependencies',
    'devDependencies',
  ]) {
    for (const [name, spec] of Object.entries(packed[field] ?? {})) {
      assert.ok(!spec.startsWith('workspace:'), `${packed.name}: unresolved dependency ${name}`);
      if (
        field === 'devDependencies' ||
        (name !== 'opensheet' && !name.startsWith('@opensheetjs/'))
      )
        continue;
      assert.equal(spec, manifest.version, `${packed.name}: mismatched version for ${name}`);
      dependencies.add(name);
    }
  }
  const integrity = `sha512-${createHash('sha512').update(bytes).digest('base64')}`;
  packages.set(packed.name, { ...entry, path, dependencies: [...dependencies].sort(), integrity });
}

const plan = new Map();
const visiting = new Set();
function schedule(name) {
  if (plan.has(name)) return;
  assert.ok(!visiting.has(name), `${name}: release dependency cycle`);
  const entry = packages.get(name);
  assert.ok(entry, `${name}: missing release dependency`);
  visiting.add(name);
  for (const dependency of entry.dependencies) schedule(dependency);
  visiting.delete(name);
  plan.set(name, entry);
}
for (const name of [...packages.keys()].sort()) schedule(name);

const baselinePath = values['check-tags'] ?? values['check-restored-tags'];
const baselineBytes = baselinePath && readFileSync(baselinePath);
const baseline = baselineBytes && readTagBaseline(JSON.parse(baselineBytes), identity, plan);
const npm = execFileSync('npm', ['--version'], { encoding: 'utf8' }).trim();
const observations = await Promise.all(
  [...plan.values()].map(async (entry) => {
    const { path, name, version, file, sha256, integrity, dependencies } = entry;
    const dryRun = JSON.parse(
      execFileSync(
        'npm',
        [
          'publish',
          path,
          '--dry-run',
          '--offline',
          '--ignore-scripts',
          '--json',
          '--access=public',
          `--tag=${tag}`,
          `--registry=${registry}`,
        ],
        { encoding: 'utf8', timeout: 30_000 },
      ),
    );
    assert.equal(dryRun.name, name);
    assert.equal(dryRun.version, version);
    assert.equal(dryRun.integrity, integrity);
    return {
      name,
      version,
      file,
      sha256,
      integrity,
      dependencies,
      ...(await observeCandidateVersion(entry, { verifySignature })),
      ...(tagMode ? { registryTags: await observeCandidateTags(name) } : {}),
    };
  }),
);
const conflict = observations.some(
  ({ registryStatus }) => registryStatus === 'present-conflicting',
);
const signatureFailure = observations.some(
  ({ registrySignature }) => registrySignature && registrySignature.status !== 'verified',
);
const tagCheck =
  tagMode === 'record-tags'
    ? {
        mode: 'record',
        conflicts: observations
          .filter((entry) => !canRecordTagBaseline(entry))
          .map(({ name }) => ({ name, reason: 'candidate-version-already-visible' })),
      }
    : baseline
      ? {
          mode: tagMode === 'check-tags' ? 'release' : 'restored',
          baselineSha256: sha256(baselineBytes),
          conflicts: findTagChanges(baseline, observations, tagMode === 'check-restored-tags'),
        }
      : undefined;
writeFileSync(
  output,
  JSON.stringify(
    {
      checkedAt: new Date().toISOString(),
      ...identity,
      npm,
      packages: observations,
      conflict,
      ...(verifySignature ? { signatureFailure } : {}),
      ...(tagCheck ? { tagCheck } : {}),
    },
    null,
    2,
  ) + '\n',
  { flag: 'wx' },
);
if (conflict || signatureFailure || tagCheck?.conflicts.length) process.exitCode = 1;
console.log(`Rehearsed ${observations.length} archives. Registry conflict: ${conflict}.`);
if (verifySignature) {
  const count = observations.filter(
    ({ registrySignature }) => registrySignature?.status === 'verified',
  ).length;
  console.log(
    `Verified registry signatures: ${count}. Registry signature failure: ${signatureFailure}.`,
  );
}
if (tagCheck)
  console.log(`Registry tag mode: ${tagCheck.mode}. Conflicts: ${tagCheck.conflicts.length}.`);
