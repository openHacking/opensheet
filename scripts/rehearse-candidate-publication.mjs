import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { observeCandidateVersion, registry } from './candidate-registry.mjs';
import { createRegistrySignatureVerifier } from './candidate-registry-signatures.mjs';

const [directory, output, signatureFlag, ...extra] = process.argv.slice(2);
if (
  !directory ||
  !output ||
  extra.length ||
  (signatureFlag !== undefined && signatureFlag !== '--verify-registry-signatures')
)
  throw new Error(
    'Usage: node scripts/rehearse-candidate-publication.mjs CANDIDATE_DIRECTORY NEW_REPORT.json [--verify-registry-signatures]',
  );
const verifySignature = signatureFlag ? createRegistrySignatureVerifier() : undefined;

const tag = 'next';
const repository = 'git+https://github.com/openHacking/opensheet.git';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const manifestBytes = readFileSync(join(directory, 'manifest.json'));
const manifest = JSON.parse(manifestBytes);
const commit = manifest.evidence?.clean?.commit ?? '';
assert.match(commit, /^[0-9a-f]{40}$/, 'A full named build commit is required');
assert.match(manifest.version, /^\d+\.\d+\.\d+-[0-9A-Za-z.-]+$/, 'Expected a prerelease candidate');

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
    };
  }),
);
const conflict = observations.some(
  ({ registryStatus }) => registryStatus === 'present-conflicting',
);
const signatureFailure = observations.some(
  ({ registrySignature }) => registrySignature && registrySignature.status !== 'verified',
);
writeFileSync(
  output,
  JSON.stringify(
    {
      checkedAt: new Date().toISOString(),
      commit,
      manifestSha256: sha256(manifestBytes),
      npm,
      registry,
      tag,
      packages: observations,
      conflict,
      ...(verifySignature ? { signatureFailure } : {}),
    },
    null,
    2,
  ) + '\n',
  { flag: 'wx' },
);
if (conflict || signatureFailure) process.exitCode = 1;
console.log(`Rehearsed ${observations.length} archives. Registry conflict: ${conflict}.`);
if (verifySignature) {
  const count = observations.filter(
    ({ registrySignature }) => registrySignature?.status === 'verified',
  ).length;
  console.log(
    `Verified registry signatures: ${count}. Registry signature failure: ${signatureFailure}.`,
  );
}
