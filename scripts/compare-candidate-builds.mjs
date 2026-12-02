import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';

const [firstPath, secondPath, output, ...extra] = process.argv.slice(2);
if (!firstPath || !secondPath || !output || extra.length)
  throw new Error(
    'Usage: node scripts/compare-candidate-builds.mjs FIRST_BUILD.json SECOND_BUILD.json NEW_COMPARISON.json',
  );

function inspect(path) {
  const bytes = readFileSync(path);
  const report = JSON.parse(bytes);
  assert.match(
    report.commit ?? '',
    /^(?:[0-9a-f]{40}|[0-9a-f]{64})$/,
    `${path}: commit is required`,
  );
  assert.ok(
    report.platform && report.arch && report.node && report.pnpm,
    `${path}: missing toolchain`,
  );
  assert.equal(report.identical, true, `${path}: clean builds did not pass`);
  assert.equal(report.runs?.length, 2, `${path}: expected two clean builds`);
  const [first, second] = report.runs;
  assert.match(first.source?.sha256 ?? '', /^[0-9a-f]{64}$/, `${path}: missing source digest`);
  assert.ok(
    Number.isSafeInteger(first.source.files) && first.source.files > 0,
    `${path}: missing source files`,
  );
  assert.deepEqual(first.source, second.source, `${path}: source inputs differ between runs`);
  assert.deepEqual(first.packages, second.packages, `${path}: packages differ between runs`);
  assert.ok(
    Array.isArray(first.packages) && first.packages.length > 0,
    `${path}: missing packages`,
  );
  const packages = new Map();
  for (const { name, sha256 } of first.packages) {
    assert.ok(
      typeof name === 'string' && name.length > 0 && !packages.has(name),
      `${path}: invalid or repeated package`,
    );
    assert.match(sha256 ?? '', /^[0-9a-f]{64}$/, `${path}: missing digest for ${name}`);
    packages.set(name, sha256);
  }
  return {
    path,
    reportSha256: createHash('sha256').update(bytes).digest('hex'),
    commit: report.commit,
    platform: report.platform,
    arch: report.arch,
    node: report.node,
    pnpm: report.pnpm,
    source: first.source,
    packages,
  };
}

const first = inspect(firstPath),
  second = inspect(secondPath);
assert.equal(first.commit, second.commit, 'Builds use different commits');
assert.equal(first.node, second.node, 'Builds use different Node versions');
assert.equal(first.pnpm, second.pnpm, 'Builds use different pnpm versions');
assert.notEqual(
  `${first.platform}/${first.arch}`,
  `${second.platform}/${second.arch}`,
  'Builds use the same platform and architecture',
);

const names = [...new Set([...first.packages.keys(), ...second.packages.keys()])].sort();
const packages = names.map((name) => {
  const left = first.packages.get(name) ?? null;
  const right = second.packages.get(name) ?? null;
  return { name, firstSha256: left, secondSha256: right, identical: left === right };
});
const sourcesMatch =
  first.source.files === second.source.files && first.source.sha256 === second.source.sha256;
const report = {
  commit: first.commit,
  node: first.node,
  pnpm: first.pnpm,
  builds: [first, second].map(({ path, reportSha256, platform, arch, source }) => ({
    path,
    reportSha256,
    platform,
    arch,
    source,
  })),
  sourcesMatch,
  packages,
  identical: sourcesMatch && packages.every((item) => item.identical),
};
writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
if (!report.identical) {
  console.error('Builds differ. See the comparison report for source and package hashes.');
  process.exitCode = 1;
} else console.log(`Source inputs and all ${packages.length} package archives match.`);
