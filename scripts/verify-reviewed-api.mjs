import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const [review, candidate, output, mode, ...extra] = process.argv.slice(2);
if (!review || !candidate || !output || (mode !== undefined && mode !== '--record') || extra.length)
  throw new Error(
    'Usage: node scripts/verify-reviewed-api.mjs REVIEWED_REPORT.json CANDIDATE_DIR NEW_REPORT.json [--record]',
  );
assert.ok(!existsSync(output), 'Refusing to overwrite an existing API report');
const { previous } = JSON.parse(readFileSync(review, 'utf8'));
const entries = Object.entries(previous);
assert.ok(entries.length, 'No published archives in the reviewed report');
const temporary = mkdtempSync(join(tmpdir(), 'opensheet-reviewed-api-'));
try {
  const download = join(temporary, 'downloads');
  const baseline = join(temporary, 'baseline');
  mkdirSync(download);
  mkdirSync(baseline);
  for (const [name, { file, version, integrity }] of entries) {
    assert.match(name, /^(?:opensheet|@opensheetjs\/[a-z][a-z0-9-]*)$/);
    assert.match(version, /^\d+\.\d+\.\d+(?:-[a-z0-9.-]+)?$/i);
    assert.match(file, /^[a-z][a-z0-9-]*\.tgz$/);
    assert.match(integrity, /^sha512-[A-Za-z0-9+/]{86}==$/);
    const packages = JSON.parse(
      execFileSync(
        'npm',
        [
          'pack',
          `${name}@${version}`,
          '--ignore-scripts',
          '--json',
          '--prefer-offline',
          '--registry=https://registry.npmjs.org/',
          '--pack-destination',
          download,
        ],
        { cwd: temporary, encoding: 'utf8', stdio: 'pipe', timeout: 60000 },
      ),
    );
    assert.equal(packages.length, 1, `${name}: expected one published archive`);
    const [packed] = packages;
    assert.equal(packed.name, name);
    assert.equal(packed.version, version);
    assert.match(packed.filename, /^[a-zA-Z0-9_.-]+\.tgz$/);
    const bytes = readFileSync(join(download, packed.filename));
    const digest = createHash('sha512').update(bytes).digest('base64');
    assert.equal(
      `sha512-${digest}`,
      integrity,
      `${name}: published archive differs from the reviewed digest`,
    );
    writeFileSync(join(baseline, file), bytes, { flag: 'wx' });
  }

  const comparator = fileURLToPath(new URL('./api-surface-diff.mjs', import.meta.url));
  const args = [comparator, baseline, resolve(candidate), resolve(output)];
  if (mode !== '--record') args.push(`--expect=${resolve(review)}`);
  execFileSync(process.execPath, args, { stdio: 'inherit', timeout: 120000 });
} finally {
  rmSync(temporary, { recursive: true, force: true });
}
