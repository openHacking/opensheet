import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export function fetchReviewedArchives(review, destination, names) {
  const { previous } = JSON.parse(readFileSync(review, 'utf8'));
  const selected = names ?? Object.keys(previous);
  assert.ok(selected.length, 'No published archives in the reviewed report');
  const download = mkdtempSync(join(tmpdir(), 'opensheet-reviewed-download-'));
  try {
    mkdirSync(destination);
    return Object.fromEntries(
      selected.map((name) => {
        assert.ok(Object.hasOwn(previous, name), `${name}: missing reviewed archive`);
        const { file, version, integrity } = previous[name];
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
            { cwd: download, encoding: 'utf8', stdio: 'pipe', timeout: 60000 },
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
        writeFileSync(join(destination, file), bytes, { flag: 'wx' });
        return [name, { file, version, integrity }];
      }),
    );
  } finally {
    rmSync(download, { recursive: true, force: true });
  }
}
