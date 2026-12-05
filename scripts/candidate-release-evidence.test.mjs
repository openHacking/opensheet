import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { it } from 'node:test';
import {
  verifyApiArchiveEvidence,
  verifyBrowserReleaseResult,
  verifyHistoricalReleaseResult,
} from './candidate-release-evidence.mjs';

const version = '0.2.0-dev.0';
const packages = ['formula', 'core', 'renderer', 'plugin-sdk', 'opensheet'].map((folder) => ({
  name: folder === 'opensheet' ? folder : `@opensheetjs/${folder}`,
  file: `${folder}.tgz`,
  version,
  sha256: createHash('sha256').update(folder).digest('hex'),
}));
const results = ['chromium', 'firefox', 'webkit'].map((engine) => ({ engine }));
const finishedAt = '2026-12-05T00:00:00Z';

it('binds API evidence to archive bytes for the same package and version', () => {
  const entry = packages[1];
  const bytes = Buffer.from('candidate archive');
  const api = {
    candidate: {
      [entry.name]: {
        file: entry.file,
        version: entry.version,
        integrity: `sha512-${createHash('sha512').update(bytes).digest('base64')}`,
      },
    },
  };
  assert.doesNotThrow(() => verifyApiArchiveEvidence(api, entry, bytes));
  assert.throws(
    () => verifyApiArchiveEvidence(api, entry, Buffer.from('previous archive')),
    /API report candidate archive differs: @opensheetjs\/core/,
  );
});

it('requires historical evidence for the named candidate and the interrupted upgrade', () => {
  const detail = {
    finishedAt,
    namedCopy: true,
    namedUpgrade: true,
    injectHeadAbort: true,
    candidate: { formulaSha256: packages[0].sha256, coreSha256: packages[1].sha256 },
    results,
  };
  assert.doesNotThrow(() => verifyHistoricalReleaseResult(detail, packages));
  assert.throws(
    () => verifyHistoricalReleaseResult({ ...detail, injectHeadAbort: false }, packages),
    /Historical workbook check missing: injectHeadAbort/,
  );
  assert.throws(
    () =>
      verifyHistoricalReleaseResult(
        { ...detail, candidate: { ...detail.candidate, coreSha256: packages[2].sha256 } },
        packages,
      ),
    /Historical workbook candidate archive differs: core/,
  );
});

it('requires browser evidence to cover all three engines using the candidate archives', () => {
  const detail = {
    finishedAt,
    packages: packages.map(({ name, version, sha256 }) => ({ name, version, sha256 })),
    headlessTypes: 'passed',
    results,
  };
  assert.doesNotThrow(() => verifyBrowserReleaseResult('esbuild', detail, packages));
  assert.throws(() =>
    verifyBrowserReleaseResult('esbuild', { ...detail, results: results.slice(0, 2) }, packages),
  );
  const differentArchive = { ...packages[1], sha256: packages[2].sha256 };
  assert.throws(
    () =>
      verifyBrowserReleaseResult('esbuild', detail, [
        packages[0],
        differentArchive,
        ...packages.slice(2),
      ]),
    /esbuild: consumer archive inventory differs/,
  );
});
