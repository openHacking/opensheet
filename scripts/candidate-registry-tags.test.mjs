import assert from 'node:assert/strict';
import { test } from 'node:test';
import { registry } from './candidate-registry.mjs';
import {
  canRecordTagBaseline,
  findTagChanges,
  observeCandidateTags,
  readTagBaseline,
} from './candidate-registry-tags.mjs';

const identity = { commit: 'source', manifestSha256: 'manifest', registry, tag: 'next' };
const version = '0.2.0-dev.0';
const core = { name: '@opensheetjs/core', version, sha256: 'core-hash' };
const editor = { name: 'opensheet', version, sha256: 'editor-hash' };
const plan = new Map([core, editor].map((entry) => [entry.name, entry]));
const beforeCore = { latest: '0.1.1', next: null };
const beforeEditor = { latest: '0.1.1', next: '0.1.2-rc.0' };
const report = {
  ...identity,
  tagCheck: { mode: 'record' },
  packages: [
    { ...core, registryStatus: 'absent', registryTags: beforeCore },
    { ...editor, registryStatus: 'absent', registryTags: beforeEditor },
  ],
};

test('read public npm tags for the exact package, preserving tag absence', async () => {
  const name = core.name;
  const seen = [];
  const result = await observeCandidateTags(name, (url, options) => {
    seen.push(url.href);
    assert.equal(options.redirect, 'error');
    return Response.json({ latest: '0.1.1', beta: '0.1.2' });
  });
  assert.deepEqual(seen, [`${registry}-/package/%40opensheetjs%2Fcore/dist-tags`]);
  assert.deepEqual(result, beforeCore);
  assert.deepEqual(await observeCandidateTags(name, () => new Response(null, { status: 404 })), {
    latest: null,
    next: null,
  });
  await assert.rejects(
    observeCandidateTags(name, () => Response.json({ latest: null })),
    /invalid latest tag/,
  );
  await assert.rejects(
    observeCandidateTags(name, () => new Response(null, { status: 503 })),
    /registry tags HTTP 503/,
  );
});

test('baselines are bound to the candidate and must precede publication of its versions', () => {
  assert.deepEqual(
    readTagBaseline(report, identity, plan),
    new Map([
      [core.name, beforeCore],
      [editor.name, beforeEditor],
    ]),
  );
  assert.throws(
    () => readTagBaseline({ ...report, manifestSha256: 'other' }, identity, plan),
    /manifestSha256 differs/,
  );
  assert.throws(
    () => readTagBaseline({ ...report, tagCheck: { mode: 'release' } }, identity, plan),
    /pre-release tag baseline/,
  );
  assert.throws(
    () =>
      readTagBaseline(
        { ...report, packages: [report.packages[0], report.packages[0]] },
        identity,
        plan,
      ),
    /Unexpected tag baseline package/,
  );
  assert.throws(
    () =>
      readTagBaseline(
        { ...report, packages: [{ ...report.packages[0], sha256: 'other' }, report.packages[1]] },
        identity,
        plan,
      ),
    /archive differs/,
  );
  assert.equal(
    canRecordTagBaseline({ ...report.packages[0], registryStatus: 'present-matching' }),
    false,
  );
  assert.equal(
    canRecordTagBaseline({ ...report.packages[0], registryTags: { ...beforeCore, next: version } }),
    false,
  );
});

test('a partial release advances only the matching packages and never moves latest', () => {
  const baseline = readTagBaseline(report, identity, plan);
  const publishedCore = {
    ...report.packages[0],
    registryStatus: 'present-matching',
    registryTags: { ...beforeCore, next: version },
  };
  const waitingEditor = report.packages[1];
  assert.deepEqual(findTagChanges(baseline, [publishedCore, waitingEditor], false), []);
  const movedLatest = { ...publishedCore, registryTags: { latest: version, next: version } };
  const movedNext = { ...waitingEditor, registryTags: { ...beforeEditor, next: '0.3.0-dev.0' } };
  assert.deepEqual(findTagChanges(baseline, [movedLatest, movedNext], false), [
    { name: core.name, tag: 'latest', expected: '0.1.1', observed: version },
    { name: editor.name, tag: 'next', expected: '0.1.2-rc.0', observed: '0.3.0-dev.0' },
  ]);
  assert.deepEqual(findTagChanges(baseline, [publishedCore, waitingEditor], true), [
    { name: core.name, tag: 'next', expected: null, observed: version },
  ]);
  assert.deepEqual(
    findTagChanges(baseline, [{ ...publishedCore, registryTags: beforeCore }, waitingEditor], true),
    [],
  );
});
