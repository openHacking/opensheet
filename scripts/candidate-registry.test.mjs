import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { observeCandidateVersion, registry } from './candidate-registry.mjs';

const content = Buffer.from('approved archive');
const digest = (buffer, algorithm, encoding) =>
  createHash(algorithm).update(buffer).digest(encoding);
const candidate = {
  name: '@opensheetjs/core',
  version: '0.2.0-dev.0',
  integrity: `sha512-${digest(content, 'sha512', 'base64')}`,
  sha256: digest(content, 'sha256', 'hex'),
  bytes: content.length,
};
const tarball = `${registry}@opensheetjs/core/-/core-0.2.0-dev.0.tgz`;
const metadata = (
  dist = { tarball, integrity: candidate.integrity },
  version = candidate.version,
) => Response.json({ name: candidate.name, version, dist });
const observe = (first, second) => {
  const calls = [];
  const result = observeCandidateVersion(candidate, (url, options) => {
    calls.push(url.href);
    assert.equal(options.redirect, 'error');
    assert.ok(options.signal instanceof AbortSignal);
    if (calls.length === 1) return first;
    assert.ok(second, `Unexpected archive request to ${url}`);
    return second;
  });
  return { calls, result };
};

test('an exact version only matches after its registry archive is read and hashed', async () => {
  const { calls, result } = observe(metadata(), new Response(content));
  assert.deepEqual(await result, {
    registryStatus: 'present-matching',
    registryIntegrity: candidate.integrity,
    registryArchiveSha256: candidate.sha256,
  });
  assert.deepEqual(calls, [`${registry}%40opensheetjs%2Fcore/0.2.0-dev.0`, tarball]);
});

test('absent versions and metadata conflicts skip archive downloads', async () => {
  const absent = observe(new Response('missing', { status: 404 }));
  assert.deepEqual(await absent.result, {
    registryStatus: 'absent',
    registryIntegrity: null,
    registryArchiveSha256: null,
  });
  assert.equal(absent.calls.length, 1);

  const conflict = observe(metadata({ tarball, integrity: 'sha512-other' }));
  assert.deepEqual(await conflict.result, {
    registryStatus: 'present-conflicting',
    registryIntegrity: 'sha512-other',
    registryArchiveSha256: null,
  });
  assert.equal(conflict.calls.length, 1);
});

test('matching metadata cannot conceal altered, truncated or oversized archive bytes', async () => {
  for (const bytes of [Buffer.from('altered archive!'), content.subarray(0, -1)]) {
    const { result } = observe(metadata(), new Response(bytes));
    assert.deepEqual(await result, {
      registryStatus: 'present-conflicting',
      registryIntegrity: candidate.integrity,
      registryArchiveSha256: digest(bytes, 'sha256', 'hex'),
    });
  }
  let cancelled = false;
  const oversize = new ReadableStream({
    start(controller) {
      controller.enqueue(Buffer.alloc(candidate.bytes + 1));
    },
    cancel() {
      cancelled = true;
    },
  });
  const { result } = observe(metadata(), new Response(oversize));
  assert.deepEqual(await result, {
    registryStatus: 'present-conflicting',
    registryIntegrity: candidate.integrity,
    registryArchiveSha256: null,
  });
  assert.equal(cancelled, true);
});

test('unavailable, foreign-origin and partial archives fail verification', async () => {
  await assert.rejects(observe(new Response(null, { status: 503 })).result, /registry HTTP 503/);
  await assert.rejects(observe(metadata(undefined, '0.1.1')).result, /unexpected registry version/);
  const foreign = observe(
    metadata({ tarball: 'https://other.example/archive.tgz', integrity: candidate.integrity }),
  );
  await assert.rejects(foreign.result, /invalid registry archive origin/);
  assert.equal(foreign.calls.length, 1);
  for (const status of [206, 302, 404]) {
    await assert.rejects(
      observe(metadata(), new Response(content, { status })).result,
      new RegExp(`registry archive HTTP ${status}`),
    );
  }
});
