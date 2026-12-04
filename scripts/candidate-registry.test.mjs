import assert from 'node:assert/strict';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import { test } from 'node:test';
import { observeCandidateVersion, registry } from './candidate-registry.mjs';
import { createRegistrySignatureVerifier } from './candidate-registry-signatures.mjs';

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
  const fetchRegistry = (url, options) => {
    calls.push(url.href);
    assert.equal(options.redirect, 'error');
    assert.ok(options.signal instanceof AbortSignal);
    if (calls.length === 1) return first;
    assert.ok(second, `Unexpected archive request to ${url}`);
    return second;
  };
  const result = observeCandidateVersion(candidate, { fetchRegistry });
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

const signatureFixture = () => {
  const { privateKey, publicKey } = generateKeyPairSync('ec', { namedCurve: 'prime256v1' });
  const key = {
    keyid: 'SHA256:fixture',
    key: publicKey.export({ format: 'der', type: 'spki' }).toString('base64'),
    scheme: 'ecdsa-sha2-nistp256',
    keytype: 'ecdsa-sha2-nistp256',
    expires: null,
  };
  const { name, version, integrity } = candidate;
  const message = Buffer.from(`${name}@${version}:${integrity}`);
  const signature = {
    keyid: key.keyid,
    sig: sign('sha256', message, privateKey).toString('base64'),
  };
  return { key, signature };
};

test('a matching archive includes its verified signature and deduplicates registry key requests', async () => {
  const { key, signature } = signatureFixture();
  let keyRequests = 0;
  const fetchRegistry = (url, options) => {
    assert.equal(options.redirect, 'error');
    if (url.pathname === '/-/npm/v1/keys') {
      keyRequests++;
      return Response.json({ keys: [key] });
    }
    if (url.href === tarball) return new Response(content);
    return metadata({
      tarball,
      integrity: candidate.integrity,
      signatures: [signature, signature],
    });
  };
  const verifySignature = createRegistrySignatureVerifier(fetchRegistry);
  const options = { fetchRegistry, verifySignature };
  const both = await Promise.all([
    observeCandidateVersion(candidate, options),
    observeCandidateVersion(candidate, options),
  ]);
  for (const result of both) {
    assert.equal(result.registryStatus, 'present-matching');
    assert.deepEqual(result.registrySignature, { status: 'verified', keyIds: [key.keyid] });
  }
  assert.equal(keyRequests, 1);
});

test('signatures must bind the expected version and digest to a recognized current key', async () => {
  const { key, signature } = signatureFixture();
  const verifier = createRegistrySignatureVerifier(() => Response.json({ keys: [key] }));
  const rejected = { status: 'unverified', keyIds: [] };
  assert.deepEqual(await verifier({ ...candidate, version: '0.2.0-dev.1' }, [signature]), rejected);
  assert.deepEqual(
    await verifier({ ...candidate, integrity: 'sha512-changed' }, [signature]),
    rejected,
  );
  assert.deepEqual(
    await verifier(candidate, [{ ...signature, keyid: 'SHA256:unknown' }]),
    rejected,
  );
  const expired = createRegistrySignatureVerifier(() =>
    Response.json({ keys: [{ ...key, expires: '2025-01-01T00:00:00.000Z' }] }),
  );
  assert.deepEqual(await expired(candidate, [signature]), rejected);
  assert.deepEqual(await verifier(candidate, []), { status: 'missing', keyIds: [] });
});
