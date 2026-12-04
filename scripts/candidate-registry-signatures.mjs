import assert from 'node:assert/strict';
import { createPublicKey, verify } from 'node:crypto';
import { registry, registryRequest } from './candidate-registry.mjs';

async function readSigningKeys(fetchRegistry) {
  const response = await registryRequest(new URL('-/npm/v1/keys', registry), fetchRegistry);
  assert.equal(response.status, 200, `Registry signing keys HTTP ${response.status}`);
  const { keys } = await response.json();
  assert.ok(Array.isArray(keys), 'Invalid registry signing key list');
  const available = new Map();
  for (const { keyid, key, keytype, scheme, expires } of keys) {
    if (keytype !== 'ecdsa-sha2-nistp256' || scheme !== 'ecdsa-sha2-nistp256') continue;
    assert.ok(
      typeof keyid === 'string' && !available.has(keyid),
      'Invalid or duplicate registry signing key ID',
    );
    const expiry = expires === null ? Infinity : Date.parse(expires);
    assert.ok(!Number.isNaN(expiry), 'Invalid registry signing key expiry');
    const publicKey = createPublicKey({
      key: Buffer.from(key, 'base64'),
      format: 'der',
      type: 'spki',
    });
    assert.equal(
      publicKey.asymmetricKeyDetails?.namedCurve,
      'prime256v1',
      'Invalid registry signing key curve',
    );
    available.set(keyid, { publicKey, expiry });
  }
  return available;
}

export function createRegistrySignatureVerifier(fetchRegistry = fetch) {
  let pendingKeys;
  return async ({ name, version, integrity }, signatures) => {
    if (signatures === undefined || (Array.isArray(signatures) && signatures.length === 0))
      return { status: 'missing', keyIds: [] };
    if (!Array.isArray(signatures)) return { status: 'unverified', keyIds: [] };

    const keys = await (pendingKeys ??= readSigningKeys(fetchRegistry));
    const message = Buffer.from(`${name}@${version}:${integrity}`);
    const verified = new Set();
    for (const signature of signatures) {
      if (typeof signature?.sig !== 'string') continue;
      const entry = keys.get(signature.keyid);
      if (!entry || entry.expiry <= Date.now()) continue;
      if (verify('sha256', message, entry.publicKey, Buffer.from(signature.sig, 'base64')))
        verified.add(signature.keyid);
    }
    return { status: verified.size ? 'verified' : 'unverified', keyIds: [...verified].sort() };
  };
}
