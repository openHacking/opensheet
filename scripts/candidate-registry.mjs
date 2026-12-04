import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';

export const registry = 'https://registry.npmjs.org/';

export function registryRequest(url, fetchRegistry = fetch) {
  return fetchRegistry(url, { signal: AbortSignal.timeout(30_000), redirect: 'error' });
}

export async function observeCandidateVersion(
  expected,
  { fetchRegistry = fetch, verifySignature } = {},
) {
  const { name, version, integrity, sha256, bytes } = expected;
  const request = (url) => registryRequest(url, fetchRegistry);
  const response = await request(
    new URL(`${encodeURIComponent(name)}/${encodeURIComponent(version)}`, registry),
  );
  const observation = (registryStatus, registryIntegrity = null, registryArchiveSha256 = null) => ({
    registryStatus,
    registryIntegrity,
    registryArchiveSha256,
  });
  if (response.status === 404) {
    await response.body?.cancel();
    return observation('absent');
  }
  assert.equal(response.status, 200, `${name}: registry HTTP ${response.status}`);
  const registered = await response.json();
  assert.equal(registered?.name, name, `${name}: unexpected registry package`);
  assert.equal(registered.version, version, `${name}: unexpected registry version`);

  const registryIntegrity = registered.dist?.integrity ?? null;
  if (registryIntegrity !== integrity) return observation('present-conflicting', registryIntegrity);

  assert.equal(typeof registered.dist.tarball, 'string', `${name}: missing registry archive URL`);
  const archive = new URL(registered.dist.tarball);
  assert.ok(
    archive.origin === new URL(registry).origin && !archive.username && !archive.password,
    `${name}: invalid registry archive origin`,
  );
  const download = await request(archive);
  assert.equal(download.status, 200, `${name}: registry archive HTTP ${download.status}`);
  assert.ok(download.body, `${name}: missing registry archive body`);

  const hash = createHash('sha256');
  let received = 0;
  for await (const chunk of download.body) {
    received += chunk.length;
    if (received > bytes) return observation('present-conflicting', registryIntegrity);
    hash.update(chunk);
  }
  const registryArchiveSha256 = hash.digest('hex');
  const matches = received === bytes && registryArchiveSha256 === sha256;
  const result = observation(
    matches ? 'present-matching' : 'present-conflicting',
    registryIntegrity,
    registryArchiveSha256,
  );
  if (matches && verifySignature)
    result.registrySignature = await verifySignature(expected, registered.dist.signatures);
  return result;
}
