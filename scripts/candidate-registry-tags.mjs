import assert from 'node:assert/strict';
import { registry, registryRequest } from './candidate-registry.mjs';

export async function observeCandidateTags(name, fetchRegistry = fetch) {
  const response = await registryRequest(
    new URL(`-/package/${encodeURIComponent(name)}/dist-tags`, registry),
    fetchRegistry,
  );
  if (response.status === 404) {
    await response.body?.cancel();
    return { latest: null, next: null };
  }
  assert.equal(response.status, 200, `${name}: registry tags HTTP ${response.status}`);
  const tags = await response.json();
  assert.ok(
    tags && typeof tags === 'object' && !Array.isArray(tags),
    `${name}: invalid registry tags`,
  );
  const selected = { latest: null, next: null };
  for (const tag of Object.keys(selected)) {
    if (!Object.hasOwn(tags, tag)) continue;
    assert.ok(typeof tags[tag] === 'string' && tags[tag].length > 0, `${name}: invalid ${tag} tag`);
    selected[tag] = tags[tag];
  }
  return selected;
}

export function canRecordTagBaseline({ registryStatus, registryTags, version }) {
  return (
    registryStatus === 'absent' && registryTags.latest !== version && registryTags.next !== version
  );
}

export function readTagBaseline(report, candidate, packages) {
  for (const field of ['commit', 'manifestSha256', 'registry', 'tag'])
    assert.equal(
      report[field],
      candidate[field],
      `Tag baseline ${field} differs from the candidate`,
    );
  assert.equal(report.tagCheck?.mode, 'record', 'Expected a pre-release tag baseline');
  assert.ok(
    Array.isArray(report.packages) && report.packages.length === packages.size,
    'Tag baseline package set differs',
  );
  const baseline = new Map();
  for (const entry of report.packages) {
    const { name, version, registryTags } = entry;
    const expected = packages.get(name);
    assert.ok(expected && !baseline.has(name), `Unexpected tag baseline package ${name}`);
    assert.equal(version, expected.version, `${name}: tag baseline version differs`);
    assert.equal(entry.sha256, expected.sha256, `${name}: tag baseline archive differs`);
    for (const tag of ['latest', 'next']) {
      const value = registryTags?.[tag];
      assert.ok(
        value === null || (typeof value === 'string' && value.length > 0),
        `${name}: invalid baseline ${tag} tag`,
      );
    }
    assert.ok(canRecordTagBaseline(entry), `${name}: baseline was not captured before publication`);
    baseline.set(name, registryTags);
  }
  return baseline;
}

export function findTagChanges(baseline, observations, restore) {
  const differences = [];
  for (const { name, version, registryStatus, registryTags } of observations) {
    const previous = baseline.get(name);
    const expected = {
      latest: previous.latest,
      next: !restore && registryStatus === 'present-matching' ? version : previous.next,
    };
    for (const tag of Object.keys(expected)) {
      if (expected[tag] !== registryTags[tag])
        differences.push({ name, tag, expected: expected[tag], observed: registryTags[tag] });
    }
  }
  return differences;
}
