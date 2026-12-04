import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';

export function readReleaseEvidence(consumer, read) {
  assert.ok(consumer.finishedAt && !consumer.error, 'Consumer acceptance did not finish');
  assert.match(
    consumer.contract?.manifestSha256 ?? '',
    /^[0-9a-f]{64}$/,
    'Missing installed contract',
  );
  assert.equal(consumer.api?.matched, true, 'Reviewed API acceptance did not pass');
  assert.equal(
    consumer.historicalUpgrade?.passed,
    true,
    'Historical upgrade acceptance did not pass',
  );
  read('consumer-lock.yaml', consumer.lock);
  read('api.json', consumer.api);
  const history = JSON.parse(read('historical.json', consumer.historicalUpgrade));
  read('historical.old-consumer-lock.yaml', history.oldAssets?.lock);
  read('historical.new-consumer-lock.yaml', history.newAssets?.lock);
  for (const kind of ['framework', 'esbuild', 'vite', 'lazy-xlsx']) {
    const result = consumer.browserConsumers?.[kind];
    assert.equal(result?.passed, true, `${kind}: browser acceptance did not pass`);
    const detail = JSON.parse(read(`${kind}.json`, result));
    read(`${kind}.consumer-lock.yaml`, detail.lock);
  }
}

export function readVerifiedEvidence(path, sha256) {
  assert.match(sha256 ?? '', /^[0-9a-f]{64}$/, `${path}: missing evidence digest`);
  const bytes = readFileSync(path);
  assert.equal(
    createHash('sha256').update(bytes).digest('hex'),
    sha256,
    `${path}: evidence digest mismatch`,
  );
  return bytes;
}

export function verifyArchiveEvidence(clean, consumer, { name, file, sha256 }) {
  const folder = file.slice(0, -4);
  const inspected = consumer.packages.find((item) => item.name === name);
  assert.ok(inspected?.identical, `${folder}: consumer archive was not reproducible`);
  assert.equal(sha256, inspected.sha256, `${folder}: consumer-verified archive differs`);
  for (const run of clean.runs)
    assert.equal(
      sha256,
      run.packages.find((item) => item.name === folder)?.sha256,
      `${folder}: independent build differs`,
    );
}
