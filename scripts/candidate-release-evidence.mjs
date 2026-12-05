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
  const api = JSON.parse(read('api.json', consumer.api));
  assert.deepEqual(
    Object.keys(api.candidate).sort(),
    consumer.packages.map(({ name }) => name).sort(),
    'API report candidate inventory differs',
  );
  const history = JSON.parse(read('historical.json', consumer.historicalUpgrade));
  verifyHistoricalReleaseResult(history, consumer.packages);
  for (const [name, archive] of [
    ['@opensheetjs/core', history.historical],
    ['@opensheetjs/formula', history.historical?.formula],
  ]) {
    const reviewed = api.previous[name];
    assert.ok(reviewed && archive, `Missing historical API baseline: ${name}`);
    assert.equal(archive.integrity, reviewed.integrity, `Historical API baseline differs: ${name}`);
  }
  read('historical.old-consumer-lock.yaml', history.oldAssets?.lock);
  read('historical.new-consumer-lock.yaml', history.newAssets?.lock);
  for (const kind of Object.keys(browserPackages)) {
    const result = consumer.browserConsumers?.[kind];
    assert.equal(result?.passed, true, `${kind}: browser acceptance did not pass`);
    const detail = JSON.parse(read(`${kind}.json`, result));
    verifyBrowserReleaseResult(kind, detail, consumer.packages);
    read(`${kind}.consumer-lock.yaml`, detail.lock);
  }
  return api;
}

export function verifyApiArchiveEvidence(api, { name, file, version }, bytes) {
  assert.deepEqual(
    api.candidate[name],
    { file, version, integrity: `sha512-${createHash('sha512').update(bytes).digest('base64')}` },
    `API report candidate archive differs: ${name}`,
  );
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

export function verifyArchiveEvidence(clean, consumer, { name, file, version, sha256 }) {
  const folder = file.slice(0, -4);
  const inspected = consumer.packages.find((item) => item.name === name);
  assert.ok(inspected?.identical, `${folder}: consumer archive was not reproducible`);
  assert.equal(inspected.file, file, `${folder}: consumer archive filename differs`);
  assert.equal(inspected.version, version, `${folder}: consumer archive version differs`);
  assert.equal(sha256, inspected.sha256, `${folder}: consumer-verified archive differs`);
  for (const run of clean.runs)
    assert.equal(
      sha256,
      run.packages.find((item) => item.name === folder)?.sha256,
      `${folder}: independent build differs`,
    );
}

const browsers = ['chromium', 'firefox', 'webkit'];
const baseBrowserPackages = ['formula', 'core', 'renderer', 'plugin-sdk', 'opensheet'];
const browserPackages = {
  framework: [...baseBrowserPackages, 'react', 'vue'],
  esbuild: baseBrowserPackages,
  vite: baseBrowserPackages,
  'lazy-xlsx': [...baseBrowserPackages, 'adapter-sheetjs'],
};

export function verifyHistoricalReleaseResult(detail, packages) {
  assert.ok(detail.finishedAt && !detail.error, 'Historical workbook checks did not finish');
  assert.deepEqual(detail.results.map(({ engine }) => engine).sort(), browsers);
  for (const option of ['namedCopy', 'namedUpgrade', 'injectHeadAbort'])
    assert.equal(detail[option], true, `Historical workbook check missing: ${option}`);
  for (const folder of ['core', 'formula']) {
    const archive = packages.find(({ file }) => file === `${folder}.tgz`);
    assert.ok(archive, `Historical workbook check missing candidate archive: ${folder}`);
    assert.equal(
      detail.candidate[`${folder}Sha256`],
      archive.sha256,
      `Historical workbook candidate archive differs: ${folder}`,
    );
  }
}

export function verifyBrowserReleaseResult(kind, detail, packages) {
  const folders = browserPackages[kind];
  assert.ok(detail.finishedAt && !detail.error, `${kind}: consumer did not finish`);
  const expectedPackages = folders.map((folder) => {
    const { name, version, sha256 } = packages.find(({ file }) => file === `${folder}.tgz`);
    return { name, version, sha256 };
  });
  if (kind === 'vite') {
    assert.equal(detail.strictCsp, true);
    assert.equal(detail.lock.frozenReinstall, 'passed');
    assert.deepEqual(
      [...detail.archives].sort((a, b) => a.name.localeCompare(b.name)),
      packages
        .filter(({ file }) => folders.includes(file.replace(/\.tgz$/, '')))
        .map(({ file, sha256 }) => ({ name: file, sha256 }))
        .sort((a, b) => a.name.localeCompare(b.name)),
      'vite: consumer archive inventory differs',
    );
  } else {
    assert.deepEqual(
      detail.packages,
      expectedPackages,
      `${kind}: consumer archive inventory differs`,
    );
  }
  if (kind === 'framework') {
    assert.ok(detail.results.every(({ status }) => status === 'passed'));
    assert.deepEqual(
      detail.results.map(({ engine, framework, mode }) => `${engine}/${framework}/${mode}`).sort(),
      browsers.flatMap((engine) =>
        ['react', 'vue'].flatMap((framework) =>
          ['development', 'hydration', 'production'].map(
            (mode) => `${engine}/${framework}/${mode}`,
          ),
        ),
      ),
    );
  } else if (kind === 'lazy-xlsx') {
    assert.equal(detail.strictCsp, true);
    assert.equal(detail.lazyIsolation.status, 'passed');
    assert.equal(detail.lock.frozenReinstall, 'passed');
    assert.deepEqual(detail.runtime.results.map(({ engine }) => engine).sort(), browsers);
  } else {
    assert.deepEqual(detail.results.map(({ engine }) => engine).sort(), browsers);
    if (kind === 'esbuild') assert.equal(detail.headlessTypes, 'passed');
  }
}
