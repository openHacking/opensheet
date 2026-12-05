import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { closeSync, mkdirSync, openSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { arch, platform, release } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import { chromium, firefox, webkit } from '@playwright/test';
import { localBuildFingerprint, sourceFingerprint } from './benchmark-fingerprint.mjs';

const [output, ...extra] = process.argv.slice(2);
assert(output && !extra.length, 'Usage: node scripts/workload-acceptance.mjs NEW_DIRECTORY');
const directory = resolve(output);
mkdirSync(directory);
const browsers = { chromium, firefox, webkit };
const tasks = { order: 5, budget: 6, 'local-file-review': 3 };
const requiredDownloads = [
  'orders.xlsx',
  'orders.opensheet',
  'orders.opensheet.json',
  'budget.xlsx',
  'budget-named.xlsx',
  'reviewed.xlsx',
];
const testsDirectory = join(directory, 'downloads');
const report = {
  source: {
    commit: execFileSync('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim(),
    trackedChanges: execFileSync('git', ['status', '--porcelain', '-uno'], {
      encoding: 'utf8',
    }).trim(),
    fingerprint: sourceFingerprint(),
  },
  environment: { os: platform(), release: release(), arch: arch(), node: process.version },
  scope: 'Headless workflow tests against a fresh local production build served by Vite preview.',
  build: null,
  browsers: {},
  cases: {},
  downloads: [],
  passed: false,
};

function run(args, stdout, stderr = stdout) {
  const out = openSync(join(directory, stdout), 'wx');
  const err = stderr === stdout ? out : openSync(join(directory, stderr), 'wx');
  try {
    const result = spawnSync('pnpm', args, {
      env: { ...process.env, OPENSHEET_BASE_PATH: '/', CI: '1' },
      stdio: ['ignore', out, err],
      timeout: 240_000,
    });
    if (result.error) throw result.error;
    assert.equal(result.status, 0, `pnpm failed, see ${join(directory, stderr)}`);
  } finally {
    closeSync(out);
    if (err !== out) closeSync(err);
  }
}

function* specs(suites) {
  for (const suite of suites) {
    yield* suite.specs ?? [];
    yield* specs(suite.suites ?? []);
  }
}

try {
  run(['build'], 'build.log');
  report.build = localBuildFingerprint();
  assert(report.build?.files, 'Production build is missing');
  for (const [name, launcher] of Object.entries(browsers)) {
    const browser = await launcher.launch();
    try {
      report.browsers[name] = browser.version();
    } finally {
      await browser.close();
    }
  }
  run(
    [
      'exec',
      'playwright',
      'test',
      '--config=playwright.workloads.config.ts',
      '--reporter=json',
      '--workers=3',
      `--output=${testsDirectory}`,
    ],
    'playwright.json',
    'playwright.log',
  );
  const results = JSON.parse(readFileSync(join(directory, 'playwright.json'), 'utf8'));
  const casesByFile = [...specs(results.suites)];
  assert.equal(results.errors.length, 0);
  const { expected, unexpected, flaky, skipped } = results.stats;
  assert.deepEqual(
    { expected, unexpected, flaky, skipped },
    {
      expected: Object.keys(browsers).length * Object.values(tasks).reduce((a, b) => a + b, 0),
      unexpected: 0,
      flaky: 0,
      skipped: 0,
    },
  );
  for (const project of Object.keys(browsers)) {
    const cases = {};
    for (const [task, count] of Object.entries(tasks)) {
      const matches = casesByFile.filter(
        (spec) =>
          basename(spec.file).startsWith(task) &&
          spec.tests.some((test) => test.projectName === project && test.status === 'expected'),
      );
      assert.equal(matches.length, count, `${project}: ${task} tests`);
      cases[task] = matches.map(({ title }) => title);
    }
    report.cases[project] = cases;
  }
  const paths = readdirSync(testsDirectory, { recursive: true })
    .filter((path) => requiredDownloads.includes(basename(path)))
    .sort();
  for (const browser of Object.keys(browsers))
    for (const name of requiredDownloads)
      assert.equal(
        paths.filter((p) => basename(p) === name && p.split(sep)[0].endsWith(`-${browser}`)).length,
        1,
        `${browser}: ${name}`,
      );
  report.downloads = paths.map((path) => {
    const bytes = readFileSync(join(testsDirectory, path));
    assert(bytes.length, `Empty download: ${path}`);
    return {
      path: path.split(sep).join('/'),
      bytes: bytes.length,
      sha256: createHash('sha256').update(bytes).digest('hex'),
    };
  });
  assert.deepEqual(
    sourceFingerprint(),
    report.source.fingerprint,
    'Source changed during verification',
  );
  assert.deepEqual(localBuildFingerprint(), report.build, 'Build changed during verification');
  report.passed = true;
} catch (error) {
  report.problem = error.message;
  throw error;
} finally {
  writeFileSync(join(directory, 'report.json'), JSON.stringify(report, null, 2) + '\n', {
    flag: 'wx',
  });
}
console.log(`Workload evidence: ${join(directory, 'report.json')}`);
