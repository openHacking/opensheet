import { chromium, firefox, webkit } from '@playwright/test';
import { createHash } from 'node:crypto';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { platform, release, arch } from 'node:os';

const output = process.argv[2];
if (!output) throw new Error('Usage: node scripts/runtime-matrix.mjs NEW_REPORT.json');
const commonTests = [
  'tests/e2e/order-workload.spec.ts',
  'tests/e2e/budget-workload.spec.ts',
  'tests/e2e/local-file-review.spec.ts',
  'tests/e2e/cross-site-workbook.spec.ts',
  'tests/e2e/opaque-sandbox-capabilities.spec.ts',
  'tests/e2e/broadcast-channel-startup.spec.ts',
  'tests/e2e/worker-startup-denial.spec.ts',
  'tests/e2e/worker-csp-startup.spec.ts',
  'tests/e2e/malformed-indexeddb.spec.ts',
  'tests/e2e/malformed-web-locks.spec.ts',
  'tests/e2e/lock-handover.spec.ts',
];
const privateWindows = 'tests/e2e/private-storage.spec.ts';
const siteDataDenial = 'tests/e2e/blocked-site-storage.spec.ts';
const lanes = [
  { name: 'chromium', browser: chromium, extra: [privateWindows] },
  { name: 'firefox', browser: firefox, extra: [privateWindows, siteDataDenial] },
  { name: 'webkit', browser: webkit, extra: [] },
];
const sources = [
  'packages/core/src/workbook.ts',
  'packages/core/src/engine.ts',
  'packages/core/src/storage.ts',
  'packages/core/src/engine.worker.js',
  'packages/core/src/worker-runtime.ts',
  'apps/playground/src/main.ts',
  'apps/playground/src/routing.ts',
  'apps/playground/vite.config.ts',
  'apps/playground/src/scene-references.ts',
  'tests/e2e/scene-reference-fixture.ts',
  'playwright.config.ts',
  'pnpm-lock.yaml',
  'scripts/runtime-matrix.mjs',
  ...commonTests,
  privateWindows,
  siteDataDenial,
];
const sha256 = (path) => createHash('sha256').update(readFileSync(path)).digest('hex');
const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim();
if (existsSync(output)) throw new Error('Refusing to overwrite an existing report');
const before = Object.fromEntries(sources.map((path) => [path, sha256(path)]));
const headBefore = git('rev-parse', 'HEAD');
async function runLane({ name, browser, extra }) {
  const command = [
    'pnpm',
    'exec',
    'playwright',
    'test',
    ...commonTests,
    ...extra,
    `--project=${name}`,
    '--workers=2',
    '--reporter=json',
  ];
  let version;
  try {
    const instance = await browser.launch({ headless: true });
    try {
      version = instance.version();
    } finally {
      await instance.close();
    }
  } catch (error) {
    return { name, command, passed: false, launchError: String(error) };
  }
  const run = spawnSync(command[0], command.slice(1), {
    encoding: 'utf8',
    maxBuffer: 16 * 1024 * 1024,
    env: { ...process.env, CI: '1' },
  });
  let playwright;
  try {
    playwright = JSON.parse(run.stdout);
  } catch {
    playwright = { parseError: 'Playwright did not produce JSON', raw: run.stdout };
  }
  const { stats } = playwright;
  const passed = Boolean(
    run.status === 0 &&
      !run.error &&
      stats?.expected &&
      !stats.unexpected &&
      !stats.skipped &&
      !stats.flaky &&
      !playwright.errors?.length,
  );
  return {
    name,
    version,
    command,
    passed,
    exitCode: run.status,
    signal: run.signal,
    spawnError: run.error?.message ?? null,
    stderr: run.stderr,
    playwright,
  };
}

const started = new Date().toISOString();
const results = [];
for (const lane of lanes) {
  const result = await runLane(lane);
  results.push(result);
  console.log(
    JSON.stringify({
      project: result.name,
      version: result.version,
      passed: result.passed,
      stats: result.playwright?.stats,
      launchError: result.launchError,
    }),
  );
}
const after = Object.fromEntries(
  sources.map((path) => [path, existsSync(path) ? sha256(path) : null]),
);
const consistent =
  JSON.stringify(before) === JSON.stringify(after) && headBefore === git('rev-parse', 'HEAD');
const passed = consistent && results.every((result) => result.passed);
const report = {
  started,
  finished: new Date().toISOString(),
  passed,
  freshServer: true,
  scope:
    'Local headless Playwright: order, budget and file review; startup prerequisites, frames, persistence and lock handover; private windows in Chromium and Firefox and Firefox site-data denial. No native Safari, physical device matrix or future eviction guarantee.',
  environment: { platform: platform(), release: release(), arch: arch(), node: process.version },
  source: { commit: headBefore, sha256: before, sha256After: after, consistent },
  results,
};
writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
console.log(JSON.stringify({ output, passed }));
if (!passed) process.exitCode = 1;
