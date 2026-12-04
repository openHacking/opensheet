import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { arch, platform } from 'node:os';
import { chromium, firefox, webkit } from '@playwright/test';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const [output, ...extra] = process.argv.slice(2);
if (!output || extra.length)
  throw new Error('Usage: node scripts/agent-workflow-acceptance.mjs NEW_REPORT.json');
if (existsSync(output)) throw new Error('Refusing to overwrite an existing report');

const taskTests = {
  'bounded agent edit rejects stale plans and verifies its neighbor': 'two-cell-edit',
  'reviews and commits a bounded multi-command batch atomically': 'atomic-batch',
  'bounded formula repair, stale retry and safe export': 'formula-repair-export',
};
const tests = [
  'tests/e2e/agent-edit-example.spec.ts',
  'tests/e2e/agent-atomic-batch.spec.ts',
  'tests/e2e/agent-formula-workflow.spec.ts',
  'tests/e2e/agent-plan-session.spec.ts',
];
const fixtures = [
  ...tests,
  'tests/e2e/agent-task-metrics.ts',
  'examples/agent-edit.ts',
  'examples/agent-atomic-batch.ts',
  'examples/agent-formula-repair.ts',
  'examples/agent-plan-session.ts',
  'playwright.config.ts',
];
const fields = [
  'axisReads',
  'axisIds',
  'scans',
  'scannedCells',
  'cellReads',
  'inspectedCells',
  'rangeReads',
  'rangePositions',
  'snapshotRequests',
];
const sources = () => ({
  workspace: sourceFingerprint(),
  fixtures: Object.fromEntries(
    fixtures.map((path) => [path, createHash('sha256').update(readFileSync(path)).digest('hex')]),
  ),
});
const report = {
  startedAt: new Date().toISOString(),
  scope:
    'Headless browser Workers on a fresh Vite development server. The measured fixtures use separate workbooks without an attached editor. Setup and history witnesses sit outside measured phases. One sample per task and browser, with no provider calls.',
  environment: { os: platform(), arch: arch(), node: process.version, browsers: {} },
  source: sources(),
  tests: [],
  tasks: [],
  problems: [],
};
const command = ['pnpm', 'exec', 'playwright', 'test', ...tests, '--workers=1', '--reporter=json'];
report.command = command;

function* specs(suites) {
  for (const suite of suites) {
    yield* suite.specs ?? [];
    yield* specs(suite.suites ?? []);
  }
}

function collect(json, browsers) {
  for (const spec of specs(json.suites)) {
    for (const test of spec.tests) {
      const attempt = test.results.at(-1);
      report.tests.push({
        title: spec.title,
        browser: test.projectName,
        status: test.status,
        durationMs: attempt?.duration,
        errors: attempt?.errors,
      });
      const task = taskTests[spec.title];
      if (!task) continue;
      try {
        const attachments = attempt.attachments.filter(
          ({ name }) => name === 'agent-task-evidence',
        );
        if (attachments.length !== 1) throw new Error('Expected one task evidence attachment');
        const evidence = JSON.parse(Buffer.from(attachments[0].body, 'base64').toString('utf8'));
        if (evidence.task !== task || !evidence.samples.length)
          throw new Error('Task evidence does not match its test');
        if (
          !Number.isInteger(evidence.changedCells) ||
          evidence.changedCells < 1 ||
          !Number.isInteger(evidence.checkedWitnesses) ||
          evidence.checkedWitnesses < 1
        )
          throw new Error('Expected changed-cell and witness counts');
        const totals = Object.fromEntries(fields.map((field) => [field, 0]));
        let elapsedMs = 0;
        for (const sample of evidence.samples) {
          for (const field of fields) {
            if (!Number.isInteger(sample[field]) || sample[field] < 0)
              throw new Error(`Invalid sample counter: ${field}`);
            totals[field] += sample[field];
          }
          if (!Number.isFinite(sample.elapsedMs) || sample.elapsedMs < 0)
            throw new Error('Invalid elapsed time');
          elapsedMs += sample.elapsedMs;
        }
        const attempts = evidence.samples.filter(({ phase }) => phase.startsWith('apply-'));
        const applied = attempts.filter(({ outcome }) => outcome === 'returned');
        if (
          applied.length !== 1 ||
          evidence.samples.some(
            (sample) =>
              sample.revisionAfter - sample.revisionBefore !== Number(sample === applied[0]),
          )
        )
          throw new Error(
            'Expected one committed revision and no revisions from rejected attempts',
          );
        report.tasks.push({
          browser: test.projectName,
          ...evidence,
          applyAttempts: attempts.length,
          retries: attempts.length - 1,
          elapsedMs,
          totals,
        });
      } catch (error) {
        report.problems.push(`${test.projectName} ${task}: ${error.message}`);
      }
    }
  }
  for (const browser of Object.keys(browsers))
    for (const id of Object.values(taskTests))
      if (
        report.tasks.filter(({ browser: project, task }) => browser === project && id === task)
          .length !== 1
      )
        report.problems.push(`Missing or duplicate evidence: ${browser} ${id}`);
}

const browsers = { chromium, firefox, webkit };
try {
  for (const [name, launcher] of Object.entries(browsers)) {
    const instance = await launcher.launch();
    try {
      report.environment.browsers[name] = instance.version();
    } finally {
      await instance.close();
    }
  }
  const run = spawnSync(command[0], command.slice(1), {
    encoding: 'utf8',
    env: { ...process.env, CI: '1' },
    timeout: 180_000,
    maxBuffer: 8 * 1024 * 1024,
  });
  report.exitCode = run.status;
  if (run.error) report.problems.push(String(run.error));
  const json = JSON.parse(run.stdout);
  report.stats = json.stats;
  if (
    run.status !== 0 ||
    json.stats.unexpected ||
    json.stats.flaky ||
    json.stats.skipped ||
    json.errors.length
  ) {
    report.problems.push(
      ...json.errors.map(({ message }) => message),
      'Playwright did not pass cleanly',
    );
  }
  collect(json, browsers);
  if (report.problems.length && run.stderr) report.stderr = run.stderr;
} catch (error) {
  report.problems.push(String(error));
}
if (JSON.stringify(sources()) !== JSON.stringify(report.source))
  report.problems.push('Source files changed while collecting evidence');
report.passed = report.problems.length === 0;
report.finishedAt = new Date().toISOString();
writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
console.log(
  JSON.stringify({
    output,
    passed: report.passed,
    tasks: report.tasks.length,
    problems: report.problems,
  }),
);
if (!report.passed) process.exitCode = 1;
