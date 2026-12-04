import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { fetchReviewedArchives } from './reviewed-archives.mjs';

const [review, candidate, output, mode, ...extra] = process.argv.slice(2);
if (!review || !candidate || !output || (mode !== undefined && mode !== '--record') || extra.length)
  throw new Error(
    'Usage: node scripts/verify-reviewed-api.mjs REVIEWED_REPORT.json CANDIDATE_DIR NEW_REPORT.json [--record]',
  );
assert.ok(!existsSync(output), 'Refusing to overwrite an existing API report');
const temporary = mkdtempSync(join(tmpdir(), 'opensheet-reviewed-api-'));
try {
  const baseline = join(temporary, 'baseline');
  fetchReviewedArchives(review, baseline);

  const comparator = fileURLToPath(new URL('./api-surface-diff.mjs', import.meta.url));
  const args = [comparator, baseline, resolve(candidate), resolve(output)];
  if (mode !== '--record') args.push(`--expect=${resolve(review)}`);
  execFileSync(process.execPath, args, { stdio: 'inherit', timeout: 120000 });
} finally {
  rmSync(temporary, { recursive: true, force: true });
}
