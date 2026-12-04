import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

export function documentedErrorCodes() {
  const reference = readFileSync(new URL('../docs/errors.md', import.meta.url), 'utf8');
  const codes = [...reference.matchAll(/^\| `([A-Za-z][\w]*)` \| [^|\n]+\|$/gm)].map(
    ([, code]) => code,
  );
  assert.ok(codes.length && new Set(codes).size === codes.length, 'Invalid error code reference');
  return codes;
}
