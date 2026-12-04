import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import ts from 'typescript';
import { previewDeclarationInventory } from './preview-contract.mjs';

test('finds preview declarations and re-exports while excluding private members', () => {
  const root = mkdtempSync(join(tmpdir(), 'opensheet-preview-contract-'));
  const writePackage = (name, declarations) => {
    const path = join(root, 'node_modules', name);
    mkdirSync(path, { recursive: true });
    writeFileSync(
      join(path, 'package.json'),
      JSON.stringify({
        name,
        type: 'module',
        exports: { '.': { types: './index.d.ts', import: './index.js' } },
      }),
    );
    writeFileSync(join(path, 'index.d.ts'), declarations);
    return path;
  };
  try {
    const sdk = writePackage(
      'sdk',
      `
/** @experimental Check a plugin. */
export declare function check(): CheckResult;
/** @experimental Diagnostic details. */
export interface CheckResult { passed: boolean; }
export declare class Registry {
  /** @experimental Inspect definitions. */
  definitions(): readonly string[];
  /** @experimental Internal bookkeeping. */
  private pending;
  /** @experimental Subclass experiment. */
  protected plan(): void;
  use(): void;
}
`,
    );
    const host = writePackage(
      'host',
      `
export { check as diagnose, Registry } from 'sdk';
export type { CheckResult as Diagnostic, check as Shape } from 'sdk';
`,
    );
    assert.deepEqual(previewDeclarationInventory(ts, [sdk, host]), [
      { entrypoint: 'host', name: 'Diagnostic', kind: 'type' },
      { entrypoint: 'host', name: 'Registry.definitions', kind: 'member' },
      { entrypoint: 'host', name: 'Shape', kind: 'type' },
      { entrypoint: 'host', name: 'diagnose', kind: 'export' },
      { entrypoint: 'sdk', name: 'CheckResult', kind: 'type' },
      { entrypoint: 'sdk', name: 'Registry.definitions', kind: 'member' },
      { entrypoint: 'sdk', name: 'check', kind: 'export' },
    ]);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
