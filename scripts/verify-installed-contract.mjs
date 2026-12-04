import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as core from '@opensheetjs/core';
import { contractJSON, contractSchemas } from './contract-schemas.mjs';
import { previewDeclarationInventory } from './preview-contract.mjs';

const [contractRoot, typescript, packageNames] = process.argv.slice(2);
assert.ok(
  contractRoot && typescript && packageNames,
  'Pass the contract directory, TypeScript path and package names',
);
const coreEntry = import.meta.resolve('@opensheetjs/core');
const { z } = createRequire(coreEntry)('zod');
const installedCore = JSON.parse(readFileSync(new URL('../package.json', coreEntry), 'utf8'));
const manifestBytes = readFileSync(join(contractRoot, 'api-manifest.json'));
const manifest = JSON.parse(manifestBytes);
const schemas = contractSchemas(core, z);
assert.equal(
  manifest.version,
  installedCore.version,
  'API manifest version differs from installed core',
);
assert.deepEqual(manifest.schemas, Object.keys(schemas), 'API manifest schema inventory differs');
const schemaVersions = Object.entries(schemas)
  .filter(([file]) => file !== 'schemas/commands.schema.json')
  .map(([, schema]) => schema.properties.schemaVersion.const);
assert.equal(manifest.schemaVersion, schemaVersions[0], 'API manifest base JSON schema differs');
assert.deepEqual(
  manifest.nativeJSONSchemaVersions,
  schemaVersions,
  'API manifest native JSON schemas differ',
);
assert.deepEqual(
  manifest.readableJSONSchemaVersions,
  schemaVersions,
  'API manifest readable JSON schemas differ',
);
assert.deepEqual(
  manifest.commands,
  Object.keys(core.commandSchemas),
  'API manifest command inventory differs',
);

const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const schemaHashes = Object.fromEntries(
  Object.entries(schemas).map(([file, schema]) => {
    const bytes = readFileSync(join(contractRoot, file));
    assert.ok(
      bytes.equals(Buffer.from(contractJSON(schema))),
      `${file} differs from installed core`,
    );
    return [file, hash(bytes)];
  }),
);
let runtimeExports = 0;
for (const [packageName, names] of Object.entries(manifest.entrypoints)) {
  const entry = await import(packageName);
  for (const name of names) {
    assert.ok(Object.hasOwn(entry, name), `Missing installed export ${packageName}.${name}`);
    runtimeExports++;
  }
}
for (const name of manifest.workbookMethods)
  assert.equal(
    typeof core.Workbook.prototype[name],
    'function',
    `Missing installed Workbook.${name}`,
  );

const { default: ts } = await import(pathToFileURL(typescript));
const packageDirectories = JSON.parse(packageNames).map((name) =>
  fileURLToPath(new URL('../', import.meta.resolve(name))),
);
const preview = previewDeclarationInventory(ts, packageDirectories);
assert.deepEqual(manifest.preview, preview, 'API manifest preview declarations differ');
const documented = new Set([
  ...Object.entries(manifest.entrypoints).flatMap(([module, names]) =>
    names.map((name) => `${module}:${name}`),
  ),
  ...manifest.workbookMethods.map((name) => `@opensheetjs/core:Workbook.${name}`),
  ...manifest.sheetMethods.map((name) => `@opensheetjs/core:Sheet.${name}`),
]);
for (const { entrypoint, name } of preview)
  assert.ok(
    !documented.has(`${entrypoint}:${name}`),
    `Preview declaration also listed in the API inventory: ${entrypoint}:${name}`,
  );

console.log(
  JSON.stringify({
    manifestSha256: hash(manifestBytes),
    schemaHashes,
    schemaVersions,
    commandCount: manifest.commands.length,
    runtimeExports,
    workbookMethods: manifest.workbookMethods.length,
    preview,
  }),
);
