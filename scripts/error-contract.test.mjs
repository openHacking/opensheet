import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import ts from 'typescript';
import { documentedErrorCodes } from './error-contract.mjs';

const coreTypes = resolve('packages/core/src/types.ts');

function importedErrorHelpers(source) {
  const helpers = new Map();
  for (const statement of source.statements) {
    if (!ts.isImportDeclaration(statement) || !ts.isStringLiteral(statement.moduleSpecifier))
      continue;
    const path = statement.moduleSpecifier.text;
    const fromCore =
      path === '@opensheetjs/core' ||
      resolve(dirname(source.fileName), path.replace(/\.js$/, '.ts')) === coreTypes;
    if (!fromCore) continue;
    const bindings = statement.importClause?.namedBindings;
    if (!bindings || !ts.isNamedImports(bindings)) continue;
    for (const entry of bindings.elements) {
      const imported = entry.propertyName?.text ?? entry.name.text;
      if (imported === 'assert' || imported === 'OpenSheetError')
        helpers.set(entry.name.text, imported);
    }
  }
  return helpers;
}

test('documents the literal codes used by the packaged SDK error helpers', () => {
  // The Worker can forward this platform exception as OpenSheetError.code.
  const codes = new Set(['QuotaExceededError']);
  for (const entry of readdirSync('packages', { withFileTypes: true })) {
    if (!entry.isDirectory()) continue;
    const root = resolve('packages', entry.name, 'src');
    for (const file of readdirSync(root, { recursive: true })) {
      if (!file.endsWith('.ts')) continue;
      const path = join(root, file);
      const source = ts.createSourceFile(
        path,
        readFileSync(path, 'utf8'),
        ts.ScriptTarget.Latest,
        true,
      );
      const helpers = importedErrorHelpers(source);
      const visit = (node) => {
        if (
          (ts.isNewExpression(node) || ts.isCallExpression(node)) &&
          ts.isIdentifier(node.expression)
        ) {
          const helper = helpers.get(node.expression.text);
          const code =
            helper === 'OpenSheetError' && ts.isNewExpression(node)
              ? node.arguments?.[0]
              : helper === 'assert' && ts.isCallExpression(node)
                ? node.arguments[1]
                : undefined;
          if (code && ts.isStringLiteralLike(code)) codes.add(code.text);
        }
        ts.forEachChild(node, visit);
      };
      visit(source);
    }
  }
  assert.deepEqual(documentedErrorCodes().sort(), [...codes].sort());
});
