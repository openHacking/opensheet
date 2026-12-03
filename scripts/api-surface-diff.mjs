import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import ts from 'typescript';

const [previous, candidate, output, review] = process.argv.slice(2);
if (!previous || !candidate || !output || (review && !review.startsWith('--expect=')))
  throw new Error(
    'Usage: node scripts/api-surface-diff.mjs PREVIOUS_DIR CANDIDATE_DIR NEW_REPORT.json [--expect=REVIEWED_REPORT.json]',
  );

const temporary = mkdtempSync(join(tmpdir(), 'opensheet-api-diff-'));
const digest = (data, algorithm = 'sha256', encoding = 'hex') =>
  createHash(algorithm).update(data).digest(encoding);
const tar = (args) => execFileSync('tar', args, { maxBuffer: 8 * 1024 * 1024 });
const printer = ts.createPrinter({ removeComments: true, newLine: ts.NewLineKind.LineFeed });
const print = (node) =>
  printer.printNode(ts.EmitHint.Unspecified, node, node.getSourceFile()).trim();

function describe(node) {
  const text = print(node);
  return text.length <= 1200
    ? text
    : {
        declaration: node.name?.getText() ?? ts.SyntaxKind[node.kind],
        length: text.length,
        sha256: digest(text),
      };
}

function declarations(symbol) {
  return (symbol.declarations ?? []).map((node) => {
    if (!ts.isClassDeclaration(node)) return describe(node);
    const header = ts.factory.updateClassDeclaration(
      node,
      node.modifiers,
      node.name,
      node.typeParameters,
      node.heritageClauses,
      [],
    );
    return {
      header: print(header),
      members: node.members
        .filter(
          (member) =>
            !(ts.getCombinedModifierFlags(member) & ts.ModifierFlags.Private) &&
            !(member.name && ts.isPrivateIdentifier(member.name)),
        )
        .map(describe),
    };
  });
}

function stage(directory, side) {
  const root = join(temporary, side, 'node_modules');
  const archives = readdirSync(directory)
    .filter((path) => path.endsWith('.tgz'))
    .sort();
  assert.ok(archives.length, `No archives in ${side}`);
  const packages = new Map();
  for (const file of archives) {
    const archive = resolve(directory, file);
    const files = new Set(tar(['-tzf', archive]).toString('utf8').trim().split('\n'));
    const manifest = JSON.parse(tar(['-xOf', archive, 'package/package.json']));
    assert.match(manifest.name, /^(?:opensheet|@opensheetjs\/[a-z][a-z0-9-]*)$/);
    assert.ok(!packages.has(manifest.name), `Duplicate archive for ${manifest.name}`);
    assert.ok(
      manifest.exports && Object.hasOwn(manifest.exports, '.'),
      `Missing root export in ${file}`,
    );
    const destination = join(root, manifest.name);
    for (const entry of files) {
      if (entry !== 'package/package.json' && !entry.endsWith('.d.ts')) continue;
      assert.match(entry, /^package\/(?:[A-Za-z0-9_-]+\/)*[A-Za-z0-9_.-]+$/);
      const target = join(destination, entry.slice('package/'.length));
      mkdirSync(dirname(target), { recursive: true });
      writeFileSync(target, tar(['-xOf', archive, entry]), { flag: 'wx' });
    }
    const paths = Object.entries(manifest.exports).map(([subpath, target]) => {
      assert.ok(
        subpath === '.' || /^\.\/[A-Za-z0-9_.-]+$/.test(subpath),
        `Unsupported export path: ${subpath}`,
      );
      if (typeof target !== 'string') {
        assert.deepEqual(
          Object.keys(target).sort(),
          ['import', 'types'],
          `Unsupported conditions in ${file}`,
        );
        assert.ok(typeof target.types === 'string' && target.types.endsWith('.d.ts'));
        assert.ok(typeof target.import === 'string' && target.import.endsWith('.js'));
      }
      for (const path of typeof target === 'string' ? [target] : Object.values(target)) {
        assert.match(path, /^\.\/(?:[A-Za-z0-9_-]+\/)*[A-Za-z0-9_.-]+$/);
        assert.ok(files.has(`package/${path.slice(2)}`), `Missing export ${path} in ${file}`);
      }
      return [subpath, target];
    });
    packages.set(manifest.name, {
      archive: {
        file,
        version: manifest.version,
        integrity: `sha512-${digest(readFileSync(archive), 'sha512', 'base64')}`,
      },
      destination,
      paths,
      peerDependencies: manifest.peerDependencies ?? {},
    });
  }
  const roots = [...packages.values()].flatMap(({ destination, paths }) =>
    paths.flatMap(([, target]) =>
      typeof target === 'string' ? [] : [join(destination, target.types)],
    ),
  );
  const program = ts.createProgram(roots, {
    module: ts.ModuleKind.NodeNext,
    moduleResolution: ts.ModuleResolutionKind.NodeNext,
    skipLibCheck: true,
    types: [],
  });
  const checker = program.getTypeChecker();
  return Object.fromEntries(
    [...packages]
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([name, { archive, destination, paths, peerDependencies }]) => {
        const modules = paths.flatMap(([subpath, target]) => {
          if (typeof target === 'string') return [];
          const source = program.getSourceFile(join(destination, target.types));
          assert.ok(source, `Missing parsed declarations for ${name} ${subpath}`);
          assert.deepEqual(
            program.getSyntacticDiagnostics(source).map(({ messageText }) => messageText),
            [],
          );
          return [
            [
              subpath,
              Object.fromEntries(
                checker.getExportsOfModule(checker.getSymbolAtLocation(source)).map((named) => {
                  const actual =
                    named.flags & ts.SymbolFlags.Alias ? checker.getAliasedSymbol(named) : named;
                  const signature = declarations(actual);
                  assert.ok(signature.length, `Cannot resolve ${name} export ${named.name}`);
                  const value =
                    !!(actual.flags & ts.SymbolFlags.Value) &&
                    !(named.declarations ?? []).some(ts.isTypeOnlyImportOrExportDeclaration);
                  return [named.name, { value, declarations: signature }];
                }),
              ),
            ],
          ];
        });
        return [
          name,
          {
            archive,
            paths: Object.fromEntries(paths),
            peerDependencies,
            modules: Object.fromEntries(modules),
          },
        ];
      }),
  );
}

function compare(before, after) {
  const names = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort();
  return names.flatMap((name) => {
    if (!Object.hasOwn(before, name)) return [{ name, kind: 'added', after: after[name] }];
    if (!Object.hasOwn(after, name)) return [{ name, kind: 'removed', before: before[name] }];
    const equal = JSON.stringify(before[name]) === JSON.stringify(after[name]);
    return equal ? [] : [{ name, kind: 'changed', before: before[name], after: after[name] }];
  });
}

try {
  const before = stage(previous, 'previous');
  const after = stage(candidate, 'candidate');
  const names = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort();
  const archives = (set) =>
    Object.fromEntries(Object.entries(set).map(([name, pkg]) => [name, pkg.archive]));
  const changes = names.flatMap((name) => {
    if (!before[name] || !after[name]) return [{ name, kind: before[name] ? 'removed' : 'added' }];
    const paths = compare(before[name].paths, after[name].paths);
    const peers = compare(before[name].peerDependencies, after[name].peerDependencies);
    const modules = [
      ...new Set([...Object.keys(before[name].modules), ...Object.keys(after[name].modules)]),
    ]
      .sort()
      .map((path) => ({
        path,
        exports: compare(before[name].modules[path] ?? {}, after[name].modules[path] ?? {}),
      }))
      .filter(({ exports }) => exports.length);
    return paths.length || peers.length || modules.length ? [{ name, paths, peers, modules }] : [];
  });
  const report = {
    schemaVersion: 1,
    typescript: ts.version,
    previous: archives(before),
    candidate: archives(after),
    changes,
  };
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
  if (review) {
    const expected = JSON.parse(readFileSync(review.slice('--expect='.length), 'utf8'));
    assert.equal(expected.schemaVersion, report.schemaVersion, 'API report version changed');
    assert.equal(expected.typescript, report.typescript, 'TypeScript version changed');
    assert.deepEqual(expected.previous, report.previous, 'Published baseline archives changed');
    const versions = (set) =>
      Object.fromEntries(Object.entries(set).map(([name, pkg]) => [name, pkg.version]));
    assert.deepEqual(
      versions(expected.candidate),
      versions(report.candidate),
      'Candidate package versions changed',
    );
    assert.equal(
      digest(JSON.stringify(changes)),
      digest(JSON.stringify(expected.changes)),
      `Package API changes differ from the reviewed report. Inspect ${output}`,
    );
  }
} finally {
  rmSync(temporary, { recursive: true, force: true });
}
