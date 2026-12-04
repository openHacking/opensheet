import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

export function previewDeclarationInventory(ts, packageDirectories) {
  const entrypoints = packageDirectories.flatMap((directory) => {
    const manifest = JSON.parse(readFileSync(join(directory, 'package.json'), 'utf8'));
    return Object.entries(manifest.exports).flatMap(([subpath, target]) => {
      if (!target.types) return [];
      return [
        {
          entrypoint: manifest.name + (subpath === '.' ? '' : subpath.slice(1)),
          file: resolve(directory, target.types),
        },
      ];
    });
  });
  const program = ts.createProgram(
    entrypoints.map(({ file }) => file),
    {
      module: ts.ModuleKind.NodeNext,
      moduleResolution: ts.ModuleResolutionKind.NodeNext,
      skipLibCheck: true,
      types: [],
    },
  );
  const checker = program.getTypeChecker();
  const isPreview = (node) =>
    ts.getJSDocTags(node).some((tag) => tag.tagName.text === 'experimental');
  const items = new Map();
  const add = (entrypoint, name, kind) => {
    const item = { entrypoint, name, kind };
    items.set(JSON.stringify(item), item);
  };
  for (const { entrypoint, file } of entrypoints) {
    const source = program.getSourceFile(file);
    assert.ok(source, `Missing declaration for ${entrypoint}`);
    const module = checker.getSymbolAtLocation(source);
    assert.ok(module, `Missing declaration exports for ${entrypoint}`);
    for (const named of checker.getExportsOfModule(module)) {
      const actual = named.flags & ts.SymbolFlags.Alias ? checker.getAliasedSymbol(named) : named;
      const typeOnly = (named.declarations ?? []).some(ts.isTypeOnlyImportOrExportDeclaration);
      const isValue = !typeOnly && Boolean(actual.flags & ts.SymbolFlags.Value);
      for (const declaration of actual.declarations ?? []) {
        if (isPreview(declaration)) add(entrypoint, named.name, isValue ? 'export' : 'type');
        if (typeOnly || !ts.isClassDeclaration(declaration)) continue;
        for (const member of declaration.members) {
          const modifiers = ts.getCombinedModifierFlags(member);
          if (modifiers & (ts.ModifierFlags.Private | ts.ModifierFlags.Protected)) continue;
          if (member.name && ts.isIdentifier(member.name) && isPreview(member))
            add(entrypoint, `${named.name}.${member.name.text}`, 'member');
        }
      }
    }
  }
  return [...items.keys()].sort().map((key) => items.get(key));
}
