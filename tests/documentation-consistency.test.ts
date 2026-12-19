import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import GithubSlugger from 'github-slugger';
import type { Root, RootContent } from 'mdast';
import { fromMarkdown } from 'mdast-util-from-markdown';
import { gfmFromMarkdown } from 'mdast-util-gfm';
import { gfm } from 'micromark-extension-gfm';
import { supportedFunctions } from '@opensheetjs/formula';

const read = (path: string) => readFileSync(path, 'utf8');

type MarkdownNode = Root | RootContent;
type Destination = { line: number; href: string };

function headingText(node: MarkdownNode): string {
  if ('children' in node) return node.children.map(headingText).join('');
  if (node.type === 'text' || node.type === 'inlineCode') return node.value;
  if (node.type === 'image' || node.type === 'imageReference') return node.alt ?? '';
  return node.type === 'break' ? ' ' : '';
}

function inspectMarkdown(source: string) {
  const root = fromMarkdown(source, { extensions: [gfm()], mdastExtensions: [gfmFromMarkdown()] });
  const slugger = new GithubSlugger();
  const anchors = new Set<string>();
  const destinations: Destination[] = [];
  const definitions = new Map<string, Destination>();
  const references: { identifier: string; line: number }[] = [];

  function visit(node: MarkdownNode) {
    const line = node.position?.start.line ?? 1;
    if (node.type === 'heading') anchors.add(slugger.slug(headingText(node).trim()));
    if (node.type === 'link' || node.type === 'image') destinations.push({ line, href: node.url });
    if (node.type === 'definition' && !definitions.has(node.identifier))
      definitions.set(node.identifier, { line, href: node.url });
    if (node.type === 'linkReference' || node.type === 'imageReference')
      references.push({ identifier: node.identifier, line });
    if ('children' in node) node.children.forEach(visit);
  }
  visit(root);

  const usedDefinitions = new Set<string>();
  for (const { identifier, line } of references) {
    const definition = definitions.get(identifier);
    if (!definition) continue;
    destinations.push({ line, href: definition.href });
    usedDefinitions.add(identifier);
  }
  for (const [identifier, definition] of definitions)
    if (!usedDefinitions.has(identifier)) destinations.push(definition);
  return { anchors, destinations: destinations.sort((a, b) => a.line - b.line) };
}

function brokenDocumentationLinks(files: string[]): string[] {
  const documents = new Map<string, ReturnType<typeof inspectMarkdown>>();
  const documentAt = (path: string) => {
    const cached = documents.get(path);
    if (cached) return cached;
    const document = inspectMarkdown(read(path));
    documents.set(path, document);
    return document;
  };
  const missing: string[] = [];
  for (const file of files) {
    for (const { line, href } of documentAt(resolve(file)).destinations) {
      if (/^(?:[a-z][a-z\d+.-]*:|\/\/)/i.test(href)) continue;
      const hash = href.indexOf('#');
      const path = (hash < 0 ? href : href.slice(0, hash)).split('?', 1)[0];
      let target: string;
      let anchor: string;
      try {
        const base = path.startsWith('/') ? '.' : dirname(file);
        target = path ? resolve(base, decodeURIComponent(path.replace(/^\//, ''))) : resolve(file);
        anchor = hash < 0 ? '' : decodeURIComponent(href.slice(hash + 1));
      } catch {
        missing.push(`${file}:${line}: invalid URL ${href}`);
        continue;
      }
      if (!existsSync(target)) missing.push(`${file}:${line}: missing file ${href}`);
      else if (anchor && /\.md$/i.test(target) && !documentAt(target).anchors.has(anchor))
        missing.push(`${file}:${line}: missing heading ${href}`);
    }
  }
  return missing;
}

describe('selected capability documentation', () => {
  it('keeps local documentation links pointed at existing files and headings', () => {
    const markdownFiles = (directory: string): string[] =>
      readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
        const path = join(directory, entry.name);
        return entry.isDirectory() ? markdownFiles(path) : path.endsWith('.md') ? [path] : [];
      });
    const childReadmes = (directory: string): string[] =>
      readdirSync(directory, { withFileTypes: true })
        .filter((entry) => entry.isDirectory())
        .map((entry) => join(directory, entry.name, 'README.md'))
        .filter(existsSync);
    const files = [
      'README.md',
      'ROADMAP.md',
      'TODO.md',
      'CHANGELOG.md',
      'CONTRIBUTING.md',
      'SECURITY.md',
      'CODE_OF_CONDUCT.md',
      ...markdownFiles('docs'),
      ...childReadmes('examples'),
      ...childReadmes('packages'),
    ];
    expect(brokenDocumentationLinks(files)).toEqual([]);
  }, 20_000);

  it('reports missing destinations at the inline link or reference usage', () => {
    const directory = mkdtempSync(join(tmpdir(), 'opensheet-doc-links-'));
    const source = join(directory, 'source.md');
    try {
      writeFileSync(join(directory, 'target file.md'), '## Résumé\n');
      writeFileSync(
        source,
        [
          '# Local heading',
          '',
          '[local](#local-heading) and [target](target%20file.md#r%C3%A9sum%C3%A9)',
          '',
          '[missing](#wrong) and [reference][destination]',
          '',
          '[destination]: target%20file.md#unknown',
          '[unused]: missing.md',
        ].join('\n'),
      );
      expect(brokenDocumentationLinks([source])).toEqual([
        source + ':5: missing heading #wrong',
        source + ':5: missing heading target%20file.md#unknown',
        source + ':8: missing file missing.md',
      ]);
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  });

  it('resolves formatted headings, repeated slugs, references and table links', () => {
    const { anchors, destinations } = inspectMarkdown(
      [
        '# **Open** `文件` &amp; state',
        '',
        '## Open 文件 & state',
        '',
        '[Jump][target] and [target][]',
        '',
        '| Label | Link |',
        '| --- | --- |',
        '| Example | [section](#open-文件--state-1) |',
        '',
        '[target]: <../a%20b.md#section> "title"',
        '[unused]: ./index.md',
      ].join('\n'),
    );
    expect([...anchors]).toEqual(['open-文件--state', 'open-文件--state-1']);
    expect(destinations).toEqual([
      { line: 5, href: '../a%20b.md#section' },
      { line: 5, href: '../a%20b.md#section' },
      { line: 9, href: '#open-文件--state-1' },
      { line: 12, href: './index.md' },
    ]);
  });

  it('ignores links and headings in fenced, indented and inline code', () => {
    const { anchors, destinations } = inspectMarkdown(
      [
        '````md',
        '# Fenced heading',
        '```',
        '[short fence stays open](missing.md)',
        '~~~',
        '````',
        '',
        '    # Indented heading',
        '    [indented](missing.md)',
        '',
        '## Real heading',
        '',
        '`[inline](missing.md)` [real](#real-heading)',
      ].join('\n'),
    );
    expect([...anchors]).toEqual(['real-heading']);
    expect(destinations).toEqual([{ line: 13, href: '#real-heading' }]);
  });

  it('reports the actual runtime formula registry size', () => {
    const count = supportedFunctions.length;
    const formulas = read('docs/formulas.md').match(/registry now contains (\d+) functions/);
    const inventory = read('docs/capabilities.md').match(
      /\| (\d+) formula functions and reference transforms/,
    );
    expect(formulas).not.toBeNull();
    expect(inventory).not.toBeNull();
    expect(Number(formulas![1])).toBe(count);
    expect(Number(inventory![1])).toBe(count);
  });

  it('labels the workspace candidate consistently across package navigation', () => {
    const candidate = JSON.parse(read('package.json')).version;
    expect(read('README.md')).toContain(`unreleased ${candidate}`);
    expect(read('llms.txt')).toContain(`unreleased ${candidate}`);
    expect(read('docs/capabilities.md')).toContain(`unreleased development candidate ${candidate}`);
    for (const entry of readdirSync('packages', { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      const directory = join('packages', entry.name);
      const manifest = JSON.parse(read(join(directory, 'package.json')));
      expect(manifest.version, directory).toBe(candidate);
      const text = read(join(directory, 'README.md'));
      expect(text, directory).toContain(`unreleased ${candidate}`);
      expect(text, directory).toContain('0.1.1 is a development preview published to npm');
    }
    expect(read('ROADMAP.md')).toContain(
      'not release commitments or descriptions of shipped features',
    );
    expect(read('TODO.md')).toContain('All unchecked items are **planned**');
  });

  it('keeps agent navigation file entries pointed at existing files', () => {
    const entries = [...read('llms.txt').matchAll(/^- ([^:\n]+):/gm)].map((match) => match[1]);
    expect(entries.length).toBeGreaterThan(0);
    expect(entries.filter((path) => !existsSync(path))).toEqual([]);
  });

  it('identifies the supported unversioned directory-head exception on current storage pages', () => {
    for (const path of [
      'docs/storage-format.md',
      'docs/02-data-and-commands.md',
      'docs/implementation-status.md',
    ]) {
      const text = read(path);
      expect(text, path).toMatch(/unversioned directory head/);
      expect(text, path).toMatch(/pre-0\.1\.1/i);
      expect(text, path).not.toMatch(
        /older files and persisted engine formats are rejected|old files and databases are not migrated/i,
      );
    }
  });
});
