import { createRequire } from 'node:module';
import { existsSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { dirname, isAbsolute, join } from 'node:path';
import { pathToFileURL } from 'node:url';

const noticePath = new URL('../apps/playground/public/third-party-licenses.txt', import.meta.url);
const localApp = createRequire(new URL('../package.json', import.meta.url));
const localCore = createRequire(new URL('../packages/core/package.json', import.meta.url));
const noticeFiles = /^(?:licen[cs]e|notice|copying)(?:[.-].*)?$/i;
const title = 'OpenSheet playground third-party licenses and notices';

function installedPackage(modulePath, name) {
  let folder = dirname(modulePath);
  while (dirname(folder) !== folder && !folder.endsWith('/node_modules')) {
    const manifestPath = join(folder, 'package.json');
    if (existsSync(manifestPath)) {
      const manifest = JSON.parse(readFileSync(manifestPath, 'utf8'));
      if (manifest.name === name) {
        if (typeof manifest.version !== 'string' || typeof manifest.license !== 'string')
          throw new Error(`Missing version or license declaration for ${name}`);
        return { id: `${name}@${manifest.version}`, folder, license: manifest.license };
      }
    }
    folder = dirname(folder);
  }
  throw new Error(`Cannot find the package manifest for ${name} at ${modulePath}`);
}

function renderNotice({ id, folder, license }) {
  const files = readdirSync(folder, { withFileTypes: true })
    .filter((entry) => entry.isFile() && noticeFiles.test(entry.name))
    .map((entry) => entry.name)
    .sort();
  if (!files.some((name) => !/^notice/i.test(name)))
    throw new Error(`Missing package license file for ${id}`);
  const texts = files.map(
    (name) =>
      `${name}\n${readFileSync(join(folder, name), 'utf8').replaceAll('\r\n', '\n').trimEnd()}`,
  );
  return `${id} (${license})\n${'='.repeat(60)}\n${texts.join('\n\n')}`;
}

function renderNotices(sections) {
  return `${title}\n\n${[...sections].sort().join('\n\n')}\n`;
}

export function playgroundNoticePlugins() {
  const packages = new Map();
  const modulePackages = new Map();

  function collect(bundle) {
    for (const chunk of Object.values(bundle)) {
      if (chunk.type !== 'chunk') continue;
      for (const [moduleId, { renderedLength }] of Object.entries(chunk.modules)) {
        if (renderedLength === 0 || !isAbsolute(moduleId)) continue;
        const path = moduleId.split('?', 1)[0].replaceAll('\\', '/');
        const dependency = path.split('/node_modules/').at(-1);
        if (path === dependency) continue;
        const name = /^(?:@[^/]+\/)?[^/]+/.exec(dependency)?.[0];
        if (!name) continue;
        let pkg = modulePackages.get(path);
        if (!pkg) {
          pkg = installedPackage(path, name);
          modulePackages.set(path, pkg);
        }
        const notice = packages.get(pkg.id);
        if (!notice || notice.folder !== pkg.folder) {
          const section = renderNotice(pkg);
          if (notice && notice.section !== section)
            throw new Error(`Conflicting license or notice files for ${pkg.id}`);
          packages.set(pkg.id, { folder: pkg.folder, section });
        }
      }
    }
  }

  return {
    plugins: [
      {
        name: 'verify-playground-notices',
        apply: 'build',
        generateBundle(_options, bundle) {
          collect(bundle);
          const bundled = renderNotices([...packages.values()].map(({ section }) => section));
          const reviewed = readFileSync(noticePath, 'utf8').replaceAll('\r\n', '\n');
          if (!packages.size || reviewed !== bundled) {
            const names = [...packages.keys()].sort().join(', ');
            this.error(`Playground third-party notices differ from bundled dependencies: ${names}`);
          }
        },
      },
    ],
    worker: {
      plugins: () => [
        {
          name: 'collect-playground-worker-notices',
          generateBundle: (_options, bundle) => collect(bundle),
        },
      ],
    },
  };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const packages = [
    ['xlsx', localApp],
    ['immer', localCore],
    ['zod', localCore],
    ['lucide', localApp],
  ];
  writeFileSync(
    noticePath,
    renderNotices(
      packages.map(([name, loader]) =>
        renderNotice(installedPackage(loader.resolve(name).replaceAll('\\', '/'), name)),
      ),
    ),
  );
}
