import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { sourceFingerprint, localBuildFingerprint } from './benchmark-fingerprint.mjs';

const [output, ...options] = process.argv.slice(2);
const reviewOptions = options.filter((option) => option.startsWith('--api-review='));
const review = reviewOptions[0]?.slice('--api-review='.length);
const historicalUpgrade = options.includes('--historical-upgrade');
const browserConsumers = options.includes('--browser-consumers');
if (
  !output ||
  reviewOptions.length > 1 ||
  (reviewOptions.length && !review) ||
  (historicalUpgrade && !review) ||
  new Set(options).size !== options.length ||
  options.some(
    (option) =>
      !['--historical-upgrade', '--browser-consumers'].includes(option) &&
      !reviewOptions.includes(option),
  )
)
  throw new Error(
    'Usage: node scripts/release-pack-acceptance.mjs NEW_REPORT.json [--api-review=REVIEWED_REPORT.json [--historical-upgrade]] [--browser-consumers]',
  );
const root = process.cwd();
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const version = JSON.parse(readFileSync('package.json', 'utf8')).version;
const report = {
  startedAt: new Date().toISOString(),
  version,
  source: sourceFingerprint(),
  build: localBuildFingerprint(),
  node: process.version,
  packages: [],
  scope:
    'Two staged pnpm packs of each built workspace package, compared to direct pnpm pack, plus an isolated consumer installed with prefer-offline. The consumer checks the generated schemas and manifest against installed packages. Byte reproducibility applies to this host and build.',
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');
const consumer = mkdtempSync(join(tmpdir(), 'opensheet-release-pack-'));
const archives = join(consumer, 'tarballs');
try {
  const directories = readdirSync(join(root, 'packages'), { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => d.name)
    .sort();
  mkdirSync(archives);
  mkdirSync(join(consumer, 'pack-probes'));
  const dependencies = { react: '19.2.0', '@types/react': '19.2.2', vue: '3.5.42' },
    overrides = {};
  for (const folder of directories) {
    const packageDir = join(root, 'packages', folder);
    const original = JSON.parse(readFileSync(join(packageDir, 'package.json'), 'utf8'));
    assert.equal(original.version, version, folder);
    const archive = join(archives, `${folder}.tgz`),
      repeat = join(consumer, 'pack-probes', `${folder}-repeat.tgz`),
      direct = join(consumer, 'pack-probes', `${folder}-direct.tgz`);
    execFileSync('pnpm', ['pack', '--out', direct], {
      cwd: packageDir,
      stdio: 'pipe',
    });
    for (const target of [archive, repeat])
      execFileSync(process.execPath, [join(root, 'scripts/pack-candidate.mjs'), folder, target], {
        cwd: root,
        stdio: 'pipe',
      });
    const first = readFileSync(archive),
      second = readFileSync(repeat);
    assert.equal(first[9], 255, `${folder}: gzip operating system byte is not normalized`);
    const files = execFileSync('tar', ['-tzf', archive], { encoding: 'utf8' })
      .trim()
      .split('\n')
      .sort();
    const manifest = JSON.parse(
      execFileSync('tar', ['-xOf', archive, 'package/package.json'], {
        encoding: 'utf8',
      }),
    );
    const directFiles = execFileSync('tar', ['-tzf', direct], { encoding: 'utf8' })
      .trim()
      .split('\n')
      .sort();
    assert.deepEqual(files, directFiles, `${folder}: staged file list differs`);
    const directManifest = JSON.parse(
      execFileSync('tar', ['-xOf', direct, 'package/package.json'], {
        encoding: 'utf8',
      }),
    );
    assert.deepEqual(manifest, directManifest, `${folder}: staged manifest differs`);
    for (const file of files) {
      if (file === 'package/package.json' || file.endsWith('/')) continue;
      const content = (path) =>
        execFileSync('tar', ['-xOf', path, file], { maxBuffer: 20 * 1024 * 1024 });
      assert.ok(
        content(archive).equals(content(direct)),
        `${folder}: staged file differs: ${file}`,
      );
    }
    assert.equal(manifest.name, original.name);
    assert.equal(manifest.version, version);
    for (const required of [
      'package/package.json',
      'package/README.md',
      'package/LICENSE',
      'package/dist/index.js',
      'package/dist/index.d.ts',
    ])
      assert.ok(files.includes(required), `${folder}: missing ${required}`);
    if (folder === 'core')
      assert.ok(files.includes('package/dist/engine.worker.js'), 'missing engine Worker');
    if (folder === 'opensheet')
      assert.ok(files.includes('package/dist/style.css'), 'missing editor CSS');
    for (const [name, spec] of Object.entries(manifest.dependencies ?? {})) {
      assert.ok(!spec.startsWith('workspace:'), `${folder}: unconverted ${name}`);
      if (name === 'opensheet' || name.startsWith('@opensheetjs/'))
        assert.equal(spec, version, `${folder}: ${name}`);
    }
    const reference = `file:./tarballs/${folder}.tgz`;
    dependencies[manifest.name] = overrides[manifest.name] = reference;
    const item = {
      name: manifest.name,
      version: manifest.version,
      file: `${folder}.tgz`,
      sha256: hash(first),
      repeatSha256: hash(second),
      identical: first.equals(second),
      files: files.length,
      bytes: first.length,
    };
    report.packages.push(item);
    save();
    assert.ok(item.identical, `${folder}: repeated archives differ`);
    console.log(`${manifest.name}: packed and inspected`);
  }
  writeFileSync(
    join(consumer, 'package.json'),
    JSON.stringify(
      {
        name: 'opensheet-release-consumer',
        private: true,
        type: 'module',
        dependencies,
        pnpm: { overrides },
      },
      null,
      2,
    ),
  );
  execFileSync(
    'pnpm',
    ['install', '--prefer-offline', '--ignore-scripts', '--strict-peer-dependencies'],
    { cwd: consumer, stdio: 'pipe', encoding: 'utf8', timeout: 120000 },
  );
  const lock = readFileSync(join(consumer, 'pnpm-lock.yaml')),
    lockPath = output.replace(/\.json$/, '') + '.consumer-lock.yaml';
  writeFileSync(lockPath, lock, { flag: 'wx' });
  report.lock = { path: lockPath, sha256: hash(lock) };
  const names = report.packages.map((p) => p.name);
  const script = `
const names=${JSON.stringify(names)};
if(typeof document!=='undefined'||typeof Worker!=='undefined'||typeof indexedDB!=='undefined')throw Error('Unexpected browser globals');
for(const name of names) { const module=await import(name); if(!Object.keys(module).length)throw Error('Empty package '+name); }
const {createWorkbookFile,encodeFileCells,FileReader}=await import('@opensheetjs/core');
const {toSheetJS,fromSheetJS}=await import('@opensheetjs/adapter-sheetjs');
const {exportPrint,exportRange}=await import('@opensheetjs/formats');
const file=createWorkbookFile({sheets:[{name:'Data',rows:2,columns:2}]});
file.sheets[0].blocks=[{row:0,column:0,data:encodeFileCells([{rowId:0,columnId:0,input:{type:'number',value:7}},{rowId:0,columnId:1,input:{type:'formula',expression:'A1+1'}}],new Map())}];
const reader=new FileReader(file);const values=reader.getSheetById(file.sheets[0].id).range('A1:B1').getValues();reader.dispose();
if(JSON.stringify(values)!=='[[7,8]]')throw Error('Bad formula result');
const converted=fromSheetJS(toSheetJS(file).workbook).file;if(converted.sheets.length!==1)throw Error('Bad adapter conversion');
if(!exportRange(file,{sheetId:file.sheets[0].id,format:'csv'}).text.includes('7'))throw Error('Bad table export');
const sheet=file.sheets[0];
sheet.printSettings={range:{startRow:0,startColumn:0,endRow:1,endColumn:1},paper:'A5'};
const printed=exportPrint(file,{sheetId:sheet.id});
if(printed.report.pages!==1||!printed.text.includes('data-cell="A1"')||printed.text.includes('data-cell="B1"'))throw Error('Bad print range');
const conditionalFormat={id:'print-fill',range:sheet.printSettings.range,condition:{kind:'formula',expression:'A1>5'},style:{background:'#55aa77'},stopIfTrue:false};
const ruleFile={...file,schemaVersion:5,sheets:[{...sheet,validation:[],conditionalFormats:[conditionalFormat]}]};
const styledPrint=exportPrint(ruleFile,{sheetId:sheet.id});
if(!styledPrint.text.includes('background:#55aa77'))throw Error('Missing conditional style in print output');
const printName=toSheetJS(file).workbook.Workbook.Names.find((name)=>name.Name==='_xlnm.Print_Area');
if(printName?.Sheet!==0||printName.Ref!=="'Data'!$A$1:$A$1")throw Error('Missing scoped print name');
console.log(JSON.stringify({imported:names.length,values,printPages:printed.report.pages}));`;
  writeFileSync(join(consumer, 'check.mjs'), script);
  const result = JSON.parse(
    execFileSync(process.execPath, [join(consumer, 'check.mjs')], {
      cwd: consumer,
      encoding: 'utf8',
    }),
  );
  assert.deepEqual(result, { imported: directories.length, values: [[7, 8]], printPages: 1 });
  for (const file of [
    'contract-schemas.mjs',
    'preview-contract.mjs',
    'verify-installed-contract.mjs',
  ])
    writeFileSync(join(consumer, file), readFileSync(join(root, 'scripts', file)));
  const checkContract = (path) =>
    JSON.parse(
      execFileSync(
        process.execPath,
        [
          join(consumer, 'verify-installed-contract.mjs'),
          path,
          join(root, 'node_modules/typescript/lib/typescript.js'),
          JSON.stringify(names),
        ],
        {
          cwd: consumer,
          encoding: 'utf8',
          stdio: 'pipe',
          timeout: 30000,
        },
      ),
    );
  report.contract = checkContract(root);
  const manifest = JSON.parse(readFileSync(join(root, 'api-manifest.json'), 'utf8'));
  const probe = join(consumer, 'contract-probes');
  mkdirSync(join(probe, 'schemas'), { recursive: true });
  const probeManifest = join(probe, 'api-manifest.json');
  const writeProbe = (value) => writeFileSync(probeManifest, JSON.stringify(value));
  const rejectContract = (name, expected) => {
    assert.throws(
      () => checkContract(probe),
      (error) => {
        assert.equal(error.status, 1);
        assert.match(error.stderr, expected);
        return true;
      },
    );
    (report.contract.negativeControls ??= []).push(name);
  };
  for (const file of manifest.schemas)
    writeFileSync(join(probe, file), readFileSync(join(root, file)));
  writeProbe({
    ...manifest,
    schemas: manifest.schemas.filter((file) => !file.includes('named-ranges')),
  });
  rejectContract('omitted named-ranges schema', /API manifest schema inventory differs/);
  writeProbe({ ...manifest, workbookMethods: [...manifest.workbookMethods, 'missingMethod'] });
  rejectContract(
    'claimed Workbook method missing from package',
    /Missing installed Workbook\.missingMethod/,
  );
  writeProbe({
    ...manifest,
    preview: [
      ...manifest.preview,
      { entrypoint: '@opensheetjs/core', name: 'missingPreview', kind: 'export' },
    ],
  });
  rejectContract('invented preview declaration', /API manifest preview declarations differ/);
  writeProbe(manifest);
  const commands = join(probe, 'schemas/commands.schema.json');
  const changed = JSON.parse(readFileSync(commands, 'utf8'));
  changed.oneOf[0].additionalProperties = true;
  writeFileSync(commands, JSON.stringify(changed, null, 2) + '\n');
  rejectContract(
    'changed command schema',
    /schemas\/commands\.schema\.json differs from installed core/,
  );
  save();
  const types = `
import {createWorkbookFile, FileReader, type PrintSettings, type Workbook, type WorkbookFile} from '@opensheetjs/core';
import {parseFormula, evaluateFormula} from '@opensheetjs/formula';
import {toSheetJS} from '@opensheetjs/adapter-sheetjs';
import {exportPrint, exportRange, type PrintLayout} from '@opensheetjs/formats';
import {createOpenSheet} from 'opensheet';
import {OpenSheetView as ReactView} from '@opensheetjs/react';
import {OpenSheetView as VueView} from '@opensheetjs/vue';
import {CanvasGrid} from '@opensheetjs/renderer';
import {definePlugin} from '@opensheetjs/plugin-sdk';
import {normalizedSnapshot} from '@opensheetjs/testing';
const file: WorkbookFile = createWorkbookFile();
const reader = new FileReader(file);
type Sheet = ReturnType<Workbook['getSheets']>[number];
type SheetMethod = { [K in keyof Sheet]-?: Sheet[K] extends (...args: never[]) => unknown ? K : never }[keyof Sheet];
const sheetMethods: SheetMethod[] = ${JSON.stringify(manifest.sheetMethods)};
const settings: PrintSettings = {paper:'A5'};
const layout: PrintLayout = settings;
void [reader,toSheetJS(file),exportRange,exportPrint(file,{sheetId:file.sheets[0].id,layout}),createOpenSheet,ReactView,VueView,CanvasGrid,definePlugin,normalizedSnapshot(file),evaluateFormula(parseFormula('1+1'),()=>null),sheetMethods];
`;
  writeFileSync(join(consumer, 'consumer.mts'), types);
  execFileSync(
    process.execPath,
    [
      join(root, 'node_modules/typescript/bin/tsc'),
      '--noEmit',
      '--module',
      'NodeNext',
      '--moduleResolution',
      'NodeNext',
      '--target',
      'ES2022',
      '--strict',
      'consumer.mts',
    ],
    { cwd: consumer, encoding: 'utf8', stdio: 'pipe', timeout: 120000 },
  );
  report.consumer = { ...result, types: 'passed' };
  report.contract.sheetMethods = manifest.sheetMethods.length;
  save();
  if (review) {
    const path = output.replace(/\.json$/, '') + '.api.json';
    report.api = { review, path, matched: false };
    save();
    execFileSync(
      process.execPath,
      [join(root, 'scripts/verify-reviewed-api.mjs'), review, archives, path],
      { stdio: 'inherit' },
    );
    report.api.matched = true;
    report.api.sha256 = hash(readFileSync(path));
  }
  const packages = report.packages.map(({ name, version, file, sha256 }) => ({
    name,
    version,
    file,
    sha256,
  }));
  if (historicalUpgrade || browserConsumers)
    writeFileSync(join(archives, 'manifest.json'), JSON.stringify({ packages }), { flag: 'wx' });
  if (historicalUpgrade) {
    const path = output.replace(/\.json$/, '') + '.historical.json';
    report.historicalUpgrade = { path, passed: false };
    save();
    execFileSync(
      process.execPath,
      [
        join(root, 'scripts/historical-upgrade-acceptance.mjs'),
        path,
        `--artifacts=${archives}`,
        `--api-review=${review}`,
        '--named-copy',
        '--named-upgrade',
        '--head-abort',
      ],
      { stdio: 'inherit', timeout: 600_000 },
    );
    const bytes = readFileSync(path);
    const historical = JSON.parse(bytes);
    assert.ok(
      historical.finishedAt && !historical.error,
      'Historical workbook checks did not finish',
    );
    assert.deepEqual(historical.results.map(({ engine }) => engine).sort(), [
      'chromium',
      'firefox',
      'webkit',
    ]);
    for (const folder of ['core', 'formula'])
      assert.equal(
        historical.candidate[`${folder}Sha256`],
        packages.find(({ file }) => file === `${folder}.tgz`).sha256,
      );
    report.historicalUpgrade = { path, passed: true, sha256: hash(bytes) };
  }
  if (browserConsumers) {
    report.browserConsumers = {};
    const browsers = ['chromium', 'firefox', 'webkit'];
    const suites = [
      [
        'framework',
        'framework-acceptance.mjs',
        (path) => [`--output=${path}`, `--artifacts=${archives}`],
        ['react', 'vue'],
      ],
      ['esbuild', 'esbuild-consumer-acceptance.mjs', (path) => [path, archives], []],
      [
        'vite',
        'local-candidate-host-acceptance.mjs',
        (path) => [path, archives, '--strict-csp'],
        [],
      ],
      [
        'lazy-xlsx',
        'bundle-breakdown.mjs',
        (path) => [path, '--csp', `--artifacts=${archives}`],
        ['adapter-sheetjs'],
      ],
    ];
    for (const [kind, script, args, extraPackages] of suites) {
      const path = output.replace(/\.json$/, '') + `.${kind}.json`;
      report.browserConsumers[kind] = { path, passed: false };
      save();
      execFileSync(process.execPath, [join(root, 'scripts', script), ...args(path)], {
        stdio: 'inherit',
      });
      const bytes = readFileSync(path);
      const detail = JSON.parse(bytes);
      assert.ok(detail.finishedAt && !detail.error, `${kind}: consumer did not finish`);
      const folders = ['formula', 'core', 'renderer', 'plugin-sdk', 'opensheet', ...extraPackages];
      const expectedPackages = folders.map((folder) => {
        const { name, version, sha256 } = packages.find(({ file }) => file === `${folder}.tgz`);
        return { name, version, sha256 };
      });
      if (kind === 'vite') {
        assert.equal(detail.strictCsp, true);
        assert.equal(detail.lock.frozenReinstall, 'passed');
        assert.deepEqual(
          detail.archives.sort((a, b) => a.name.localeCompare(b.name)),
          packages
            .filter(({ file }) => folders.includes(file.replace(/\.tgz$/, '')))
            .map(({ file, sha256 }) => ({ name: file, sha256 }))
            .sort((a, b) => a.name.localeCompare(b.name)),
          'vite: consumer archive inventory differs',
        );
      } else {
        assert.deepEqual(
          detail.packages,
          expectedPackages,
          `${kind}: consumer archive inventory differs`,
        );
      }
      if (kind === 'framework') {
        assert.ok(detail.results.every(({ status }) => status === 'passed'));
        assert.deepEqual(
          detail.results
            .map(({ engine, framework, mode }) => `${engine}/${framework}/${mode}`)
            .sort(),
          browsers.flatMap((engine) =>
            ['react', 'vue'].flatMap((framework) =>
              ['development', 'hydration', 'production'].map(
                (mode) => `${engine}/${framework}/${mode}`,
              ),
            ),
          ),
        );
      } else if (kind === 'lazy-xlsx') {
        assert.equal(detail.strictCsp, true);
        assert.equal(detail.lazyIsolation.status, 'passed');
        assert.equal(detail.lock.frozenReinstall, 'passed');
        assert.deepEqual(detail.runtime.results.map(({ engine }) => engine).sort(), browsers);
      } else {
        assert.deepEqual(detail.results.map(({ engine }) => engine).sort(), browsers);
        if (kind === 'esbuild') assert.equal(detail.headlessTypes, 'passed');
      }
      report.browserConsumers[kind] = { path, passed: true, sha256: hash(bytes) };
    }
  }
  report.finishedAt = new Date().toISOString();
  save();
  console.log('Isolated consumer: passed');
} catch (error) {
  report.error = String(error);
  save();
  throw error;
} finally {
  rmSync(consumer, { recursive: true, force: true });
}
