import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  mkdtempSync,
  mkdirSync,
  readFileSync,
  writeFileSync,
  existsSync,
  rmSync,
  copyFileSync,
  constants,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import * as XLSX from 'xlsx';
import { createWorkbookFile, encodeFileCells, formatValue } from '../packages/core/dist/index.js';
import { toSheetJS } from '../packages/adapter-sheetjs/dist/index.js';
import { parseDelimited } from '../packages/formats/dist/index.js';
import { sourceFingerprint, localBuildFingerprint } from './benchmark-fingerprint.mjs';
const output = process.argv.find((arg) => arg.startsWith('--output='))?.slice(9);
if (!output) throw new Error('Supply a new --output path');
const profile = process.argv.find((arg) => arg.startsWith('--profile='))?.slice(10) ?? 'basic';
const reportPath = resolve(output),
  prefix = reportPath.replace(/\.json$/, '');
const artifacts = Object.fromEntries(
  ['1900', '1904'].flatMap((system) => [
    [`${system}xlsx`, `${prefix}.${system}.xlsx`],
    [`${system}csv`, `${prefix}.${system}.csv`],
  ]),
);
if ([reportPath, ...Object.values(artifacts)].some(existsSync))
  throw new Error('Refusing to overwrite evidence');
const work = mkdtempSync(join(tmpdir(), 'opensheet-numeric-'));
const reader = execFileSync('soffice', ['--version'], { encoding: 'utf8', timeout: 30000 }).trim();
const basicCases = [
  { value: -1234.56, format: '$#,##0.00' },
  { value: 1234.56, format: '$#,##0.00' },
  { value: -0.001, format: '$0.00' },
  { value: -0.125, format: '0.0%' },
  { value: 1.005, format: '0.00' },
  { value: 2.675, format: '0.00' },
  { value: -2.675, format: '0.00' },
  { value: 1234.5, format: '#,##0.00' },
];
const currency = '$#,##0.00;($#,##0.00);"—"';
const sectionalCases = [
  { value: -1234.56, format: currency },
  { value: 1234.56, format: currency },
  { value: 0, format: currency },
  { value: -0.001, format: currency },
  { value: -1234.56, format: '0.00;(#,##0.0)' },
  { value: 0, format: '0.00;(#,##0.0)' },
  { value: -0.125, format: '0.0%;(0.0%);0%' },
  { value: -5, format: '0;0' },
  { value: -12.5, format: '$0.00;$-0.00' },
  { value: -12.5, format: '$0.00;-$0.00' },
  { value: 0, format: '0;(0);"No; balance"' },
  { value: 0, format: '0;(0);0.00' },
];
const exponentialCases = [
  { value: 12_200_000, format: '0.00E+00' },
  { value: 0.000122, format: '0.00E+00' },
  { value: -1234, format: '0.00E+00' },
  { value: 0, format: '0.00E+00' },
  { value: 9999, format: '0.00E+00' },
  { value: 1.005, format: '0.00E+00' },
  { value: 0.0123, format: '0.0E-000' },
  { value: 1200, format: '0.0E-000' },
  { value: 5e120, format: '0E+0' },
  { value: 12345, format: '##0.0E+0' },
  { value: 0.000012345, format: '##0.0E+0' },
  { value: 999.96, format: '##0.0E+0' },
  { value: 1200, format: '0.00e+00' },
];
const weight = '"Mass; "#,##0.00" kg";("Mass; "#,##0.00" kg");"No; mass"';
const textSections = '0.00;(0.0);"None; yet";"Ref; "@" status"';
const affixCases = [
  { value: 1234.5, format: weight },
  { value: -1234.5, format: weight },
  { value: 0, format: weight },
  { value: 1.25, format: '0.00" days"' },
  { value: -5, format: '"Lot "0.00" kg"' },
  { value: 0.125, format: '"Rate "0.0%" of goal"' },
  { value: 5, format: '"0% $"0.0" %"' },
  { value: -5, format: '$0.00" USD";$-0.00" USD"' },
  { value: 0, format: '"Lot "0;("Lot "0)' },
];
const profiles = new Map([
  ['basic', basicCases],
  ['sections', sectionalCases],
  ['exponential', exponentialCases],
  ['affixes', affixCases],
  [
    'optional-decimals',
    [
      { value: 1, format: '0.##' },
      { value: 0, format: '0.##' },
      { value: 1.2, format: '0.##' },
      { value: 1.236, format: '0.##' },
      { value: 1.999, format: '0.##' },
      { value: -0.004, format: '0.##' },
      { value: 1, format: '$0.00##' },
      { value: 1234.567, format: '"Mass; "#,##0.0##" kg"' },
      { value: -1234.5, format: '0.0##;(#,##0.##" kg");"—"' },
      { value: 0, format: '0.0##;(#,##0.##" kg");"—"' },
      { value: 0.12, format: '0.##%' },
      { value: 0.12125, format: '0.0##%' },
    ],
  ],
  [
    'integer-padding',
    [
      { value: 42, format: '000000' },
      { value: 1234567, format: '000000' },
      { value: 0, format: '000000000000' },
      { value: -42, format: '000000' },
      { value: 9.995, format: '000.00' },
      { value: 1.25, format: '000.0##' },
      { value: 12, format: '000,000.##' },
      { value: 1234, format: '00,000' },
      { value: 12, format: '#,##000' },
      { value: 0.12, format: '000%' },
      { value: -42, format: '$000;($000);"None"' },
      { value: 0, format: '000;(000);"None"' },
      { value: -0.004, format: '000.##' },
    ],
  ],
  [
    'thousands-scaling',
    [
      { value: 1_234_500, format: '0.0," K"' },
      { value: 1_234_500, format: '#,##0.0," K"' },
      { value: 12_200_000, format: '0.0,,"M"' },
      { value: 12_200_000, format: '000.0,,"M"' },
      { value: 1_200_000_000, format: '0.0,,,"B"' },
      { value: 456.75, format: '0.00,%' },
      { value: 12_300, format: '0","' },
      { value: -540_000, format: '$#,##0.0," K";($#,##0.0," K");"—"' },
      { value: 0, format: '0.0," K";(0.0," K");"—"' },
      { value: 1_000_500, format: '0.000,,' },
      { value: 1_000_499.9999999999, format: '0.000,,' },
      { value: -1, format: '0.00,' },
    ],
  ],
]);
profiles.set('text-sections', [
  ...[12.5, -12.5, 0, '0042', 'Items; "quoted"'].map((value) => ({
    value,
    format: textSections,
  })),
  { value: '0042', format: '0;(0);0;@' },
  { value: '0042', format: '@' },
  { value: 12.5, format: '@' },
]);
profiles.set('fractions', [
  ...['# ?/?', '# ??/??', '# ???/???'].flatMap((format) =>
    [0, -0.25, 1.33, 0.99, Math.PI, 0.0625, 0.99999].map((value) => ({ value, format })),
  ),
  ...[0, -1.25, 0.03125, 0.98, 0.5].map((value) => ({ value, format: '# ?/16' })),
  { value: 0.25, format: '# ?/10' },
  { value: 0.125, format: '# ?/999' },
]);
const thresholds = '[>=1000000]0.0,," M";[>=1000]0.0," K";0.00;"ID; "@';
profiles.set('thresholds', [
  ...[0, 12.5, 999.999, 1000, 999999.999, 1_000_000, 12_345_678, -1000, '0042'].map((value) => ({
    value,
    format: thresholds,
  })),
  { value: -1200, format: '[<0](0.0," K");0.00' },
  { value: -1200, format: '[<=-1000](0.0," K");[>=1000]0.0," K";0.00' },
  { value: -0.25, format: '[<-.1]-0.0%;0%' },
  { value: -5, format: '[<>0]0.0;"None"' },
  { value: 0, format: '[=0]"None; yet";0.00;@' },
  { value: 5, format: '[>=1]"first";[>3]"second";0' },
  { value: 1000, format: '[>= 1E3]0.0," K";0' },
  { value: -5, format: '[>=1000]0.0," K"' },
  { value: 3, format: '[>=1000]0.0," K";[<0](0.0)' },
]);
const cases = profiles.get(profile);
if (!cases) throw new Error(`Unknown numeric profile: ${profile}`);
try {
  const results = [];
  for (const system of ['1900', '1904']) {
    const dir = join(work, system);
    mkdirSync(dir);
    const file = createWorkbookFile({
      sheets: [{ name: 'Numbers', rows: cases.length, columns: 1 }],
    });
    file.dateSystem = system;
    file.sheets[0].blocks = [
      {
        row: 0,
        column: 0,
        data: encodeFileCells(
          cases.map((item, row) => ({
            rowId: row,
            columnId: 0,
            input: {
              type: typeof item.value === 'string' ? 'string' : 'number',
              value: item.value,
            },
            numberFormat: item.format,
          })),
          new Map(),
        ),
      },
    ];
    const source = join(dir, 'source.xlsx');
    writeFileSync(
      source,
      XLSX.write(toSheetJS(file).workbook, { type: 'buffer', bookType: 'xlsx' }),
    );
    const log = execFileSync(
      'soffice',
      [
        `-env:UserInstallation=${pathToFileURL(join(work, 'profile')).href}`,
        '--headless',
        '--convert-to',
        'csv:Text - txt - csv (StarCalc):44,34,76,1',
        '--outdir',
        dir,
        source,
      ],
      { encoding: 'utf8', timeout: 120000 },
    ).trim();
    const csvPath = join(dir, 'source.csv'),
      rows = parseDelimited(readFileSync(csvPath, 'utf8'));
    const comparisons = cases.map((item, i) => ({
      ...item,
      opensheet: formatValue(item.value, item.format, system),
      reader: rows[i]?.[0] ?? null,
      agrees: rows[i]?.[0] === formatValue(item.value, item.format, system),
    }));
    copyFileSync(source, artifacts[`${system}xlsx`], constants.COPYFILE_EXCL);
    copyFileSync(csvPath, artifacts[`${system}csv`], constants.COPYFILE_EXCL);
    results.push({ system, comparisons, log });
  }
  const report = {
    date: new Date().toISOString(),
    profile,
    reader,
    provenance:
      'CC0 synthetic numeric-format cells exported through OpenSheet and SheetJS; display text independently produced by LibreOffice CSV conversion. Excel and visual layout not tested.',
    source: sourceFingerprint(),
    build: localBuildFingerprint(),
    results,
    artifacts: Object.fromEntries(
      Object.entries(artifacts).map(([key, path]) => [
        key,
        {
          file: basename(path),
          sha256: createHash('sha256').update(readFileSync(path)).digest('hex'),
        },
      ]),
    ),
  };
  writeFileSync(reportPath, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
  process.stdout.write(JSON.stringify({ reader, results }, null, 2) + '\n');
} finally {
  rmSync(work, { recursive: true, force: true });
}
