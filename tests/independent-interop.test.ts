import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { createWorkbook, FileReader, Workbook } from '@opensheetjs/core';
import {
  fromSheetJS,
  fromSheetJSWithRules,
  type SheetJSWorkbook,
} from '@opensheetjs/adapter-sheetjs';
import { encodeClipboardText } from '../packages/renderer/src/clipboard-text.js';
import { decodeWorkbookFile } from '../packages/core/src/file-codec.js';

it('pins independent Unicode and link-tooltip XLSX observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('xlsx-unicode-reader-2026-11-21.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  expect(report.sourceInspection.cells.slice(0, 4)).toEqual(['�', '�', '🙂', '_xfffe_']);
  expect(report.savedInspection.cells.slice(0, 4)).toEqual(
    report.sourceInspection.cells.slice(0, 4),
  );
  expect(report.sourceInspection.note).toBe('note�');
  expect(report.savedInspection.note).toBe('note�');
  expect(report.sourceInspection.tooltips).toEqual(['tip�', 'ordinary tip', 'tip🙂']);
  expect(report.savedInspection.tooltips).toEqual([null, null, null]);
  expect(report.adapterReport.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_UNPAIRED_SURROGATE_TEXT', count: 4 }),
      expect.objectContaining({ code: 'LINK_TOOLTIP_INTEROP', count: 3 }),
      expect.objectContaining({ code: 'XLSX_CONTROL_TEXT_INTEROP', count: 1 }),
    ]),
  );
});

it('pins Unicode link observations before and after an independent save', () => {
  const report = JSON.parse(
    readFileSync(new URL('xlsx-link-reader-2026-11-21.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  expect(report.sheetjs.baseline[0]).not.toBe(report.inputs[0]);
  expect(report.sheetjs.baseline[1]).not.toBe(report.inputs[1]);
  expect(report.sheetjs.candidate.slice(0, 2)).toEqual(
    report.inputs.slice(0, 2).map((value: string) => new URL(value).href),
  );
  expect(report.sheetjs.candidate.slice(2)).toEqual(report.inputs.slice(2));
  expect(report.sourceInspection.links[0].target).toContain('%C3%A9');
  expect(report.savedInspection.links[0].target).toContain('é');
  expect(report.savedInspection.links[1].target).toContain('用户');
  for (const inspection of [report.sourceInspection, report.savedInspection]) {
    for (let i = 0; i < report.inputs.length; i++) {
      const link = inspection.links[i];
      const target = link.target + (link.location === null ? '' : `#${link.location}`);
      expect(new URL(target).href).toBe(new URL(report.inputs[i]).href);
    }
  }
  const saved = XLSX.read(readFileSync(new URL(report.artifacts.saved.file, root)), {
    type: 'buffer',
    bookFiles: true,
  });
  const imported = fromSheetJS(saved);
  expect(imported.report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({
        code: 'XLSX_LINK_URL_UTF8_RESTORED',
        count: 2,
        address: 'A1',
        action: 'preserved',
      }),
    ]),
  );
  expect(imported.report.issues).not.toEqual(
    expect.arrayContaining([expect.objectContaining({ code: 'XLSX_LINK_URL_IMPORT_UNCERTAIN' })]),
  );
  const reader = new FileReader(imported.file);
  try {
    const sheetId = imported.file.sheets[0].id;
    for (let row = 0; row < 2; row++) {
      const actual = reader.getCell(sheetId, row, 0)?.link?.target;
      expect(new URL(actual!).href).toBe(new URL(report.inputs[row]).href);
    }
  } finally {
    reader.dispose();
  }
  expect(() => fromSheetJS(saved, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('pins independent frozen-pane export and LibreOffice round-trip evidence', () => {
  for (const name of [
    'xlsx-freeze-export-reader-2026-11-12.json',
    'xlsx-freeze-export-reader-2026-11-12-r2.json',
  ]) {
    const report = JSON.parse(readFileSync(new URL(name, root), 'utf8'));
    for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
      expect(
        createHash('sha256')
          .update(readFileSync(new URL(artifact.file, root)))
          .digest('hex'),
      ).toBe(artifact.sha256);
    const expected = [
      ['Rows', 'A5', 100],
      ['Columns', 'D1', 101],
      ["Both '中' &", 'C4', 102],
      ['Unfrozen', null, 103],
    ];
    for (const file of report.independent.files)
      expect(
        file.map((sheet: { name: string; freeze: string | null; value: number }) => [
          sheet.name,
          sheet.freeze,
          sheet.value,
        ]),
      ).toEqual(expected);
  }
});
const root = new URL('../benchmarks/', import.meta.url);
const manifest = JSON.parse(
  readFileSync(new URL('./fixtures/interop/manifest.json', import.meta.url), 'utf8'),
);
const evidence = JSON.parse(
  readFileSync(new URL('interop-reader-2026-10-23-type-probe.json', root), 'utf8'),
);

it('pins every indexed source and requires provenance, losses and an independent procedure', () => {
  const directory = new URL('./fixtures/interop/', import.meta.url);
  const ids = new Set<string>();
  expect(manifest.license).toBe('CC0-1.0');
  for (const entry of manifest.fixtures) {
    expect(ids.has(entry.id)).toBe(false);
    ids.add(entry.id);
    for (const key of [
      'id',
      'source',
      'sha256',
      'provenance',
      'expectedLoss',
      'independentProcedure',
      'evidence',
      'limitations',
    ]) {
      expect(entry[key], `${entry.id}: missing ${key}`).toEqual(expect.any(String));
      expect(entry[key].trim(), `${entry.id}: empty ${key}`).not.toBe('');
    }
    expect(existsSync(new URL(entry.evidence, directory)), `${entry.id}: missing evidence`).toBe(
      true,
    );
    expect(entry.features.length).toBeGreaterThan(0);
    expect(new Set(entry.features).size).toBe(entry.features.length);
    expect(Object.keys(entry.expectedValues).length).toBeGreaterThan(0);
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(entry.source, directory)))
        .digest('hex'),
    ).toBe(entry.sha256);
  }
});

it('maps each indexed XLSX scalar expectation to the actual source file', () => {
  const directory = new URL('./fixtures/interop/', import.meta.url);
  const entries = manifest.fixtures.filter((entry: { source: string }) =>
    entry.source.endsWith('.xlsx'),
  );
  expect(entries.length).toBeGreaterThan(0);
  for (const entry of entries) {
    const bytes = readFileSync(new URL(entry.source, directory));
    const workbook = XLSX.read(bytes, {
      type: 'buffer',
      cellNF: true,
      sheetStubs: true,
      bookFiles: true,
    });
    for (const [address, expected] of Object.entries(entry.expectedValues)) {
      const [sheet, cell] = address.split('!');
      expect(workbook.Sheets[sheet]?.[cell]?.v ?? null, `${entry.id}: ${address}`).toEqual(
        expected,
      );
    }
  }
});

type RuleSamples = {
  sheet: string;
  count: number;
  samples: Array<{ index: number } & Record<string, unknown>>;
};
type RetainedProfile = {
  id: string;
  source: string;
  sha256: string;
  evidence: string;
  evidenceFilesPath: string[];
  expectedValues: Record<string, unknown>;
  expectedRecoveredValues?: Record<string, unknown>;
  expectedBaseStyles?: Record<string, unknown>;
  expectedEffectiveStyles?: Record<string, unknown>;
  expectedLossTotals?: { approximated: number; dropped: number; blocked: number };
  expectedNumberFormats?: Record<string, string>;
  expectedDateSystem?: '1900' | '1904';
  expectedValidation?: RuleSamples[];
  expectedConditionalFormats?: RuleSamples[];
  expectedImportIssues: Array<{ code: string; action: string; count: number }>;
  strictImport: 'accepts' | 'rejects';
};

const retainedProfiles: RetainedProfile[] = manifest.fixtures.filter(
  (entry: Partial<RetainedProfile>) => entry.evidenceFilesPath !== undefined,
);

it.each(retainedProfiles)('pins independent reader artifacts for $id', (entry) => {
  const directory = new URL('./fixtures/interop/', import.meta.url);
  const evidenceUrl = new URL(entry.evidence, directory);
  let hashes: unknown = JSON.parse(readFileSync(evidenceUrl, 'utf8'));
  for (const key of entry.evidenceFilesPath) {
    if (!hashes || typeof hashes !== 'object' || !Object.hasOwn(hashes, key))
      throw new Error(`Missing evidence hash field ${key} in ${entry.evidence}`);
    hashes = (hashes as Record<string, unknown>)[key];
  }
  const source = new URL(entry.source, directory);
  if (typeof hashes !== 'string' && (!hashes || typeof hashes !== 'object'))
    throw new Error(`Invalid artifact hashes in ${entry.evidence}`);
  const artifacts =
    typeof hashes === 'string'
      ? [[source, hashes] as const]
      : Object.entries(hashes).map(([name, value]) => {
          const digest = typeof value === 'string' ? value : (value as { sha256: string }).sha256;
          return [new URL(name, evidenceUrl), digest] as const;
        });
  expect(artifacts.find(([url]) => url.href === source.href)?.[1]).toBe(entry.sha256);
  for (const [url, digest] of artifacts) {
    expect(digest, url.pathname).toMatch(/^[a-f\d]{64}$/);
    expect(createHash('sha256').update(readFileSync(url)).digest('hex'), url.pathname).toBe(digest);
  }
});

it.each(retainedProfiles)('enforces the indexed XLSX import contract for $id', async (entry) => {
  const bytes = readFileSync(
    new URL(entry.source, new URL('./fixtures/interop/', import.meta.url)),
  );
  const workbook = XLSX.read(bytes, { bookFiles: true, sheetStubs: true, cellNF: true });
  const { file, report } = fromSheetJSWithRules(workbook);
  const book = await createWorkbook();
  const locate = (key: string) => {
    const separator = key.lastIndexOf('!');
    const sheet = book.getSheets().find(({ name }) => name === key.slice(0, separator));
    if (!sheet) throw new Error(`Missing imported sheet for ${key}`);
    return { sheet, cell: key.slice(separator + 1) };
  };
  const getCell = (key: string) => {
    const { sheet, cell } = locate(key);
    const { r, c } = XLSX.utils.decode_cell(cell);
    return book.getCell(sheet.id, r, c);
  };
  try {
    await book.importJSON(file);
    for (const [key, expected] of Object.entries({
      ...entry.expectedValues,
      ...entry.expectedRecoveredValues,
    })) {
      const { sheet, cell } = locate(key);
      expect(await sheet.range(cell).getValues(), key).toEqual([[expected]]);
    }
    for (const [key, expected] of Object.entries(entry.expectedBaseStyles ?? {}))
      expect(book.getStyle((await getCell(key))?.styleId), key).toEqual(expected);
    for (const [key, expected] of Object.entries(entry.expectedEffectiveStyles ?? {})) {
      const { sheet, cell } = locate(key);
      expect(await sheet.getConditionalStyles(cell), key).toEqual([expected]);
    }
    for (const [key, expected] of Object.entries(entry.expectedNumberFormats ?? {}))
      expect((await getCell(key))?.numberFormat, key).toBe(expected);
    const saved = await book.toNativeJSON();
    if (entry.expectedDateSystem) expect(saved.dateSystem).toBe(entry.expectedDateSystem);
    for (const [key, groups] of [
      ['validation', entry.expectedValidation],
      ['conditionalFormats', entry.expectedConditionalFormats],
    ] as const) {
      for (const { sheet, count, samples } of groups ?? []) {
        const target = saved.sheets.find(({ name }) => name === sheet);
        if (!target) throw new Error(`Missing imported sheet ${sheet}`);
        const rules =
          key === 'validation'
            ? 'validation' in target && target.validation
            : 'conditionalFormats' in target && target.conditionalFormats;
        if (!Array.isArray(rules)) throw new Error(`Missing imported ${key} for ${sheet}`);
        expect(rules, sheet).toHaveLength(count);
        for (const { index, ...expected } of samples)
          expect(rules[index], `${sheet} ${key} rule ${index}`).toMatchObject(expected);
      }
    }
  } finally {
    await book.deleteStorage();
    await book.close();
  }
  if (entry.expectedLossTotals) expect(report.summary).toMatchObject(entry.expectedLossTotals);
  for (const issue of entry.expectedImportIssues)
    expect(report.issues).toContainEqual(expect.objectContaining(issue));
  const strict = () => fromSheetJSWithRules(workbook, { unsupported: 'strict' });
  if (entry.strictImport === 'accepts') expect(strict).not.toThrow();
  else {
    expect(entry.strictImport).toBe('rejects');
    const losses = entry.expectedImportIssues.filter(({ action }) => action !== 'preserved');
    expect(losses.length).toBeGreaterThan(0);
    expect(strict).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        details: expect.objectContaining({
          issues: expect.arrayContaining(losses.map((issue) => expect.objectContaining(issue))),
        }),
      }),
    );
  }
});

it.each([false, true])('accepts ordinary text in strict mode with bookSST=%s', (bookSST) => {
  const strings = [' leading\ntrailing ', 'literal <b> & <br/>', '"quoted" then\tTabbed'];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.aoa_to_sheet(strings.map((text) => [text])),
    'Text',
  );
  const source = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookSST }));
  expect(source.Sheets.Text.A1.h).toContain('<br/>');
  if (bookSST) expect(source.Sheets.Text.A1.r).toContain('xml:space="preserve"');
  const { file, report } = fromSheetJSWithRules(source, { unsupported: 'strict' });
  expect(report.summary).toMatchObject({ approximated: 0, dropped: 0, blocked: 0 });
  const reader = new FileReader(file);
  try {
    expect(strings.map((_, row) => reader.getCell(file.sheets[0].id, row, 0)?.input)).toEqual(
      strings.map((value) => ({ type: 'string', value })),
    );
  } finally {
    reader.dispose();
  }
});

it('reports run XML exposed without SheetJS HTML metadata', () => {
  const source = {
    SheetNames: ['Text'],
    Sheets: {
      Text: {
        '!ref': 'A1:A2',
        A1: { t: 's', v: ' plain ', r: '<x:t xml:space="preserve"> plain </x:t>' },
        A2: { t: 's', v: 'Bold', r: '<r><rPr><b/></rPr><t>Bold</t></r>' },
      },
    },
  };
  const { report } = fromSheetJS(source);
  expect(report.issues.filter(({ code }) => code === 'RICH_TEXT_FLATTENED')).toEqual([
    expect.objectContaining({ address: 'A2', count: 1 }),
  ]);
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

const richInlineSource = new URL('xlsx-text-runs-reader-2026-12-03/source.xlsx', root);
const worksheetPath = 'xl/worksheets/sheet1.xml';

it.each([false, true])('reports inline rich text with cellHTML disabled and dense=%s', (dense) => {
  const input = XLSX.read(readFileSync(richInlineSource), {
    bookFiles: true,
    cellHTML: false,
    dense,
  });
  const sheet = input.Sheets.Text;
  const cells = dense ? sheet['!data'] : undefined;
  expect((cells ? cells[2][0] : sheet.A3).h).toBeUndefined();
  expect((cells ? cells[2][0] : sheet.A3).r).toBeUndefined();
  const { file, report } = fromSheetJSWithRules(input);
  expect(report.issues.filter(({ feature }) => feature === 'rich-text')).toEqual([
    expect.objectContaining({ code: 'RICH_TEXT_FLATTENED', address: 'A3', count: 2 }),
  ]);
  expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
    expect.objectContaining({
      details: expect.objectContaining({
        issues: expect.arrayContaining([expect.objectContaining({ code: 'RICH_TEXT_FLATTENED' })]),
      }),
    }),
  );
  const reader = new FileReader(file);
  try {
    const [sheet] = file.sheets;
    expect(reader.getSheetById(sheet.id)!.range('A1:A5').getValues()).toEqual([
      ['ordinary <r> & text'],
      [' leading\ntrailing '],
      ['plain bold'],
      ['italic and text'],
      ['display <span> not markup'],
    ]);
  } finally {
    reader.dispose();
  }
});

it.each([
  ['duplicate address', (xml: string) => xml.replace('r="A4"', 'r="A3"')],
  ['rebound namespace', (xml: string) => xml.replaceAll('<rPr>', '<rPr xmlns="urn:other">')],
  ['oversized worksheet', (xml: string) => `<!--${'x'.repeat(4 * 1024 * 1024)}-->${xml}`],
])('reports uncertain inline runs instead of locating them for a %s', (_, edit) => {
  const source: SheetJSWorkbook = XLSX.read(readFileSync(richInlineSource), {
    bookFiles: true,
    cellHTML: false,
  });
  const part = source.files![worksheetPath];
  const xml = new TextDecoder().decode(part.content);
  const amended = edit(xml);
  expect(amended).not.toBe(xml);
  part.content = new TextEncoder().encode(amended);
  expect(
    fromSheetJS(source).report.issues.filter(({ feature }) => feature === 'rich-text'),
  ).toEqual([expect.objectContaining({ code: 'XLSX_RICH_TEXT_INSPECTION_INCOMPLETE', count: 1 })]);
});

it('reports a missing parsed inline cell as an incomplete inspection', () => {
  const source = XLSX.read(readFileSync(richInlineSource), { bookFiles: true, cellHTML: false });
  delete source.Sheets.Text.A3;
  expect(
    fromSheetJS(source).report.issues.filter(({ feature }) => feature === 'rich-text'),
  ).toEqual([
    expect.objectContaining({ code: 'RICH_TEXT_FLATTENED', address: 'A4', count: 1 }),
    expect.objectContaining({ code: 'XLSX_RICH_TEXT_INSPECTION_INCOMPLETE', count: 1 }),
  ]);
});

it('matches indexed annotation values and metadata against independent reader evidence', () => {
  const entry = manifest.fixtures.find((item: { id: string }) => item.id === 'empty-annotations');
  const report = JSON.parse(
    readFileSync(new URL(entry.evidence, new URL('./fixtures/interop/', import.meta.url)), 'utf8'),
  );
  expect(report.comparisons).toHaveLength(Object.keys(entry.expectedValues).length);
  for (const comparison of report.comparisons) {
    const key = `Annotations!${comparison.cell}`;
    for (const phase of ['emitted', 'reopened']) {
      const result = comparison[phase];
      expect(result.input.type === 'blank' ? null : result.input.value, `${key} ${phase}`).toEqual(
        entry.expectedValues[key],
      );
      expect({ note: result.note, link: result.link }, `${key} ${phase}`).toEqual(
        entry.expectedAnnotations[key],
      );
    }
  }
});

it('matches indexed error values against independent export and reader results', () => {
  const entry = manifest.fixtures.find((item: { id: string }) => item.id === 'error-values');
  const report = JSON.parse(
    readFileSync(new URL(entry.evidence, new URL('./fixtures/interop/', import.meta.url)), 'utf8'),
  );
  expect(report.assertions).toHaveLength(Object.keys(entry.expectedValues).length);
  for (const item of report.assertions) {
    const expected = entry.expectedValues[`Errors!${item.cell}`];
    expect(item.expected).toBe(expected);
    expect(item.saved).toBe(expected);
    expect(item.csv).toBe(expected);
    expect(item.agrees).toBe(true);
  }
});

it('separates indexed cell values from imported axis metadata', () => {
  const entry = manifest.fixtures.find((item: { id: string }) => item.id === 'axis-dimensions');
  const bytes = readFileSync(
    new URL(entry.source, new URL('./fixtures/interop/', import.meta.url)),
  );
  const imported = fromSheetJS(XLSX.read(bytes, { type: 'buffer', cellStyles: true }));
  const sheet = decodeWorkbookFile(imported.file).sheets[0];
  expect(sheet.rows[sheet.rowOrder[100]]).toEqual({
    size: entry.expectedAxis['Dimensions!row101'].sizePx,
    hidden: entry.expectedAxis['Dimensions!row101'].hidden,
  });
  expect(sheet.columns[sheet.columnOrder[20]]?.hidden).toBe(
    entry.expectedAxis['Dimensions!columnU'].hidden,
  );
  for (const code of entry.expectedImportIssueCodes)
    expect(imported.report.issues).toContainEqual(expect.objectContaining({ code }));
});

it('covers the required baseline interoperability feature families', () => {
  const covered = new Set(
    manifest.fixtures.flatMap((entry: { features: string[] }) => entry.features),
  );
  for (const feature of [
    'text-leading-zero',
    'number',
    'boolean',
    'spreadsheet-error-cells',
    'date-system-1900',
    'date-system-1904',
    'range-formula',
    'cross-sheet-formula',
    'percentage',
    'merge',
    'row-height',
    'column-width',
    'multiple-sheets',
    'data-validation-list',
    'conditional-format-formula',
    'workbook-scoped-defined-names',
    'worksheet-protection',
    'base-style-byte-export',
    'named-cell-style',
    'theme-color',
    'legacy-indexed-color',
    'thin-uniform-border',
    'same-sheet-conditional-expression',
    'conditional-text-predicates',
    'guarded-numeric-conditional',
    'data-validation-decimal',
    'data-validation-custom',
    'data-validation-text-length',
    'data-validation-date',
    'structured-table-parts',
    'worksheet-filter-criteria',
    'worksheet-sort-settings',
    'external-workbook-part',
    'ordinary-hyperlink',
    'cell-strikethrough',
    'conditional-strikethrough',
    'inline-rich-text',
    'raw-worksheet-text-recovery',
  ])
    expect(covered.has(feature), `missing ${feature}`).toBe(true);
});

it.each(['defined-names', 'defined-name-formulas'])(
  'checks indexed independent %s import and loss contract',
  (id) => {
    const entry = manifest.fixtures.find((item: { id: string }) => item.id === id);
    expect(entry).toBeDefined();
    const bytes = readFileSync(
      new URL(entry.source, new URL('./fixtures/interop/', import.meta.url)),
    );
    const workbook = XLSX.read(bytes, { type: 'buffer', bookFiles: true, sheetStubs: true });
    const result = fromSheetJS(workbook);
    const reader = new FileReader(result.file);
    try {
      for (const [key, expected] of Object.entries(entry.expectedValues)) {
        const [name, cell] = key.split('!');
        const sheet = result.file.sheets.find((item) => item.name === name)!;
        const { r, c } = XLSX.utils.decode_cell(cell);
        expect(reader.getCell(sheet.id, r, c)?.input).toEqual({ type: 'number', value: expected });
      }
      for (const [key, expression] of Object.entries(entry.expectedFormulaInputs ?? {})) {
        const [name, cell] = key.split('!');
        const sheet = result.file.sheets.find((item) => item.name === name)!;
        const { r, c } = XLSX.utils.decode_cell(cell);
        expect(reader.getCell(sheet.id, r, c)?.input).toEqual({ type: 'formula', expression });
      }
    } finally {
      reader.dispose();
    }
    for (const issue of entry.expectedImportIssues)
      expect(result.report.issues).toContainEqual(expect.objectContaining(issue));
    expect(() => fromSheetJS(workbook, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  },
);

it('checks the indexed independent worksheet-rule fixture and strict loss contract', () => {
  const entry = manifest.fixtures.find((item: { id: string }) => item.id === 'worksheet-rules');
  expect(entry).toBeDefined();
  const bytes = readFileSync(
    new URL(entry.source, new URL('./fixtures/interop/', import.meta.url)),
  );
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(entry.sha256);
  const workbook = XLSX.read(bytes, { type: 'buffer', bookFiles: true });
  const result = fromSheetJS(workbook);
  const reader = new FileReader(result.file);
  try {
    for (const [key, expected] of Object.entries(entry.expectedValues)) {
      const [name, cell] = key.split('!');
      const sheet = result.file.sheets.find((item) => item.name === name)!;
      const { r, c } = XLSX.utils.decode_cell(cell);
      expect(reader.getCell(sheet.id, r, c)?.input).toEqual({
        type: typeof expected === 'string' ? 'string' : 'number',
        value: expected,
      });
    }
  } finally {
    reader.dispose();
  }
  for (const issue of entry.expectedImportIssues)
    expect(result.report.issues).toContainEqual(expect.objectContaining(issue));
  expect(() => fromSheetJS(workbook, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  const withoutRawParts = { ...workbook, files: undefined };
  const incomplete = fromSheetJS(withoutRawParts).report.issues;
  for (const issue of entry.expectedImportIssues)
    expect(incomplete).not.toEqual(
      expect.arrayContaining([expect.objectContaining({ code: issue.code })]),
    );
});

it('pins independent long-formula recalculation observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-length-reader-2026-11-12.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  expect(report.sizesExcludingEquals).toEqual([8189, 8190, 8191, 8192, 8193, 16383]);
  expect(report.independent.files[1].map((cell: { cached: unknown }) => cell.cached)).toEqual([
    1,
    1,
    1,
    '#N/A',
    '#N/A',
    '#N/A',
  ]);
  expect(report.exportReport.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_FORMULA_LENGTH_INTEROP', address: 'A4', count: 3 }),
  );
});

it('pins independent number-format precedence and blank-link observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('number-format-precedence-2026-11-12.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  const [exported, saved] = report.independent.files;
  for (const cells of [exported, saved]) {
    expect(
      cells.slice(0, 2).map((cell: { value: number; format: string }) => [cell.value, cell.format]),
    ).toEqual([
      [0.25, '0%'],
      [0.25, '0.00'],
    ]);
    expect(cells[2].format).toBe('0.00');
  }
  expect(exported[2]).toMatchObject({
    value: 'https://example.com/',
    link: 'https://example.com/',
  });
  expect(saved[2]).toMatchObject({ value: null, link: null });
});

it('pins the independent unfrozen worksheet-view fixture', () => {
  const bytes = readFileSync(new URL('xlsx-unfrozen-view-openpyxl-2026-11-12.xlsx', root));
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(
    '2f792086133131519a50f5a08a57d5c96412cd3b391f3dc57feb4154401035e5',
  );
  const workbook = XLSX.read(bytes, { type: 'buffer', bookFiles: true });
  const result = fromSheetJS(workbook);
  expect(result.report.issues.map((issue) => issue.code)).toEqual(
    expect.arrayContaining(['WORKSHEET_SELECTION_DROPPED', 'WORKSHEET_ACTIVE_TAB_DROPPED']),
  );
});

it('pins independent literal XLSX escape text observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('xlsx-escape-reader-2026-11-12.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  }
  expect(report.libreOfficeCsv).toBe('_x0041_,_x005F_x0041_,_x0000_,_xZZZZ_\n');
  expect(report.sheetJS).toEqual({
    sheetNames: ['A'],
    cells: ['A', 'A', '\0', '_xZZZZ_'],
    note: 'note A',
    target: 'https://example.com/A',
  });
});

it('pins independent control-character XLSX reader observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('xlsx-control-reader-2026-11-12.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  }
  expect(report.libreOfficeCsv).toContain('before_x0000_after,before_x000d_after');
  expect(report.sheetJS.cells.slice(4)).toEqual(['before\0after', 'before\rafter']);
});

it('pins independent overflow-literal reader differences', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-reader-2026-11-11-nonfinite-1900.json', root), 'utf8'),
  );
  const fixture = readFileSync(
    new URL('./fixtures/formula-corpus-nonfinite-2026-11-11.txt', import.meta.url),
  );
  expect(createHash('sha256').update(fixture).digest('hex')).toBe(report.fixtureSha256);
  for (const [name, hash] of [
    [report.sourceWorkbook, report.sourceSha256],
    [report.recalculatedWorkbook, report.recalculatedSha256],
  ])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(name, root)))
        .digest('hex'),
    ).toBe(hash);
  const cases = report.observations.filter((entry: { tag: string }) =>
    entry.tag.startsWith('nonfinite-literal'),
  );
  expect(cases).toHaveLength(7);
  expect(cases.every((entry: { agrees: boolean }) => !entry.agrees)).toBe(true);
  expect(
    cases.every((entry: { readerFormula: string }) => entry.readerFormula.includes('INF')),
  ).toBe(true);
});

it('verifies Calc results for XLSX formulas with encoded overflow literals', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-reader-nonfinite-export-2026-12-05.json', root), 'utf8'),
  );
  for (const [name, hash] of [
    [report.sourceWorkbook, report.sourceSha256],
    [report.recalculatedWorkbook, report.recalculatedSha256],
  ])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(name, root)))
        .digest('hex'),
    ).toBe(hash);
  expect(report.observations).toHaveLength(7);
  expect(report.observations.map(({ actual }: { actual: unknown }) => actual)).toEqual([
    { error: '#NUM!' },
    { error: '#NUM!' },
    { error: '#NUM!' },
    { error: '#NUM!' },
    7,
    7,
    3,
  ]);
  expect(
    report.observations.every(
      ({ agrees, readerFormula }: { agrees: boolean; readerFormula: string }) =>
        agrees && readerFormula.includes('#NUM!'),
    ),
  ).toBe(true);
});

it('pins the independent 1904 date-boundary corpus and reader disagreements', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-reader-2026-11-12-1904-boundaries.json', root), 'utf8'),
  );
  const fixture = readFileSync(
    new URL('./fixtures/formula-corpus-1904-boundaries-2026-11-12.txt', import.meta.url),
  );
  expect(createHash('sha256').update(fixture).digest('hex')).toBe(report.fixtureSha256);
  for (const [name, hash] of [
    [report.sourceWorkbook, report.sourceSha256],
    [report.recalculatedWorkbook, report.recalculatedSha256],
  ])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(name, root)))
        .digest('hex'),
    ).toBe(hash);
  const observations = report.observations.filter(
    (entry: { agrees: boolean | null }) => entry.agrees !== null,
  );
  expect(observations).toHaveLength(30);
  expect(observations.filter((entry: { agrees: boolean }) => entry.agrees)).toHaveLength(28);
  expect(
    observations
      .filter((entry: { agrees: boolean }) => !entry.agrees)
      .map((entry: { expression: string; actual: unknown }) => [entry.expression, entry.actual]),
  ).toEqual([
    ['DATE(1903,12,31)', -1],
    ['YEAR(2957004)', 10000],
  ]);
});

it('pins separate AVERAGE direct and reference reader observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('average-coercion-reader-2026-11-11.json', root), 'utf8'),
  );
  for (const artifact of report.artifacts) {
    const bytes = readFileSync(new URL(artifact.name, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
  }
  expect(report.observations).toHaveLength(8);
  expect(report.observations.map((entry: { actual: unknown }) => entry.actual)).toEqual([
    1.5,
    1,
    { error: '#VALUE!' },
    { error: '#VALUE!' },
    { error: '#VALUE!' },
    1.5,
    2,
    1,
  ]);
  const saved = report.artifacts.find((artifact: { name: string }) =>
    artifact.name.endsWith('.recalculated.xlsx'),
  );
  const workbook = XLSX.read(readFileSync(new URL(saved.name, root)), {
    type: 'buffer',
    cellFormula: true,
  });
  expect(workbook.Sheets.Data.B1.v).toBe(1.5);
  expect(workbook.Sheets.Data.B6.v).toBe(1.5);
});

it('pins independent AVERAGE invalid-text observations', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-reader-2026-11-11-average-1900.json', root), 'utf8'),
  );
  const fixture = readFileSync(
    new URL('./fixtures/formula-corpus-average-2026-11-11.txt', import.meta.url),
  );
  expect(createHash('sha256').update(fixture).digest('hex')).toBe(report.fixtureSha256);
  for (const [name, hash] of [
    [report.sourceWorkbook, report.sourceSha256],
    [report.recalculatedWorkbook, report.recalculatedSha256],
  ])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(name, root)))
        .digest('hex'),
    ).toBe(hash);
  const cases = report.observations.filter((entry: { tag: string }) =>
    entry.tag.startsWith('average-'),
  );
  expect(cases).toHaveLength(3);
  expect(cases.every((entry: { agrees: boolean }) => entry.agrees)).toBe(true);
});

it('pins independent MIN/MAX coercion observations and reader disagreements', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-reader-2026-11-11-minmax-1900.json', root), 'utf8'),
  );
  const fixture = readFileSync(
    new URL('./fixtures/formula-corpus-minmax-2026-11-11.txt', import.meta.url),
  );
  expect(createHash('sha256').update(fixture).digest('hex')).toBe(report.fixtureSha256);
  for (const [name, hash] of [
    [report.sourceWorkbook, report.sourceSha256],
    [report.recalculatedWorkbook, report.recalculatedSha256],
  ]) {
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(name, root)))
        .digest('hex'),
    ).toBe(hash);
  }
  const cases = report.observations.filter((entry: { tag: string }) =>
    [
      'direct-boolean',
      'direct-numeric-text',
      'direct-nonnumeric-text',
      'direct-empty-text',
      'referenced-boolean',
      'referenced-numeric-text',
      'computed-boolean',
    ].includes(entry.tag),
  );
  expect(cases).toHaveLength(10);
  expect(
    cases
      .filter((entry: { agrees: boolean }) => !entry.agrees)
      .map((entry: { expression: string }) => entry.expression),
  ).toEqual(['MIN("7",9)', 'MIN(A1,2)', 'MAX("7",2)']);
});

it('pins independent SUM coercion observations and reader disagreements', () => {
  const report = JSON.parse(
    readFileSync(new URL('formula-reader-2026-11-11-sum-1900.json', root), 'utf8'),
  );
  const fixture = readFileSync(
    new URL('./fixtures/formula-corpus-sum-2026-11-11.txt', import.meta.url),
  );
  expect(createHash('sha256').update(fixture).digest('hex')).toBe(report.fixtureSha256);
  for (const [name, hash] of [
    [report.sourceWorkbook, report.sourceSha256],
    [report.recalculatedWorkbook, report.recalculatedSha256],
  ])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(name, root)))
        .digest('hex'),
    ).toBe(hash);
  const cases = report.observations.filter((entry: { tag: string }) =>
    entry.tag.startsWith('sum-'),
  );
  expect(cases).toHaveLength(7);
  expect(
    cases
      .filter((entry: { agrees: boolean }) => !entry.agrees)
      .map((entry: { expression: string }) => entry.expression),
  ).toEqual(['SUM("5",15,TRUE)', 'SUM("  +1.25e2  ",2)', 'SUM(A1,A2,2)']);
});

it('pins the independently recalculated deep-formula XLSX observation', () => {
  const report = JSON.parse(
    readFileSync(new URL('xlsx-limit-reader-2026-11-11.json', root), 'utf8'),
  );
  for (const artifact of report.artifacts) {
    const bytes = readFileSync(new URL(artifact.name, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
  }
  expect(report.agrees).toBe(true);
  expect(report.report.issues).toContainEqual(
    expect.objectContaining({ code: 'RECALC_REQUIRED', count: 129 }),
  );
  expect(report.observations).toHaveLength(130);
  for (const [index, cell] of report.observations.entries()) expect(cell.value).toBe(index + 1);
  const saved = report.artifacts.find((entry: { name: string }) =>
    entry.name.endsWith('.recalculated.xlsx'),
  );
  const workbook = XLSX.read(readFileSync(new URL(saved.name, root)), {
    type: 'buffer',
    cellFormula: true,
  });
  expect(workbook.Sheets.Data.A130).toMatchObject({ f: 'A129+1', v: 130 });
});

it('pins the independent TSV file conversion observation without asserting clipboard behavior', () => {
  const report = JSON.parse(
    readFileSync(new URL('clipboard-text-reader-2026-11-11.json', root), 'utf8'),
  );
  for (const entry of report.cases) {
    for (const artifact of entry.artifacts) {
      const bytes = readFileSync(new URL(artifact.name, root));
      expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
    }
    const xlsx = entry.artifacts.find((artifact: { name: string }) =>
      artifact.name.endsWith('.xlsx'),
    );
    const workbook = XLSX.read(readFileSync(new URL(xlsx.name, root)), { type: 'buffer' });
    expect(workbook.Sheets[workbook.SheetNames[0]]['!ref']).toBe(entry.range);
  }
  const blank = report.cases.find((entry: { name: string }) => entry.name === 'blank');
  const control = report.cases.find((entry: { name: string }) => entry.name === 'control');
  expect(blank.inputText).toBe(encodeClipboardText([['first'], [''], ['']]));
  expect(blank).toMatchObject({ range: 'A1', csvText: 'first\n' });
  expect(control).toMatchObject({ range: 'A1:A3', csvText: 'first\n\nlast\n' });
});

it('pins blank-link output and independent reader round-trip loss', () => {
  const report = JSON.parse(
    readFileSync(new URL('annotation-interop-2026-11-11-blank-links.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    const bytes = readFileSync(new URL(artifact.file, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
  }
  for (const cell of ['A6', 'A7']) {
    const comparison = report.comparisons.find((entry: { cell: string }) => entry.cell === cell);
    expect(comparison.agrees).toBe(false);
    expect(comparison.emitted).toMatchObject({
      input: { type: 'blank' },
      link: { target: 'https://example.com/' },
    });
    expect(comparison.reopened).toMatchObject({ input: { type: 'blank' }, link: null });
  }
});

it('pins empty-text export and independent save behavior', async () => {
  const report = JSON.parse(
    readFileSync(new URL('empty-text-interop-2026-11-11.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    const bytes = readFileSync(new URL(artifact.file, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
  }
  expect(report.strictCode).toBe('UNSUPPORTED_FEATURE');
  expect(report.exportReport.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'EMPTY_TEXT_INTEROP', count: 1, address: 'A1' }),
    ]),
  );
  expect(report.before.emptyCell).toMatchObject({ t: 's', v: '' });
  expect(report.after.emptyCell).toBeNull();
  expect(report.after.countFormula).toMatchObject({ f: 'COUNTA(A1:A2)', v: 1 });
  const saved = readFileSync(new URL(report.artifacts.saved.file, root));
  const imported = fromSheetJS(XLSX.read(saved, { type: 'buffer' }));
  const book = await new Workbook(imported.file).ready();
  try {
    const sheet = book.getSheets()[0];
    expect(await sheet.range('A1:A2').getValues()).toEqual([[null], ['x']]);
    expect(await sheet.range('B1').getValues()).toEqual([[1]]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('pins independently produced workbook evidence and keeps known differences explicit', () => {
  const fixtureSource = readFileSync(new URL('./fixtures/interop/basic.fods', import.meta.url));
  expect(createHash('sha256').update(fixtureSource).digest('hex')).toBe(evidence.sourceSha256);
  for (const artifact of Object.values(evidence.artifacts) as { file: string; sha256: string }[]) {
    const bytes = readFileSync(new URL(artifact.file, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
  }
  expect(
    evidence.assertions
      .filter((entry: { agrees: boolean }) => !entry.agrees)
      .map((entry: { cell: string }) => entry.cell),
  ).toEqual(['Data!C1', 'Data!G1']);
  expect(evidence.reopened.cells['Data!C1']).toMatchObject({ formula: 'TRUE()', value: 1 });
  expect(evidence.reopened.cells['Data!G1'].value).toBe(8);
  for (const snapshot of [evidence.authored, evidence.reopened]) {
    expect(snapshot.sheetNames).toEqual(['Data', 'Other']);
    expect(snapshot.cells['Data!C2']).toMatchObject({
      note: 'Public note',
      link: 'https://example.com/source',
    });
    expect(snapshot.merges).toEqual([{ s: { r: 2, c: 0 }, e: { r: 2, c: 1 } }]);
    expect(snapshot.rows[0].hpt).toBe(32);
    expect(snapshot.rows[3].hidden).toBe(true);
  }
});

it('imports LibreOffice-authored types, notes, formats and recalculates supported formulas after edits', async () => {
  const bytes = readFileSync(new URL(evidence.artifacts.authored.file, root));
  const source = XLSX.read(bytes, { type: 'buffer', cellStyles: true, cellNF: true, xlfn: true });
  for (const [key, expected] of Object.entries(manifest.fixtures[0].expectedValues)) {
    const [sheet, cell] = key.split('!');
    expect(source.Sheets[sheet][cell].v, key).toEqual(expected);
  }
  const imported = fromSheetJS(source);
  for (const code of manifest.fixtures[0].expectedImportIssueCodes)
    expect(
      imported.report.issues.some((issue) => issue.code === code),
      code,
    ).toBe(true);
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow();
  const book = await new Workbook(imported.file).ready();
  try {
    const sheet = book.getSheets()[0];
    expect(await sheet.range('A1:C1').getValues()).toEqual([['0001', 42, true]]);
    expect(await sheet.range('D1:E1').getDisplayValues()).toEqual([['2024-01-02', '12.5%']]);
    expect(await sheet.range('C2').getNotes()).toEqual([['Public note']]);
    expect((await sheet.range('C2').getLinks())[0][0]?.target).toBe('https://example.com/source');
    expect(await sheet.range('G1').getValues()).toEqual([[4]]);
    await sheet.range('B2').setValues([[9]]);
    expect(await sheet.range('F1').getValues()).toEqual([[51]]);
    expect(await book.getSheets()[1].range('A1').getValues()).toEqual([[84]]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('pins LibreOffice error-cell evidence and reimports the saved workbook', async () => {
  const report = JSON.parse(
    readFileSync(new URL('error-interop-2026-10-31-verified.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  }
  expect(report.assertions.map((entry: { agrees: boolean }) => entry.agrees)).toEqual([
    true,
    true,
    true,
    true,
  ]);
  expect(report.strictCode).toBe('UNSUPPORTED_FEATURE');
  expect(report.exportReport.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'ERROR_CODE_APPROXIMATED', count: 2 }),
    ]),
  );
  const saved = readFileSync(new URL(report.artifacts.saved.file, root));
  const imported = fromSheetJS(XLSX.read(saved, { type: 'buffer' }));
  const book = await new Workbook(imported.file).ready();
  try {
    expect(await book.getSheets()[0].range('A1:A4').getValues()).toEqual([
      [{ error: '#DIV/0!' }],
      [{ error: '#N/A' }],
      [{ error: '#VALUE!' }],
      [{ error: '#VALUE!' }],
    ]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('pins LibreOffice annotation round-trip evidence including empty notes', async () => {
  const report = JSON.parse(
    readFileSync(new URL('annotation-interop-2026-10-31.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  }
  expect(report.comparisons.map((entry: { agrees: boolean }) => entry.agrees)).toEqual([
    true,
    true,
    true,
    true,
    true,
  ]);
  expect(report.strictCode).toBe('UNSUPPORTED_FEATURE');
  expect(report.exportReport.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'EMPTY_LINK_TOOLTIP_DROPPED', address: 'A5' }),
    ]),
  );
  const saved = XLSX.read(readFileSync(new URL(report.artifacts.saved.file, root)), {
    type: 'buffer',
    sheetStubs: true,
  });
  const book = await new Workbook(fromSheetJS(saved).file).ready();
  try {
    const sheet = book.getSheets()[0];
    expect(await sheet.range('A1:A4').getNotes()).toEqual([[''], [''], ['hello'], ['hello']]);
    expect(await sheet.range('A1:A4').getValues()).toEqual([['value'], [null], ['value'], [null]]);
    expect(await sheet.range('A5').getLinks()).toEqual([[{ target: 'https://example.com/' }]]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('pins independently read range links before and after LibreOffice save', () => {
  const report = JSON.parse(
    readFileSync(new URL('xlsx-range-link-reader-2026-11-21.json', root), 'utf8'),
  );
  expect(report.before.rawRefs).toEqual(['A1:A3']);
  expect(report.after.rawRefs).toEqual(['A1', 'A2', 'A3']);
  for (const [index, artifact] of (
    Object.values(report.artifacts) as { file: string; sha256: string }[]
  ).entries()) {
    const bytes = readFileSync(new URL(artifact.file, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
    const result = fromSheetJS(
      XLSX.read(bytes, { type: 'buffer', bookFiles: true, cellHTML: false }),
    );
    expect(result.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_LINK_URL_UTF8_RESTORED', count: 3 }),
    );
    const reader = new FileReader(result.file);
    try {
      for (let row = 0; row < 3; row++)
        expect(reader.getCell(result.file.sheets[0].id, row, 0)?.link?.target).toBe(
          'https://example.com/路径#片段',
        );
    } finally {
      reader.dispose();
    }
    const inspection = index === 0 ? report.before : report.after;
    expect(inspection.cells.map((cell: { value: string }) => cell.value)).toEqual([
      'one',
      'two',
      'three',
    ]);
  }
});

it('pins chart and image loss across the independent reader save', () => {
  const entry = manifest.fixtures.find((item: { id: string }) => item.id === 'chart-and-image');
  const report = JSON.parse(
    readFileSync(new URL(entry.evidence, new URL('./fixtures/interop/', import.meta.url)), 'utf8'),
  );
  for (const phase of ['before', 'after']) {
    expect(report[phase].values).toEqual([
      ['Sales', 5],
      ['Costs', 3],
    ]);
    expect(report[phase]).toMatchObject({ charts: 1, images: 1 });
  }
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    const bytes = readFileSync(new URL(artifact.file, root));
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(artifact.sha256);
    const workbook = XLSX.read(bytes, { type: 'buffer', bookFiles: true, sheetStubs: true });
    const result = fromSheetJS(workbook);
    for (const issue of entry.expectedImportIssues)
      expect(result.report.issues).toContainEqual(expect.objectContaining(issue));
    expect(() => fromSheetJS(workbook, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const reader = new FileReader(result.file);
    try {
      const sheet = result.file.sheets[0];
      expect(reader.getCell(sheet.id, 0, 1)?.input).toEqual({ type: 'number', value: 5 });
      expect(reader.getCell(sheet.id, 1, 1)?.input).toEqual({ type: 'number', value: 3 });
    } finally {
      reader.dispose();
    }
    const uninspected = fromSheetJS({ ...workbook, files: undefined }).report;
    expect(
      uninspected.issues.some((issue) =>
        entry.expectedImportIssues.some(
          (expected: { code: string }) => expected.code === issue.code,
        ),
      ),
    ).toBe(false);
  }
});
