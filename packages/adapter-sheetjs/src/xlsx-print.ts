import {
  checkPrintAxisBounds,
  columnIndex,
  columnName,
  parseRange,
  printCellErrorsSchema,
  printFirstPageNumberSchema,
  printPageLimitsSchema,
  type PrintSettings,
} from '@opensheetjs/core';
import type { XlsxName } from './defined-name-mapping.js';
import { writePrintText, type PrintBandName } from './xlsx-print-text.js';

const paperByCode = { '1': 'letter', '9': 'A4', '11': 'A5' } as const;
const codeByPaper = { letter: 1, A4: 9, A5: 11 } as const;
const areaName = '_xlnm.Print_Area';
const titlesName = '_xlnm.Print_Titles';
export type PrintNameKind = 'area' | 'titles';
type Fields = ReadonlyMap<string, string>;
export type WorksheetPrintSource = {
  pageSetup?: Fields;
  pageSetupProperties?: Fields;
  pageMargins?: Fields;
  printOptions?: Fields;
  headerFooter?: { fields: Fields; bands: Partial<Record<PrintBandName, string>> };
  rowBreaks?: { fields: Fields; entries: Fields[] };
  colBreaks?: { fields: Fields; entries: Fields[] };
};

export function importPrintMargins(fields: Fields | undefined): PrintSettings['margins'] {
  if (!fields || fields.size !== 6) return;
  const read = (key: string) => {
    const text = fields.get(key)?.trim();
    if (!text || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return NaN;
    const value = Number(text);
    return value === 0 ? 0 : value;
  };
  const top = read('top');
  const right = read('right');
  const bottom = read('bottom');
  const left = read('left');
  const header = read('header');
  const footer = read('footer');
  if (
    ![top, right, bottom, left, header, footer].every(
      (value) => Number.isFinite(value) && value >= 0,
    )
  )
    return;
  return { top, right, bottom, left, ...(header && { header }), ...(footer && { footer }) };
}

export const printNameKind = (name: string): PrintNameKind | undefined =>
  name.toLowerCase() === areaName.toLowerCase()
    ? 'area'
    : name.toLowerCase() === titlesName.toLowerCase()
      ? 'titles'
      : undefined;

const sheetQualifier = (name: string) => `'${name.replaceAll("'", "''")}'!`;
const cell = (row: number, col: number) => `$${columnName(col)}$${row + 1}`;

export function printDefinedNames(
  settings: PrintSettings,
  sheet: string,
  index: number,
): XlsxName[] {
  const result: XlsxName[] = [];
  const prefix = sheetQualifier(sheet);
  if (settings.range) {
    const { startRow, startColumn, endRow, endColumn } = settings.range;
    result.push({
      Name: areaName,
      Sheet: index,
      Ref: `${prefix}${cell(startRow, startColumn)}:${cell(endRow - 1, endColumn - 1)}`,
    });
  }
  const titles: string[] = [];
  if (settings.repeatRows) {
    const [start, end] = settings.repeatRows;
    titles.push(`${prefix}$${start + 1}:$${end}`);
  }
  if (settings.repeatColumns) {
    const [start, end] = settings.repeatColumns;
    titles.push(`${prefix}$${columnName(start)}:$${columnName(end - 1)}`);
  }
  if (titles.length) result.push({ Name: titlesName, Sheet: index, Ref: titles.join(',') });
  return result;
}

type RawName = { name: string; scope: number | null; ref: string; callable: boolean };

export function printNamesForSheet(
  sheet: string,
  index: number,
  parsed: readonly XlsxName[],
  raw: readonly RawName[] | undefined,
) {
  const verified = (kind: PrintNameKind, limit = 1) => {
    const inputs = parsed.filter(
      ({ Name, Sheet }) => Sheet === index && printNameKind(Name) === kind,
    );
    const originals = raw?.filter(
      ({ name, scope }) => scope === index && printNameKind(name) === kind,
    );
    if (
      inputs.length === 0 ||
      inputs.length > limit ||
      inputs.length !== originals?.length ||
      originals.some(({ callable }) => callable)
    )
      return [];
    const refs: string[] = [];
    for (const { Ref } of inputs) {
      if (typeof Ref !== 'string' || Ref.length > 512) return [];
      refs.push(Ref);
    }
    const expected = originals.map(({ ref }) => ref).sort();
    if (refs.sort().some((ref, i) => ref !== expected[i])) return [];
    return refs.map((ref) => ref.trim().replace(/^=/, ''));
  };
  const qualified = (ref: string) => {
    const prefix = /^('(?:[^']|'')+'|[A-Za-z_][\w.]*)!/.exec(ref);
    if (!prefix) return;
    const name = prefix[1].startsWith("'")
      ? prefix[1].slice(1, -1).replaceAll("''", "'")
      : prefix[1];
    if (name.toUpperCase() === sheet.toUpperCase()) return ref.slice(prefix[0].length);
  };

  const settings: PrintSettings = {};
  const [area] = verified('area');
  const target = area && qualified(area);
  if (target && /^\$[A-Z]{1,3}\$[1-9]\d{0,5}(?::\$[A-Z]{1,3}\$[1-9]\d{0,5})?$/i.test(target)) {
    try {
      settings.range = parseRange(target);
    } catch {
      // An XLSX may name a larger print rectangle than OpenSheet can store.
    }
  }
  const range = settings.range;
  const parseTitles = (titles: string) => {
    if (!range) return;
    const spans: Pick<PrintSettings, 'repeatRows' | 'repeatColumns'> = {};
    let remaining = titles;
    for (let i = 0; i < 2; i++) {
      const span = qualified(remaining);
      if (!span) break;
      const rows = /^\$([1-9]\d{0,5}):\$([1-9]\d{0,5})(,|$)/.exec(span);
      const columns = /^\$([A-Z]{1,3}):\$([A-Z]{1,3})(,|$)/i.exec(span);
      try {
        if (rows && !spans.repeatRows) {
          spans.repeatRows = [Number(rows[1]) - 1, Number(rows[2])];
          checkPrintAxisBounds(range.startRow, range.endRow, spans.repeatRows, undefined);
        } else if (columns && !spans.repeatColumns) {
          spans.repeatColumns = [columnIndex(columns[1]), columnIndex(columns[2]) + 1];
          checkPrintAxisBounds(range.startColumn, range.endColumn, spans.repeatColumns, undefined);
        } else break;
      } catch {
        break;
      }
      const matched = (rows ?? columns)![0];
      if (span.length === matched.length && !matched.endsWith(',')) return spans;
      remaining = span.slice(matched.length);
    }
  };
  const titleRefs = verified('titles', 2);
  const [firstTitles, secondTitles] = titleRefs.map(parseTitles);
  // Calc can emit the same pair twice with the axes reversed.
  if (
    firstTitles &&
    (titleRefs.length === 1 ||
      (firstTitles.repeatRows?.every((value, i) => value === secondTitles?.repeatRows?.[i]) &&
        firstTitles.repeatColumns?.every((value, i) => value === secondTitles?.repeatColumns?.[i])))
  )
    Object.assign(settings, firstTitles);
  return settings;
}

const isTrue = (value: string | undefined) => value === '1' || value === 'true';
const isFalse = (value: string | undefined) => value === '0' || value === 'false';
const printOptionFields = [
  'gridLines',
  'gridLinesSet',
  'headings',
  'horizontalCentered',
  'verticalCentered',
];

export function importPrintOptions(fields: Fields | undefined): PrintSettings['appearance'] {
  if (
    !fields ||
    [...fields].some(
      ([name, value]) => !printOptionFields.includes(name) || (!isTrue(value) && !isFalse(value)),
    )
  )
    return;
  return {
    gridLines: isTrue(fields.get('gridLines')) && !isFalse(fields.get('gridLinesSet')),
    headings: isTrue(fields.get('headings')),
    horizontalCentered: isTrue(fields.get('horizontalCentered')),
    verticalCentered: isTrue(fields.get('verticalCentered')),
  };
}

const integer = (value: string | undefined) =>
  value !== undefined && /^(?:0|[1-9]\d{0,6})$/.test(value) ? Number(value) : undefined;

export function importPrintSetup(source: WorksheetPrintSource, settings: PrintSettings) {
  const fields = source.pageSetup ?? new Map<string, string>();
  const properties = source.pageSetupProperties ?? new Map<string, string>();
  const fit = properties.get('fitToPage');
  const paper = fields.get('paperSize');
  const orientation = fields.get('orientation');
  const pageOrder = fields.get('pageOrder');
  if (pageOrder === 'overThenDown' || pageOrder === 'downThenOver') settings.pageOrder = pageOrder;
  const cellErrors = printCellErrorsSchema.optional().safeParse(fields.get('errors')?.trim());
  if (cellErrors.success && cellErrors.data !== undefined) settings.cellErrors = cellErrors.data;
  const blackAndWhite = fields.get('blackAndWhite')?.trim();
  if (isTrue(blackAndWhite) || isFalse(blackAndWhite))
    settings.blackAndWhite = isTrue(blackAndWhite);
  const useFirstPageNumber = fields.get('useFirstPageNumber')?.trim();
  const rawFirstPage = fields.get('firstPageNumber')?.trim();
  const firstPage = printFirstPageNumberSchema.safeParse(
    rawFirstPage === undefined ? 1 : /^\+?\d+$/.test(rawFirstPage) ? Number(rawFirstPage) : NaN,
  );
  if (isTrue(useFirstPageNumber) && firstPage.success) settings.firstPageNumber = firstPage.data;
  const scale = integer(fields.get('scale'));
  const printerDefaults = fields.get('usePrinterDefaults');
  if (
    (printerDefaults !== undefined && !isFalse(printerDefaults)) ||
    fields.has('r:id') ||
    fields.has('paperHeight') ||
    fields.has('paperWidth') ||
    fields.has('paperUnits')
  )
    return false;
  if (source.pageSetup && pageOrder === undefined) settings.pageOrder = 'downThenOver';
  if (paper && Object.hasOwn(paperByCode, paper))
    settings.paper = paperByCode[paper as keyof typeof paperByCode];
  if (orientation === 'landscape' || orientation === 'portrait') settings.orientation = orientation;
  const width = fields.get('fitToWidth');
  const height = fields.get('fitToHeight');
  const fitWidth = integer(width?.trim() ?? '1');
  const fitHeight = integer(height?.trim() ?? '1');
  if (isTrue(fit)) {
    if (fitWidth === 1 && fitHeight === 1) settings.scale = 'fit-page';
    else if (fitWidth === 1 && fitHeight === 0) settings.scale = 'fit-width';
    else if (fitWidth === 0 && fitHeight === 1) settings.scale = 'fit-height';
    else {
      const limits = printPageLimitsSchema.safeParse({ pagesWide: fitWidth, pagesTall: fitHeight });
      if (limits.success) settings.scale = limits.data;
    }
  }
  const fitScale = settings.scale !== undefined;
  if (
    (isFalse(fit) || (fit === undefined && width === undefined && height === undefined)) &&
    scale !== undefined &&
    scale >= 60 &&
    scale <= 150
  )
    settings.scale = scale;

  return (
    (paper === undefined || settings.paper !== undefined) &&
    (orientation === undefined ||
      orientation === 'default' ||
      settings.orientation !== undefined) &&
    firstPage.success &&
    cellErrors.success &&
    (blackAndWhite === undefined || settings.blackAndWhite !== undefined) &&
    (useFirstPageNumber === undefined ||
      isTrue(useFirstPageNumber) ||
      isFalse(useFirstPageNumber)) &&
    (!fields.has('scale') || settings.scale !== undefined) &&
    (fit === undefined || isFalse(fit) || fitScale) &&
    ((width === undefined && height === undefined) || isFalse(fit) || fitScale) &&
    [...properties.keys()].every((key) => key === 'fitToPage') &&
    [...fields.keys()].every(
      (key) =>
        [
          'paperSize',
          'orientation',
          'errors',
          'blackAndWhite',
          'scale',
          'fitToWidth',
          'fitToHeight',
          'usePrinterDefaults',
          'firstPageNumber',
          'useFirstPageNumber',
        ].includes(key) ||
        (key === 'pageOrder' && settings.pageOrder !== undefined),
    )
  );
}

export function importPrintBreaks(source: WorksheetPrintSource, settings: PrintSettings) {
  const { range } = settings;
  if (!range) return false;
  let complete = true;
  for (const axis of ['row', 'column'] as const) {
    const row = axis === 'row';
    const group = row ? source.rowBreaks : source.colBreaks;
    if (!group) continue;
    const { entries, fields } = group;
    const count = String(entries.length);
    const values = entries.map((entry) => {
      const max = integer(entry.get('max'));
      return isTrue(entry.get('man')) &&
        (entry.get('min') ?? '0') === '0' &&
        max !== undefined &&
        max >= (row ? range.endColumn : range.endRow) - 1 &&
        [...entry.keys()].every((key) => ['id', 'min', 'max', 'man'].includes(key))
        ? integer(entry.get('id'))
        : undefined;
    });
    if (
      entries.length > 200 ||
      (fields.get('count') ?? count) !== count ||
      (fields.get('manualBreakCount') ?? count) !== count ||
      [...fields.keys()].some((key) => key !== 'count' && key !== 'manualBreakCount') ||
      values.some((value) => value === undefined) ||
      new Set(values).size !== values.length
    ) {
      complete = false;
      continue;
    }
    const breaks = (values as number[]).sort((a, b) => a - b);
    try {
      if (row) {
        checkPrintAxisBounds(range.startRow, range.endRow, settings.repeatRows, breaks);
        if (breaks.length) settings.rowBreaks = breaks;
      } else {
        checkPrintAxisBounds(range.startColumn, range.endColumn, settings.repeatColumns, breaks);
        if (breaks.length) settings.columnBreaks = breaks;
      }
    } catch {
      complete = false;
    }
  }
  return complete && Boolean(source.rowBreaks || source.colBreaks);
}

export function hasPrintWorksheetSettings(settings: PrintSettings) {
  return (
    settings.paper !== undefined ||
    settings.orientation !== undefined ||
    settings.pageOrder !== undefined ||
    settings.firstPageNumber !== undefined ||
    settings.cellErrors !== undefined ||
    settings.blackAndWhite !== undefined ||
    settings.appearance !== undefined ||
    settings.headerFooter !== undefined ||
    settings.scale !== undefined ||
    Boolean(settings.rowBreaks?.length || settings.columnBreaks?.length)
  );
}

export function patchWorksheetPrint(xml: string, settings: PrintSettings) {
  const {
    paper,
    orientation,
    pageOrder = 'overThenDown',
    firstPageNumber,
    cellErrors,
    blackAndWhite,
    appearance,
    headerFooter,
    scale,
    rowBreaks,
    columnBreaks,
  } = settings;
  const fit = scale !== undefined && typeof scale !== 'number';
  const pagesWide = typeof scale === 'object' ? scale.pagesWide : Number(scale !== 'fit-height');
  const pagesTall = typeof scale === 'object' ? scale.pagesTall : Number(scale !== 'fit-width');
  const setup = [
    paper && `paperSize="${codeByPaper[paper]}"`,
    orientation && `orientation="${orientation}"`,
    firstPageNumber !== undefined && `firstPageNumber="${firstPageNumber}" useFirstPageNumber="1"`,
    cellErrors !== undefined && `errors="${cellErrors}"`,
    blackAndWhite !== undefined && `blackAndWhite="${Number(blackAndWhite)}"`,
    fit
      ? `fitToWidth="${pagesWide}" fitToHeight="${pagesTall}"`
      : typeof scale === 'number' && `scale="${Math.round(scale)}"`,
  ]
    .filter(Boolean)
    .join(' ');
  const breakXml = (name: string, ids: number[] | undefined, max: number) =>
    ids?.length
      ? `<${name} count="${ids.length}" manualBreakCount="${ids.length}">${ids
          .map((id) => `<brk id="${id}" min="0" max="${max}" man="1"/>`)
          .join('')}</${name}>`
      : '';
  const pageSetup =
    setup || settings.pageOrder || rowBreaks?.length || columnBreaks?.length
      ? `<pageSetup pageOrder="${pageOrder}"${setup ? ` ${setup}` : ''}/>`
      : '';
  const layout =
    pageSetup +
    (headerFooter ? writePrintText(headerFooter) : '') +
    breakXml('rowBreaks', rowBreaks, 16383) +
    breakXml('colBreaks', columnBreaks, 1048575);
  const printOptions = appearance
    ? `<printOptions gridLines="${Number(appearance.gridLines)}" gridLinesSet="1" headings="${Number(appearance.headings)}" horizontalCentered="${Number(appearance.horizontalCentered)}" verticalCentered="${Number(appearance.verticalCentered)}"/>`
    : '';
  const end = xml.search(/<(?:ignoredErrors>|drawing\s|legacyDrawing(?:HF)?\s|\/worksheet>)/);
  if (
    end < 0 ||
    !xml.endsWith('</worksheet>') ||
    /<(?:printOptions|pageSetup|headerFooter|rowBreaks|colBreaks)[\s/>]/.test(xml)
  )
    return;
  // Worksheet print options precede page margins and page setup in SpreadsheetML.
  const margins = xml.search(/<pageMargins(?=[\s/>])/);
  const optionsOffset = margins >= 0 ? Math.min(end, margins) : end;
  const output =
    xml.slice(0, optionsOffset) +
    printOptions +
    xml.slice(optionsOffset, end) +
    layout +
    xml.slice(end);
  if (!fit) return output;
  const anchor = output.indexOf('<dimension ');
  if (anchor < 0 || /<sheetPr[\s/>]/.test(output)) return;
  return (
    output.slice(0, anchor) +
    '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
    output.slice(anchor)
  );
}
