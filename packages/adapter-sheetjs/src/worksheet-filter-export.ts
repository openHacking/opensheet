import {
  address,
  LIMITS,
  matchesFilter,
  parseRange,
  rangeAddress,
  type FileReader,
  type FilterCriterion,
  type Rect,
  type SheetSnapshot,
} from '@opensheetjs/core';
import { isXlsxFilterText, xlsxCustomFilter } from './xlsx-filter-values.js';

export type WorksheetFilterExport = {
  range: Rect;
  xml: string;
  hidden: number[];
};

const escapeAttribute = (value: string) =>
  value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');

function filterColumnXml(criteria: FilterCriterion[], and: boolean) {
  const values: string[] = [];
  let blanks = 0;
  for (const criterion of criteria) {
    if (criterion.operator === 'isBlank') blanks++;
    else if (
      criterion.operator === 'eq' &&
      typeof criterion.value === 'string' &&
      isXlsxFilterText(criterion.value)
    )
      values.push(criterion.value);
  }
  // Value lists combine alternatives. Custom filters can also combine two
  // comparisons with AND or mix exact text and wildcard comparisons.
  if ((!and || criteria.length === 1) && blanks + values.length === criteria.length) {
    return `<filters${blanks ? ' blank="1"' : ''}>${values
      .map((value) => `<filter val="${escapeAttribute(value)}"/>`)
      .join('')}</filters>`;
  }
  if (blanks || criteria.length > 2) return;
  const comparisons: string[] = [];
  for (const criterion of criteria) {
    const comparison = xlsxCustomFilter(criterion);
    if (!comparison) return;
    comparisons.push(
      `<customFilter operator="${comparison.operator}" val="${escapeAttribute(comparison.value)}"/>`,
    );
  }
  return `<customFilters${and ? ' and="1"' : ''}>${comparisons.join('')}</customFilters>`;
}

export function planWorksheetFilterExport(
  reader: Pick<FileReader, 'value'>,
  sheet: SheetSnapshot,
): WorksheetFilterExport | undefined {
  const filter = sheet.filter;
  if (!filter || 'column' in filter || !filter.headerRows) return;
  const range = filter.range ?? {
    startRow: filter.headerRows - 1,
    startColumn: 0,
    endRow: sheet.rowOrder.length,
    endColumn: sheet.columnOrder.length,
  };
  if (
    (filter.range && filter.headerRows !== 1) ||
    range.endRow - range.startRow < 2 ||
    (range.endRow - range.startRow - 1) * filter.criteria.length > LIMITS.rangeCells
  )
    return;
  const columns = new Map<number, FilterCriterion[]>();
  for (const criterion of filter.criteria) {
    const group = columns.get(criterion.column);
    if (group) group.push(criterion);
    else columns.set(criterion.column, [criterion]);
  }
  const and = filter.mode === 'all';
  if (!and && columns.size > 1) return;
  const parts: string[] = [];
  for (const [column, criteria] of [...columns].sort(([a], [b]) => a - b)) {
    const xml = filterColumnXml(criteria, and);
    if (!xml) return;
    parts.push(`<filterColumn colId="${column - range.startColumn}">${xml}</filterColumn>`);
  }
  const hidden: number[] = [];
  for (let row = range.startRow + 1; row < range.endRow; row++) {
    const meta = sheet.rows[sheet.rowOrder[row]];
    // The worksheet writer already hides these rows independently of the filter.
    if (meta?.hidden || meta?.size === 0) continue;
    let match = and;
    for (const criterion of filter.criteria) {
      const value = reader.value(sheet.id, row, criterion.column);
      if (value !== null && typeof value === 'object' && value.error === '#LIMIT!') return;
      match = matchesFilter(value, criterion);
      if (match !== and) break;
    }
    if (!match) hidden.push(row + 1);
  }
  return {
    range,
    hidden,
    xml: `<autoFilter ref="${rangeAddress(range)}">${parts.join('')}</autoFilter>`,
  };
}

// Patch the pinned writer's canonical worksheet XML. A rejected layout leaves
// both the worksheet criteria and the derived row flags out of the export.
export function patchWorksheetFilter(
  xml: string,
  filter: WorksheetFilterExport,
): string | undefined {
  const data = /<sheetData\/>|<sheetData>([\s\S]*?)<\/sheetData>/.exec(xml);
  const dimension = /<dimension ref="([A-Z]+[0-9]+(?::[A-Z]+[0-9]+)?)"\/>/.exec(xml);
  if (!data || !dimension || /<(?:[\w.-]+:)?autoFilter(?=[\s/>])/.test(xml)) return;
  const body = data[1] ?? '';
  const patched: string[] = [];
  let cursor = 0;
  let hiddenIndex = 0;
  let prior = 0;
  const addMissing = (before: number) => {
    while (hiddenIndex < filter.hidden.length && filter.hidden[hiddenIndex] < before)
      patched.push(`<row r="${filter.hidden[hiddenIndex++]}" hidden="1"/>`);
  };
  for (const entry of body.matchAll(/<row(?=[\s/>])[^<>]*>/g)) {
    const row = /^<row r="([1-9]\d*)"(?=[\s/>])/.exec(entry[0]);
    if (!row || Number(row[1]) <= prior) return;
    const index = Number(row[1]);
    patched.push(body.slice(cursor, entry.index));
    addMissing(index);
    if (filter.hidden[hiddenIndex] === index) {
      if (/\shidden=/.test(entry[0])) return;
      patched.push(entry[0].replace(row[0], `${row[0]} hidden="1"`));
      hiddenIndex++;
    } else patched.push(entry[0]);
    prior = index;
    cursor = entry.index + entry[0].length;
  }
  patched.push(body.slice(cursor));
  addMissing(Infinity);
  const existing = parseRange(dimension[1]);
  const ref = `${address(Math.min(existing.startRow, filter.range.startRow), Math.min(existing.startColumn, filter.range.startColumn))}:${address(Math.max(existing.endRow, filter.range.endRow) - 1, Math.max(existing.endColumn, filter.range.endColumn) - 1)}`;
  return (
    xml.slice(0, data.index).replace(dimension[0], `<dimension ref="${ref}"/>`) +
    `<sheetData>${patched.join('')}</sheetData>${filter.xml}` +
    xml.slice(data.index + data[0].length)
  );
}
