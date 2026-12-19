import { FormulaCalculation } from './calculation.js';
import { formatValue } from './format.js';
import { assert, key, type CellValue, type SheetSnapshot, type WorkbookSnapshot } from './types.js';
import type { FilterCriterion, WorksheetFilter } from './filter-schema.js';

export function filterFits(filter: NonNullable<WorksheetFilter>, rows: number, columns: number) {
  if ('column' in filter) return filter.column < columns;
  const { range, headerRows, criteria } = filter;
  if (!range) return headerRows <= rows && criteria.every(({ column }) => column < columns);
  return (
    range.startRow + headerRows < range.endRow &&
    range.endRow <= rows &&
    range.startColumn < range.endColumn &&
    range.endColumn <= columns &&
    criteria.every(({ column }) => column >= range.startColumn && column < range.endColumn)
  );
}

/** Typed predicates never coerce numeric text, booleans or formula errors into numbers. */
export function matchesFilter(
  value: CellValue,
  criterion: FilterCriterion,
  foldedQuery?: string,
): boolean {
  const error = value !== null && typeof value === 'object';
  const blank = value === null || value === '';
  switch (criterion.operator) {
    case 'isBlank':
      return blank;
    case 'isNotBlank':
      return !blank;
    case 'isError':
      return error;
    case 'isNotError':
      return !error;
    case 'eq':
    case 'neq': {
      if (error || value === null) return false;
      const equal =
        typeof value === typeof criterion.value &&
        (typeof value === 'string' && typeof criterion.value === 'string'
          ? value.toLowerCase() === (foldedQuery ?? criterion.value.toLowerCase())
          : value === criterion.value);
      return criterion.operator === 'eq' ? equal : !equal;
    }
    case 'gt':
      return typeof value === 'number' && value > criterion.value;
    case 'gte':
      return typeof value === 'number' && value >= criterion.value;
    case 'lt':
      return typeof value === 'number' && value < criterion.value;
    case 'lte':
      return typeof value === 'number' && value <= criterion.value;
    default: {
      if (typeof value !== 'string') return false;
      const text = value.toLowerCase(),
        query = foldedQuery ?? criterion.value.toLowerCase();
      switch (criterion.operator) {
        case 'contains':
          return text.includes(query);
        case 'notContains':
          return !text.includes(query);
        case 'startsWith':
          return text.startsWith(query);
        case 'endsWith':
          return text.endsWith(query);
      }
    }
  }
}

export function snapshotFilteredRows(snapshot: WorkbookSnapshot, sheet: SheetSnapshot): number[] {
  const filter = sheet.filter;
  if (!filter) return [];
  const calculator = new FormulaCalculation(
    (id) => snapshot.sheets.find((candidate) => candidate.id === id)!,
    (name) =>
      snapshot.sheets.find((candidate) => candidate.name.toLowerCase() === name.toLowerCase())?.id,
    snapshot.dateSystem,
  );
  const valueAt = (row: number, column: number) => {
    const value = calculator.value(sheet.id, row, column);
    assert(
      !(value && typeof value === 'object' && value.error === '#LIMIT!'),
      'LIMIT_EXCEEDED',
      'Filter calculation exceeded its work budget',
    );
    return value;
  };
  const hidden: number[] = [];
  if ('column' in filter) {
    const { column } = filter;
    const query = filter.query.toLowerCase();
    for (let row = 1; row < sheet.rowOrder.length; row++) {
      const cell = sheet.cells[key(sheet.rowOrder[row], sheet.columnOrder[column])];
      const format = cell?.numberFormat ?? snapshot.styles[cell?.styleId ?? '']?.numberFormat;
      if (
        !formatValue(valueAt(row, column), format, snapshot.dateSystem)
          .toLowerCase()
          .includes(query)
      )
        hidden.push(row);
    }
  } else {
    const { range, headerRows, criteria, mode } = filter;
    for (
      let row = (range?.startRow ?? 0) + headerRows;
      row < (range?.endRow ?? sheet.rowOrder.length);
      row++
    ) {
      const matches = (criterion: FilterCriterion) =>
        matchesFilter(valueAt(row, criterion.column), criterion);
      if (!(mode === 'all' ? criteria.every(matches) : criteria.some(matches))) hidden.push(row);
    }
  }
  return hidden;
}
