import { filterFits } from '../filter.js';
import { setSheetPrintSettings } from '../print-settings.js';
import { compareSortKeys, sortColumns, sortKey } from '../sort-values.js';
import { FormulaCalculation } from '../calculation.js';
import { intersects } from '../address.js';
import { checkBounds, validateSnapshot } from '../model.js';
import {
  assert,
  key,
  LIMITS,
  type CellRecord,
  type Command,
  type WorkbookSnapshot,
} from '../types.js';
import { offsetCellFormula, sheetFor, structuralReferences, transformAll } from './helpers.js';
export function moveSheetInOrder(order: string[], sheetId: string, index: number): boolean {
  const previous = order.indexOf(sheetId);
  assert(previous >= 0, 'INVALID_ARGUMENT', 'Sheet no longer exists');
  assert(index < order.length, 'INVALID_RANGE', 'Invalid sheet position');
  if (index === previous) return false;
  order.splice(previous, 1);
  order.splice(index, 0, sheetId);
  return true;
}

export function setSheetVisibility(
  snapshot: WorkbookSnapshot,
  id: string,
  visibility: boolean | 'veryHidden',
) {
  const sheet = sheetFor(snapshot, id);
  const hidden = visibility !== false;
  const veryHidden = visibility === 'veryHidden';
  if (sheet.hidden === hidden && !!sheet.veryHidden === veryHidden) return false;
  assert(
    !hidden || snapshot.sheets.some((candidate) => candidate.id !== id && !candidate.hidden),
    'INVALID_ARGUMENT',
    'Cannot hide the last visible sheet',
  );
  sheet.hidden = hidden;
  if (veryHidden) sheet.veryHidden = true;
  else delete sheet.veryHidden;
  return true;
}

export function setSheetTabColor(snapshot: WorkbookSnapshot, id: string, color: string | null) {
  const sheet = sheetFor(snapshot, id);
  const next = color?.toLowerCase();
  if (sheet.tabColor?.toLowerCase() === next) return false;
  if (next === undefined) delete sheet.tabColor;
  else sheet.tabColor = next;
  return true;
}

export function setSheetGridLines(snapshot: WorkbookSnapshot, id: string, visible: boolean) {
  const sheet = sheetFor(snapshot, id);
  if ((sheet.showGridLines ?? true) === visible) return false;
  if (visible) delete sheet.showGridLines;
  else sheet.showGridLines = false;
  return true;
}

export function setSheetFormulaView(snapshot: WorkbookSnapshot, id: string, visible: boolean) {
  const sheet = sheetFor(snapshot, id);
  if ((sheet.showFormulas ?? false) === visible) return false;
  if (visible) sheet.showFormulas = true;
  else delete sheet.showFormulas;
  return true;
}

export function setSheetZeroView(snapshot: WorkbookSnapshot, id: string, visible: boolean) {
  const sheet = sheetFor(snapshot, id);
  if ((sheet.showZeros ?? true) === visible) return false;
  if (visible) delete sheet.showZeros;
  else sheet.showZeros = false;
  return true;
}

export function setSheetHeaders(snapshot: WorkbookSnapshot, id: string, visible: boolean) {
  const sheet = sheetFor(snapshot, id);
  if ((sheet.showRowColHeaders ?? true) === visible) return false;
  if (visible) delete sheet.showRowColHeaders;
  else sheet.showRowColHeaders = false;
  return true;
}

export function setSheetViewZoom(snapshot: WorkbookSnapshot, id: string, percent: number | null) {
  const sheet = sheetFor(snapshot, id);
  if ((sheet.zoomScale ?? null) === percent) return false;
  if (percent === null) delete sheet.zoomScale;
  else sheet.zoomScale = percent;
  return true;
}

export function sheetsCommand(s: WorkbookSnapshot, command: Command): void {
  const p = command.payload as any; // Validated before dispatch.
  if (command.type === 'core.sheet.add') {
    assert(s.sheets.length < LIMITS.sheets, 'LIMIT_EXCEEDED', 'Sheet limit reached');
    assert(
      !s.sheets.some(
        (sh) => sh.id === p.sheet.id || sh.name.toLowerCase() === p.sheet.name.toLowerCase(),
      ),
      'INVALID_ARGUMENT',
      'Duplicate sheet',
    );
    validateSnapshot({
      ...s,
      sheets: [...s.sheets, p.sheet],
      sheetOrder: [...s.sheetOrder, p.sheet.id],
    });
    s.sheets.push(p.sheet);
    s.sheetOrder.push(p.sheet.id);
    return;
  }
  const sh = sheetFor(s, p.sheetId);
  switch (command.type) {
    case 'core.sheet.remove':
      assert(
        s.sheets.length > 1 && s.sheets.some((x) => x.id !== sh.id && !x.hidden),
        'INVALID_ARGUMENT',
        'Cannot remove last visible sheet',
      );
      transformAll(
        s,
        structuralReferences(command, sh.name),
        undefined,
        undefined,
        (sheet) => sheet.id === sh.id,
      );
      s.sheets = s.sheets.filter((x) => x.id !== sh.id);
      s.sheetOrder = s.sheetOrder.filter((id) => id !== sh.id);
      break;
    case 'core.sheet.move':
      moveSheetInOrder(s.sheetOrder, sh.id, p.index);
      break;
    case 'core.sheet.visibility':
      setSheetVisibility(s, sh.id, p.hidden);
      break;
    case 'core.sheet.gridLines':
      setSheetGridLines(s, sh.id, p.visible);
      break;
    case 'core.sheet.formulaView':
      setSheetFormulaView(s, sh.id, p.visible);
      break;
    case 'core.sheet.zeroView':
      setSheetZeroView(s, sh.id, p.visible);
      break;
    case 'core.sheet.headers':
      setSheetHeaders(s, sh.id, p.visible);
      break;
    case 'core.sheet.viewZoom':
      setSheetViewZoom(s, sh.id, p.percent);
      break;
    case 'core.sheet.tabColor':
      setSheetTabColor(s, sh.id, p.color);
      break;
    case 'core.sheet.rename':
      assert(
        !s.sheets.some((x) => x.id !== sh.id && x.name.toLowerCase() === p.name.toLowerCase()),
        'INVALID_ARGUMENT',
        'Duplicate sheet name',
      );
      transformAll(s, structuralReferences(command, sh.name));
      sh.name = p.name;
      break;
    case 'core.sheet.freeze':
      assert(
        p.rows <= sh.rowOrder.length && p.columns <= sh.columnOrder.length,
        'INVALID_RANGE',
        'Invalid freeze',
      );
      sh.freeze = { rows: p.rows, columns: p.columns };
      break;
    case 'core.sheet.printSettings':
      setSheetPrintSettings(sh, p.settings);
      break;
    case 'core.sheet.filter':
      assert(
        !p.filter || filterFits(p.filter, sh.rowOrder.length, sh.columnOrder.length),
        'INVALID_RANGE',
        'Invalid filter range, header count or condition column',
      );
      sh.filter = p.filter;
      break;
    case 'core.sheet.sort': {
      checkBounds(sh, p.range);
      const keys = sortColumns(p, p.range);
      assert(
        !sh.merges.some((m) => intersects(m, p.range)),
        'INVALID_RANGE',
        'Unmerge before sorting',
      );
      const rows = Array.from(
        { length: p.range.endRow - p.range.startRow },
        (_, i) => p.range.startRow + i,
      );
      const calculator = new FormulaCalculation(
        (id) => sheetFor(s, id),
        (name) => s.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase())?.id,
        s.dateSystem,
      );
      const values = new Map(
        rows.map((row) => [
          row,
          keys.map((key) => sortKey(calculator.value(sh.id, row, key.column))),
        ]),
      );
      calculator.clear();
      rows.sort((a, b) => compareSortKeys(values.get(a)!, values.get(b)!, keys) || a - b);
      const copied = rows.map((r) =>
        Array.from({ length: p.range.endColumn - p.range.startColumn }, (_, i) => {
          const x = sh.cells[key(sh.rowOrder[r], sh.columnOrder[p.range.startColumn + i])];
          return x ? (JSON.parse(JSON.stringify(x)) as CellRecord) : undefined;
        }),
      );
      copied.forEach((cells, i) =>
        cells.forEach((x) => {
          if (x?.input.type === 'formula')
            x.input.expression = offsetCellFormula(
              x.input.expression,
              p.range.startRow + i - rows[i],
              0,
            );
        }),
      );
      copied.forEach((cells, i) =>
        cells.forEach((x, j) => {
          const r = p.range.startRow + i,
            c = p.range.startColumn + j,
            k = key(sh.rowOrder[r], sh.columnOrder[c]);
          if (!x) {
            delete sh.cells[k];
            return;
          }
          x.rowId = sh.rowOrder[r];
          x.columnId = sh.columnOrder[c];
          delete x.cached;
          sh.cells[k] = x;
        }),
      );
      break;
    }
    default:
      assert(false, 'UNSUPPORTED_FEATURE', 'Unknown command');
  }
}
