import {
  address,
  assert,
  columnName,
  FileReader,
  LIMITS,
  matchesFilter,
  printCellErrorsSchema,
  printFirstPageNumberSchema,
  printHeaderFooterSchema,
  printPageLimitsSchema,
  type CellValue,
  type NativeWorkbookFile,
  type PrintLayout,
  type Rect,
} from '@opensheetjs/core';
import { escapeHTML } from './escape.js';
import {
  maxPrintPages,
  fitsPrintAxis,
  paginatePrintAxis,
  printAxis,
  printHeaderHeight,
  printMargin,
  printPaper,
  printPixelsPerInch,
  totalPrintSize,
  type PrintTrack,
} from './print-layout.js';

export type PrintOptions = {
  sheetId: string;
  range?: string | Rect | null;
  layout?: PrintLayout;
};

export type PrintReport = {
  pages: number;
  scale: number;
  errorCells: number;
  warnings: string[];
};

const maxPrintCharacters = 16 * 1024 * 1024;
const printErrorReplacement = { blank: '', dash: '--', NA: '#N/A' } as const;
const minFitHeightScale = 0.1;

function printRowVisibility(book: FileReader<NativeWorkbookFile>, sheetId: string) {
  const { filter, rowOrder } = book.sheetData(sheetId);
  if (!filter) return () => true;
  let comparisons = 0;
  let textUnits = 0;
  const read = (row: number, column: number) => {
    const value = book.value(sheetId, row, column);
    assert(
      value === null || typeof value !== 'object' || value.error !== '#LIMIT!',
      'LIMIT_EXCEEDED',
      'Cannot print an incomplete filter calculation',
    );
    return value;
  };
  const charge = (value: CellValue) => {
    if (typeof value === 'string') textUnits += value.length;
    assert(
      ++comparisons <= LIMITS.rangeCells && textUnits <= maxPrintCharacters,
      'LIMIT_EXCEEDED',
      'The print area exceeds the filter evaluation budget',
    );
  };
  if ('column' in filter) {
    const query = filter.query.toLowerCase();
    return (row: number) => {
      if (row === 0) return true;
      const value = read(row, filter.column);
      const display = book.format(sheetId, row, filter.column, value);
      charge(display);
      return display.toLowerCase().includes(query);
    };
  }

  // Scoped filters hide entire rows after the headers, even when the output
  // selects cells outside the filter columns. Read only rows in the print plan.
  const first = (filter.range?.startRow ?? 0) + filter.headerRows;
  const end = filter.range?.endRow ?? rowOrder.length;
  const criteria = filter.criteria.map((criterion) => ({
    criterion,
    foldedQuery:
      'value' in criterion && typeof criterion.value === 'string'
        ? criterion.value.toLowerCase()
        : undefined,
  }));
  return (row: number) => {
    if (row < first || row >= end) return true;
    const values = new Map<number, CellValue>();
    const match = ({ criterion, foldedQuery }: (typeof criteria)[number]) => {
      let value = values.get(criterion.column);
      if (value === undefined) {
        value = read(row, criterion.column);
        values.set(criterion.column, value);
      }
      charge(value);
      return matchesFilter(value, criterion, foldedQuery);
    };
    return filter.mode === 'all' ? criteria.every(match) : criteria.some(match);
  };
}

function sizes(tracks: readonly PrintTrack[], scale: number) {
  return tracks.map(({ size }) => `${size * scale}px`).join(' ');
}

/** Find the subset of a page's sorted tracks covered by a merge. */
function mergeSpan(tracks: readonly PrintTrack[], start: number, end: number) {
  const lowerBound = (target: number) => {
    let lo = 0;
    let hi = tracks.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (tracks[mid].index < target) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
  const first = lowerBound(start);
  const last = lowerBound(end);
  return { first, count: last - first };
}

function printBand(
  type: 'header' | 'footer',
  band: NonNullable<PrintLayout['headerFooter']>['header'],
  sheet: string,
  page: number,
  count: number,
) {
  if (!band || !Object.values(band).some(Boolean)) return '';
  const fields: Record<string, string> = {
    '&&': '&',
    '&A': sheet,
    '&P': String(page),
    '&N': String(count),
  };
  const sections = [band.left, band.center, band.right].map(
    (text) =>
      `<span>${escapeHTML((text ?? '').replace(/&[APN&]/g, (field) => fields[field]))}</span>`,
  );
  return `<${type} class="print-band">${sections.join('')}</${type}>`;
}

const measure = `
const status = document.querySelector('#overflow');
function checkOverflow() {
  const clipped = new Set();
  const text = document.createRange();
  for (const cell of document.querySelectorAll('[data-cell]')) {
    text.selectNodeContents(cell);
    const content = text.getBoundingClientRect();
    const box = cell.getBoundingClientRect();
    if (
      cell.scrollWidth > cell.clientWidth || cell.scrollHeight > cell.clientHeight ||
      content.left < box.left - 0.5 || content.top < box.top - 0.5 ||
      content.right > box.right + 0.5 || content.bottom > box.bottom + 0.5
    )
      clipped.add(cell.dataset.cell);
  }
  status.dataset.count = String(clipped.size);
  status.textContent = clipped.size
    ? clipped.size + ' cells clip text: ' + [...clipped].slice(0, 8).join(', ') +
      (clipped.size > 8 ? ', …' : '') + '. Widen columns or increase row heights before printing.'
    : '';
  if ([...document.querySelectorAll('.print-band span')].some((label) => label.scrollWidth > label.clientWidth))
    status.textContent += (status.textContent ? ' ' : '') + 'Header or footer text clips. Shorten the text before printing.';
}
document.fonts.ready.then(checkOverflow);
window.addEventListener('beforeprint', checkOverflow);
document.querySelector('#print').addEventListener('click', () => {
  checkOverflow();
  window.print();
});`;

/** Render one worksheet to a self-contained, paginated document for browser printing or Save as PDF. */
export function exportPrint(file: NativeWorkbookFile, options: PrintOptions) {
  const book = new FileReader(file);
  try {
    const { sheetId, range } = options;
    const sheet = book.getSheetById(sheetId);
    assert(sheet, 'INVALID_ARGUMENT', 'Unknown print sheet');
    const data = book.sheetData(sheetId);
    assert(!data.hidden, 'INVALID_ARGUMENT', 'Unhide the worksheet before printing');
    const saved = data.printSettings;
    const target = range === undefined ? saved?.range : range;
    const {
      paper,
      orientation,
      pageOrder,
      firstPageNumber,
      cellErrors: savedCellErrors,
      blackAndWhite: savedBlackAndWhite,
      scale: savedScale,
      margins,
      appearance,
      headerFooter,
    } = saved ?? {};
    const layout =
      options.layout ??
      (range !== undefined
        ? {
            paper,
            orientation,
            pageOrder,
            firstPageNumber,
            cellErrors: savedCellErrors,
            blackAndWhite: savedBlackAndWhite,
            scale: savedScale,
            margins,
            appearance,
            headerFooter,
          }
        : saved) ??
      {};
    assert(
      layout.pageOrder === undefined ||
        layout.pageOrder === 'overThenDown' ||
        layout.pageOrder === 'downThenOver',
      'INVALID_ARGUMENT',
      'Unknown print page order',
    );
    const firstNumber = printFirstPageNumberSchema.safeParse(
      layout.firstPageNumber === undefined ? 1 : layout.firstPageNumber,
    );
    assert(
      firstNumber.success,
      'INVALID_ARGUMENT',
      'First page number must be an integer from 0 to 4,294,967,295',
    );
    const cellErrors = printCellErrorsSchema.optional().safeParse(layout.cellErrors);
    assert(cellErrors.success, 'INVALID_ARGUMENT', 'Unknown printed cell error display');
    assert(
      layout.blackAndWhite === undefined || typeof layout.blackAndWhite === 'boolean',
      'INVALID_ARGUMENT',
      'Black and white printing requires a boolean',
    );
    const blackAndWhite = layout.blackAndWhite === true;
    const replacement =
      cellErrors.data === undefined || cellErrors.data === 'displayed'
        ? undefined
        : printErrorReplacement[cellErrors.data];
    const bounds = (target ? sheet.range(target) : sheet.getUsedRange()).bounds;
    const { width, height } = printPaper(layout);
    const scaleOption = layout.scale ?? 100;
    const pageLimits =
      typeof scaleOption === 'object' ? printPageLimitsSchema.safeParse(scaleOption) : undefined;
    const fitPage = scaleOption === 'fit-page';
    const fitHeight = fitPage || scaleOption === 'fit-height';
    assert(
      pageLimits?.success ||
        fitHeight ||
        scaleOption === 'fit-width' ||
        (typeof scaleOption === 'number' && scaleOption >= 60 && scaleOption <= 150),
      'INVALID_ARGUMENT',
      'Use a scale from 60 to 150 percent, a fit preset, or valid page limits',
    );
    const rowVisible = printRowVisibility(book, sheetId);
    const rowAxis = printAxis(
      bounds.startRow,
      bounds.endRow,
      layout.repeatRows,
      layout.rowBreaks,
      (i) => {
        const meta = data.rows[data.rowOrder[i]];
        const size = meta?.size ?? 24;
        return !meta?.hidden && size > 0 && rowVisible(i) ? size : 0;
      },
    );
    const colAxis = printAxis(
      bounds.startColumn,
      bounds.endColumn,
      layout.repeatColumns,
      layout.columnBreaks,
      (i) => {
        const meta = data.columns[data.columnOrder[i]];
        return meta?.hidden ? 0 : (meta?.size ?? 120);
      },
    );
    assert(
      (rowAxis.titles.length + rowAxis.body.length) *
        (colAxis.titles.length + colAxis.body.length) <=
        LIMITS.rangeCells,
      'LIMIT_EXCEEDED',
      'Too many cells to print',
    );
    const bands = printHeaderFooterSchema.safeParse(layout.headerFooter ?? {});
    assert(
      bands.success,
      'INVALID_ARGUMENT',
      bands.error?.issues[0]?.message ?? 'Invalid print header or footer',
    );
    const firstText = bands.data.first?.enabled ? bands.data.first : undefined;
    const evenText = bands.data.even?.enabled ? bands.data.even : undefined;
    const activeText = fitPage ? [firstText ?? bands.data] : [bands.data, firstText, evenText];
    const hasHeader = activeText.some((text) => Object.values(text?.header ?? {}).some(Boolean));
    const hasFooter = activeText.some((text) => Object.values(text?.footer ?? {}).some(Boolean));
    const pageLabels =
      layout.margins === undefined && !firstText && !evenText && !hasHeader && !hasFooter;
    const padding = (['top', 'right', 'bottom', 'left'] as const).map((side) => {
      if (layout.margins === undefined) return printMargin;
      const value = layout.margins?.[side];
      assert(
        Number.isFinite(value) && value >= 0,
        'INVALID_ARGUMENT',
        'Print margins must be finite and nonnegative',
      );
      return value * printPixelsPerInch;
    });
    const [, right, , left] = padding;
    const headings = layout.appearance?.headings === true;
    const gridLines = layout.appearance?.gridLines ?? true;
    const headingOffset = headings ? 1 : 0;
    const headingWidth = headings ? 44 : 0;
    const headingHeight = headings ? 22 : 0;
    const contentWidth = Math.floor(width) - left - right - headingWidth - 2;
    assert(
      contentWidth > 0,
      'INVALID_ARGUMENT',
      headings
        ? 'Print margins and headings leave no space on the selected paper'
        : 'Print margins leave no space on the selected paper',
    );
    const headerOffset =
      (layout.margins ? (layout.margins.header ?? 0) : 0.25) * printPixelsPerInch;
    const footerOffset =
      (layout.margins ? (layout.margins.footer ?? 0) : 0.25) * printPixelsPerInch;
    assert(
      (!hasHeader || (Number.isFinite(headerOffset) && headerOffset >= 0)) &&
        (!hasFooter || (Number.isFinite(footerOffset) && footerOffset >= 0)),
      'INVALID_ARGUMENT',
      'Print header and footer offsets must be finite and nonnegative',
    );
    const [top, , bottom] = padding;
    const textScale = (scale: number) => (bands.data.scaleWithDoc === false ? 1 : scale);
    const verticalSpace = Math.floor(height) - (pageLabels ? 2 * printHeaderHeight : 0) - 1;
    const verticalPadding = (scale: number) => {
      const bandHeight = 16 * textScale(scale);
      return [
        hasHeader ? Math.max(top, headerOffset + bandHeight) : top,
        hasFooter ? Math.max(bottom, footerOffset + bandHeight) : bottom,
      ] as const;
    };
    let scale = 1;
    if (typeof scaleOption === 'number') scale = scaleOption / 100;
    else if (fitPage || scaleOption === 'fit-width') {
      const columnSize = totalPrintSize(colAxis.titles) + totalPrintSize(colAxis.body);
      scale = Math.min(1, contentWidth / Math.max(1, columnSize));
    }
    const limits = pageLimits?.data;
    if (fitHeight || limits) {
      const rowSize = totalPrintSize(rowAxis.titles) + totalPrintSize(rowAxis.body);
      const rowTitleSize = totalPrintSize(rowAxis.titles);
      const colTitleSize = totalPrintSize(colAxis.titles);
      const fits = (candidate: number) => {
        const [above, below] = verticalPadding(candidate);
        const height = verticalSpace - above - below - headingHeight - 1;
        if (!limits) return rowSize * candidate <= height;
        return (
          (!limits.pagesWide ||
            fitsPrintAxis(
              colAxis.body,
              colTitleSize,
              contentWidth / candidate,
              limits.pagesWide,
            )) &&
          (!limits.pagesTall ||
            fitsPrintAxis(rowAxis.body, rowTitleSize, height / candidate, limits.pagesTall))
        );
      };
      // A scaled header or footer can start reserving space as the scale increases.
      // Feasibility is monotonic even across that boundary.
      if (!fits(scale)) {
        let lower = scale >= minFitHeightScale && fits(minFitHeightScale) ? minFitHeightScale : 0;
        let upper = scale;
        for (let i = 0; i < 36; i++) {
          const middle = (lower + upper) / 2;
          if (fits(middle)) lower = middle;
          else upper = middle;
        }
        scale = lower;
      }
    }
    const bandScale = textScale(scale);
    const bandHeight = 16 * bandScale;
    [padding[0], padding[2]] = verticalPadding(scale);
    const hasExtraSpace = padding[0] > top || padding[2] > bottom;
    const bodyHeight = verticalSpace - padding[0] - padding[2];
    const contentHeight = bodyHeight - headingHeight - 1;
    assert(
      contentHeight > 0,
      'INVALID_ARGUMENT',
      hasHeader || hasFooter
        ? 'Print margins and header or footer leave no space on the selected paper'
        : headings
          ? 'Print margins and headings leave no space on the selected paper'
          : 'Print margins leave no space on the selected paper',
    );
    assert(
      scale >= (fitHeight || limits ? minFitHeightScale : 0.6),
      'LIMIT_EXCEEDED',
      limits
        ? 'Fitting to these page limits would make the printout too small'
        : fitPage
          ? 'Fit to one page would make the printout too small'
          : fitHeight
            ? 'Fit to height would make the printout too small'
            : 'Fit to width would make the printout too small',
    );
    if (fitHeight || limits) {
      rowAxis.breaks = [];
      colAxis.breaks = [];
    }
    // Reserve space for page-box rounding above. Ignore arithmetic drift at an exact fit.
    const rowPages = paginatePrintAxis(rowAxis, contentHeight / scale + 1e-7);
    const colPages = paginatePrintAxis(colAxis, contentWidth / scale + 1e-7);
    const pageCount = rowPages.length * colPages.length;
    assert(pageCount <= maxPrintPages, 'LIMIT_EXCEEDED', 'Too many print pages');
    const renderedCells =
      rowPages.reduce((sum, tracks) => sum + tracks.length, 0) *
      colPages.reduce((sum, tracks) => sum + tracks.length, 0);
    assert(renderedCells <= LIMITS.rangeCells, 'LIMIT_EXCEEDED', 'Too many cells to print');
    const readConditionalStyles = book.createConditionalStyleReader(sheetId);
    const escapedName = escapeHTML(data.name);
    const errors = new Set<string>();
    let markupLength = 0;
    const pages: string[] = [];
    const downFirst = layout.pageOrder === 'downThenOver';
    const [firstAxis, secondAxis] = downFirst ? [colPages, rowPages] : [rowPages, colPages];
    for (const first of firstAxis) {
      for (const second of secondAxis) {
        const [rows, columns] = downFirst ? [second, first] : [first, second];
        const pageNumber = pages.length + 1;
        const printedNumber = firstNumber.data + pageNumber - 1;
        const pageText =
          (pageNumber === 1 ? firstText : undefined) ??
          (pageNumber % 2 === 0 ? evenText : undefined) ??
          bands.data;
        const mergedCells = new Map<number, { rowSpan: number; colSpan: number } | null>();
        for (const merge of data.merges) {
          const r = mergeSpan(rows, merge.startRow, merge.endRow);
          const c = mergeSpan(columns, merge.startColumn, merge.endColumn);
          if (!r.count || !c.count) continue;
          assert(
            r.count === merge.endRow - merge.startRow &&
              c.count === merge.endColumn - merge.startColumn,
            'INVALID_RANGE',
            `Print layout splits the merge at ${address(merge.startRow, merge.startColumn)}. Adjust the print area, page breaks, scale or hidden cells.`,
          );
          for (let row = r.first; row < r.first + r.count; row++)
            for (let column = c.first; column < c.first + c.count; column++)
              mergedCells.set(
                row * columns.length + column,
                row === r.first && column === c.first
                  ? { rowSpan: r.count, colSpan: c.count }
                  : null,
              );
        }
        const cells: string[] = [];
        const readCell = (rowIndex: number, colIndex: number) => {
          const row = rows[rowIndex].index;
          const column = columns[colIndex].index;
          const value = book.value(sheetId, row, column);
          const anchor = address(row, column);
          if (value !== null && typeof value === 'object') {
            assert(
              value.error !== '#LIMIT!',
              'LIMIT_EXCEEDED',
              'Cannot print an incomplete calculation',
            );
            errors.add(anchor);
          }
          return {
            row,
            column,
            value,
            anchor,
            rowIndex,
            colIndex,
            base: book.getStyle(book.getCell(sheetId, row, column)?.styleId),
          };
        };
        const batch: ReturnType<typeof readCell>[] = [];
        const renderBatch = () => {
          const styles = readConditionalStyles?.(batch);
          for (const [index, entry] of batch.entries()) {
            const { row, column, value, anchor, rowIndex, colIndex } = entry;
            const printable =
              replacement !== undefined && value !== null && typeof value === 'object'
                ? replacement
                : book.format(sheetId, row, column, value);
            const style = styles?.[index] ?? entry.base;
            const merge = mergedCells.get(rowIndex * columns.length + colIndex);
            const css = [
              `grid-area:${rowIndex + 1 + headingOffset}/${colIndex + 1 + headingOffset}/span ${merge?.rowSpan ?? 1}/span ${merge?.colSpan ?? 1}`,
              style.bold && 'font-weight:bold',
              style.italic && 'font-style:italic',
              (style.underline || style.strike) &&
                `text-decoration-line:${style.underline ? 'underline ' : ''}${style.strike ? 'line-through' : ''}`,
              !blackAndWhite && style.color && `color:${style.color}`,
              !blackAndWhite && style.background && `background:${style.background}`,
              style.border &&
                `border:1px solid ${blackAndWhite ? 'black' : (style.borderColor ?? '#687381')}`,
              style.align || typeof value === 'number'
                ? `text-align:${style.align ?? 'right'}`
                : false,
              style.verticalAlign === 'top' && 'align-content:start',
              style.verticalAlign === 'bottom' && 'align-content:end',
              style.fontSize && `font-size:${style.fontSize * scale}px`,
              style.wrap && 'white-space:pre-wrap;overflow-wrap:anywhere',
            ]
              .filter(Boolean)
              .join(';');
            const html = `<div class="cell"${printable ? ` data-cell="${anchor}"` : ''} style="${css}">${escapeHTML(printable)}</div>`;
            markupLength += html.length;
            assert(
              markupLength <= maxPrintCharacters,
              'LIMIT_EXCEEDED',
              'Print document is too large',
            );
            cells.push(html);
          }
          batch.length = 0;
        };
        for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
          for (let colIndex = 0; colIndex < columns.length; colIndex++) {
            if (mergedCells.get(rowIndex * columns.length + colIndex) === null) continue;
            batch.push(readCell(rowIndex, colIndex));
            if (batch.length === 1024) renderBatch();
          }
        }
        if (batch.length) renderBatch();
        const labels = headings
          ? columns
              .map(
                ({ index }, position) =>
                  `<div class="heading" data-print-heading="column" style="grid-area:1/${position + 2}">${columnName(index)}</div>`,
              )
              .join('') +
            rows
              .map(
                ({ index }, position) =>
                  `<div class="heading" data-print-heading="row" style="grid-area:${position + 2}/1">${index + 1}</div>`,
              )
              .join('')
          : '';
        markupLength += labels.length;
        assert(markupLength <= maxPrintCharacters, 'LIMIT_EXCEEDED', 'Print document is too large');
        const rowTracks = (headings ? `${headingHeight}px ` : '') + sizes(rows, scale);
        const columnTracks = (headings ? `${headingWidth}px ` : '') + sizes(columns, scale);
        const defaultFooter =
          firstNumber.data === 1 ? `${printedNumber} / ${pageCount}` : `Page ${printedNumber}`;
        pages.push(`<section class="page" aria-label="Page ${printedNumber}">
${pageLabels ? `<header>${escapedName}</header>` : printBand('header', pageText.header, data.name, printedNumber, pageCount)}
<div class="page-body"><div class="grid" style="grid-template-rows:${rowTracks};grid-template-columns:${columnTracks}">${labels}${cells.join('')}</div></div>
${pageLabels ? `<footer>${defaultFooter}</footer>` : printBand('footer', pageText.footer, data.name, printedNumber, pageCount)}
</section>`);
      }
    }
    const report: PrintReport = {
      pages: pageCount,
      scale: scale * 100,
      errorCells: errors.size,
      warnings: [],
    };
    if (errors.size)
      report.warnings.push(
        `${errors.size} ${errors.size === 1 ? 'cell contains' : 'cells contain'} spreadsheet errors: ${[...errors].slice(0, 8).join(', ')}${errors.size > 8 ? ', …' : ''}.`,
      );
    if (scale < 0.8)
      report.warnings.push('Small print scale. Check text legibility before printing.');
    if (hasExtraSpace)
      report.warnings.push(
        'The layout leaves extra space for the header or footer to avoid covering cells.',
      );

    const text = `<!doctype html>
<html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'">
<title>${escapedName}</title>
<style>
@page { size: ${width}px ${height}px; margin: 0 }
* { box-sizing: border-box }
body { margin: 0; font-family: system-ui, sans-serif }
.controls { background: #f8fafc; padding: 16px; border-bottom: 1px solid #b8c2cc }
.controls button { font: inherit; font-weight: 600; padding: 6px 14px }
.controls p:empty { display: none }
.page { position: relative; width: ${Math.floor(width) - 1}px; height: ${Math.floor(height) - 1}px; padding: ${padding.map((value) => `${value}px`).join(' ')}; background: white; color: ${blackAndWhite ? 'black' : '#192635'}; --print-rule: ${blackAndWhite ? '#aaa' : '#abb5bf'}; --print-grid: ${blackAndWhite ? '#ccc' : '#d0d7de'} }
.page header { height: ${printHeaderHeight}px; font-size: 14px; font-weight: 600 }
.page footer { position: absolute; left: ${printMargin}px; right: ${printMargin}px; bottom: ${printMargin}px; padding-top: 6px; border-top: 1px solid var(--print-rule); text-align: right; font-size: 10px }
.page .print-band { position: absolute; left: ${bands.data.alignWithMargins === false ? 0 : left}px; right: ${bands.data.alignWithMargins === false ? 0 : right}px; height: ${bandHeight}px; display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 4px; align-items: center; font-size: ${(40 / 3) * bandScale}px; font-weight: normal; white-space: pre; border: 0; padding: 0; text-align: left }
header.print-band { top: ${headerOffset}px }
.page footer.print-band { bottom: ${footerOffset}px }
.print-band span { overflow: hidden; text-overflow: ellipsis }
.print-band span:nth-child(2) { text-align: center }
.print-band span:nth-child(3) { text-align: right }
.page-body { display: flex; height: ${bodyHeight}px; align-items: ${layout.appearance?.verticalCentered ? 'center' : 'flex-start'}; justify-content: ${layout.appearance?.horizontalCentered ? 'center' : 'flex-start'} }
.grid { display: grid; flex: none; width: max-content; ${gridLines ? 'border: solid var(--print-rule); border-width: 1px 0 0 1px' : ''} }
.cell { overflow: hidden; align-content: safe center; white-space: pre; ${gridLines ? 'border: solid var(--print-grid); border-width: 0 1px 1px 0;' : ''} padding-inline: ${4 * scale}px; font-size: ${12 * scale}px; line-height: 1.25 }
.heading { overflow: hidden; align-content: safe center; text-align: center; font-size: 10px; white-space: nowrap }
@media screen { body { background: #e8edf1 } .page { margin: 16px auto; box-shadow: 0 1px 4px #9ca8b3 } }
@media print { .controls { display: none } .page { break-inside: avoid; print-color-adjust: exact } .page + .page { break-before: page } }
</style>
<div class="controls"><button type="button" id="print">Print / Save as PDF</button>
${report.warnings.map((warning) => `<p>${escapeHTML(warning)}</p>`).join('')}
<p id="overflow" role="status"></p></div>
<main>${pages.join('\n')}</main>
<script>${measure}</script>
</html>`;
    return { text, report };
  } finally {
    book.dispose();
  }
}
