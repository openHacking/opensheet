import { hasPrintWorksheetSettings, patchWorksheetPrint } from './xlsx-print.js';
import {
  address,
  OpenSheetError,
  type NamedRangeWorkbookFile,
  type NativeWorkbookFile,
  type WorkbookFile,
} from '@opensheetjs/core';
import { buildSheetJS, canWriteFreeze } from './export.js';
import { add, finish } from './report.js';
import { unsupportedXlsxSheetName, XLSX_SHEET_NAME_MESSAGE } from './sheet-name.js';
import {
  planListRanges,
  planValidationExport,
  reportValidationExport,
} from './validation-export.js';
import { planConditionalExport, reportConditionalExport } from './conditional-export.js';
import { generatedStylesPath, generatedWorksheetPaths } from './worksheet-losses.js';
import {
  patchBaseStyles,
  planBaseStyleExport,
  reportBaseStyleExport,
} from './base-style-export.js';
import type { AdapterOptions, CompatibilityReport, SheetJSWorkbook } from './types.js';
import { patchWorksheetFilter, type WorksheetFilterExport } from './worksheet-filter-export.js';

interface Archive {
  FullPaths: string[];
  FileIndex: Array<{ content?: Uint8Array }>;
}
/** A SheetJS-compatible writer is injected so the adapter does not bundle it. */
export interface XlsxWriter {
  write(
    book: SheetJSWorkbook,
    options: { type: 'array'; bookType: 'xlsx'; compression?: boolean; bookSST?: boolean },
  ): unknown;
  CFB: {
    read(data: Uint8Array, options: { type: 'array' }): Archive;
    write(archive: Archive, options: { type: 'array'; fileType: 'zip' }): unknown;
    utils: { cfb_add(archive: Archive, name: string, content: Uint8Array): unknown };
  };
}

function bytes(value: unknown): Uint8Array {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  throw new OpenSheetError('INVALID_ARGUMENT', 'XLSX writer returned invalid bytes');
}

// SheetJS normally writes stored ZIP entries. Do not inflate an unexpectedly compressed
// archive: the byte-size cap would otherwise say nothing about the allocation required.
function isStoredZip(data: Uint8Array): boolean {
  if (data.length < 22) return false;
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let end = data.length - 22;
  const lower = Math.max(0, data.length - 22 - 65535);
  while (
    end >= lower &&
    (view.getUint32(end, true) !== 0x06054b50 ||
      end + 22 + view.getUint16(end + 20, true) !== data.length)
  )
    end--;
  if (end < lower || view.getUint16(end + 4, true) !== 0 || view.getUint16(end + 6, true) !== 0)
    return false;
  const count = view.getUint16(end + 10, true);
  const size = view.getUint32(end + 12, true);
  let offset = view.getUint32(end + 16, true);
  if (count !== view.getUint16(end + 8, true) || offset + size !== end) return false;
  for (let i = 0; i < count; i++) {
    if (offset + 46 > end || view.getUint32(offset, true) !== 0x02014b50) return false;
    const flags = view.getUint16(offset + 8, true);
    const local = view.getUint32(offset + 42, true);
    const payloadSize = view.getUint32(offset + 20, true);
    if (
      (flags & ~0x800) !== 0 ||
      view.getUint16(offset + 10, true) !== 0 ||
      view.getUint32(offset + 20, true) !== view.getUint32(offset + 24, true)
    )
      return false;
    if (
      local + 30 > end ||
      view.getUint32(local, true) !== 0x04034b50 ||
      view.getUint16(local + 6, true) !== flags ||
      view.getUint16(local + 8, true) !== 0 ||
      view.getUint32(local + 18, true) !== payloadSize ||
      view.getUint32(local + 22, true) !== payloadSize ||
      local +
        30 +
        view.getUint16(local + 26, true) +
        view.getUint16(local + 28, true) +
        payloadSize >
        end - size
    )
      return false;
    offset +=
      46 +
      view.getUint16(offset + 28, true) +
      view.getUint16(offset + 30, true) +
      view.getUint16(offset + 32, true);
  }
  return offset === end;
}

function paneXml(rows: number, columns: number, viewAttributes: string): string {
  const active = rows && columns ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight';
  const pane = `<pane${columns ? ` xSplit="${columns}"` : ''}${rows ? ` ySplit="${rows}"` : ''} topLeftCell="${address(rows, columns)}" activePane="${active}" state="frozen"/>`;
  const selections =
    rows && columns
      ? '<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight"/>'
      : `<selection pane="${active}"/>`;
  return `<sheetViews><sheetView workbookViewId="0"${viewAttributes}>${pane}${selections}</sheetView></sheetViews>`;
}

function generatedXml(files: NonNullable<SheetJSWorkbook['files']>, path: string) {
  const content = files[path]?.content;
  if (!(content instanceof Uint8Array))
    throw new OpenSheetError('INVALID_ARGUMENT', 'Missing generated XLSX XML part');
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(content);
  } catch {
    throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid generated XLSX XML encoding');
  }
}

/** Write XLSX bytes with representable worksheet rules and panes. */
export function writeXlsx(
  source: NativeWorkbookFile,
  writer: XlsxWriter,
  options: AdapterOptions = {},
) {
  const nativeSheets = source.schemaVersion === 3 ? [] : source.sheets;
  const input: WorkbookFile | NamedRangeWorkbookFile =
    source.schemaVersion === 5
      ? {
          ...source,
          schemaVersion: 3,
          sheets: source.sheets.map(
            ({ validation: _validation, conditionalFormats: _formats, ...sheet }) => sheet,
          ),
        }
      : source.schemaVersion === 4
        ? {
            ...source,
            schemaVersion: 3,
            sheets: source.sheets.map(({ validation: _validation, ...sheet }) => sheet),
          }
        : source;
  const relaxed = { ...options, unsupported: undefined };
  const validations = new Map<
    string,
    { id: string; plan: ReturnType<typeof planValidationExport> }
  >();
  const formats = new Map<string, number>();
  const baseStyles = planBaseStyleExport();
  const filters = new Map<string, WorksheetFilterExport>();
  const patchedFilters = new Set<string>();
  const printSheets = input.sheets.filter(
    (sheet) => sheet.printSettings && hasPrintWorksheetSettings(sheet.printSettings),
  );
  const printSettings = new Map(printSheets.map((sheet) => [sheet.name, sheet.printSettings!]));
  const patchedPrints = new Set<string>();
  const tabs = new Map(
    input.sheets.flatMap((sheet) =>
      sheet.tabColor ? [[sheet.name, sheet.tabColor] as const] : [],
    ),
  );
  const patchedTabs = new Set<string>();
  const hiddenGridLines = new Set(
    input.sheets.filter(({ showGridLines }) => showGridLines === false).map(({ name }) => name),
  );
  const patchedGridLines = new Set<string>();
  const formulaViews = new Set(
    input.sheets.filter(({ showFormulas }) => showFormulas === true).map(({ name }) => name),
  );
  const patchedFormulaViews = new Set<string>();
  const hiddenZeros = new Set(
    input.sheets.filter(({ showZeros }) => showZeros === false).map(({ name }) => name),
  );
  const patchedZeroViews = new Set<string>();
  const hiddenHeaders = new Set(
    input.sheets
      .filter(({ showRowColHeaders }) => showRowColHeaders === false)
      .map(({ name }) => name),
  );
  const patchedHeaders = new Set<string>();
  const zoomViews = new Map(
    input.sheets.flatMap(({ zoomScale, name }) =>
      zoomScale === undefined ? [] : [[name, zoomScale] as const],
    ),
  );
  const patchedZoomViews = new Set<string>();
  const conditionals = new Map<
    string,
    { id: string; plan: ReturnType<typeof planConditionalExport> }
  >();
  const prepareRules = (listRange?: ReturnType<typeof planListRanges>['add']) => {
    for (const sheet of nativeSheets) {
      const plan = planValidationExport(sheet, source.dateSystem, listRange);
      if (plan.total) validations.set(sheet.name, { id: sheet.id, plan });
    }
    if (source.schemaVersion === 5 || source.schemaVersion === 6)
      for (const sheet of source.sheets) {
        const plan = planConditionalExport(sheet, formats);
        if (plan.total) conditionals.set(sheet.name, { id: sheet.id, plan });
      }
  };
  const complete = (
    report: CompatibilityReport,
    status: 'preflight' | 'patched' | 'skipped',
    baseStatus = status,
  ) => {
    for (const { id, plan } of validations.values())
      reportValidationExport(report, id, plan, status);
    for (const { id, plan } of conditionals.values())
      reportConditionalExport(report, id, plan, status);
    reportBaseStyleExport(report, baseStyles, baseStatus);
    for (const sheet of input.sheets) {
      if (!formulaViews.has(sheet.name)) continue;
      const available = status === 'preflight' || patchedFormulaViews.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_FORMULA_VIEW_EXPORTED' : 'XLSX_FORMULA_VIEW_NOT_EXPORTED',
        feature: 'worksheet-formula-view',
        action: available ? 'preserved' : 'dropped',
        severity: available ? 'info' : 'warning',
        message: available
          ? 'Worksheet formula view written to XLSX'
          : 'Worksheet formula view could not be written to XLSX',
        sheetId: sheet.id,
      });
    }
    for (const sheet of input.sheets) {
      if (!hiddenGridLines.has(sheet.name)) continue;
      const available = status === 'preflight' || patchedGridLines.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_GRIDLINES_EXPORTED' : 'XLSX_GRIDLINES_NOT_EXPORTED',
        feature: 'worksheet-gridlines',
        action: available ? 'preserved' : 'dropped',
        severity: available ? 'info' : 'warning',
        message: available
          ? 'Worksheet gridline visibility written to XLSX'
          : 'Worksheet gridline visibility could not be written to XLSX',
        sheetId: sheet.id,
      });
    }
    for (const sheet of input.sheets) {
      if (!hiddenZeros.has(sheet.name)) continue;
      const available = status === 'preflight' || patchedZeroViews.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_ZERO_VIEW_EXPORTED' : 'XLSX_ZERO_VIEW_NOT_EXPORTED',
        feature: 'worksheet-zero-view',
        action: available ? 'preserved' : 'dropped',
        severity: available ? 'info' : 'warning',
        message: available
          ? 'Worksheet zero-value visibility written to XLSX'
          : 'Worksheet zero-value visibility could not be written to XLSX',
        sheetId: sheet.id,
      });
    }
    for (const sheet of input.sheets) {
      if (!hiddenHeaders.has(sheet.name)) continue;
      const available = status === 'preflight' || patchedHeaders.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_SCREEN_HEADERS_EXPORTED' : 'XLSX_SCREEN_HEADERS_NOT_EXPORTED',
        feature: 'worksheet-screen-headers',
        action: available ? 'preserved' : 'dropped',
        severity: available ? 'info' : 'warning',
        message: available
          ? 'Worksheet row and column headings written to XLSX'
          : 'Worksheet row and column headings could not be written to XLSX',
        sheetId: sheet.id,
      });
    }
    for (const sheet of input.sheets) {
      if (!zoomViews.has(sheet.name)) continue;
      const available = status === 'preflight' || patchedZoomViews.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_VIEW_ZOOM_EXPORTED' : 'XLSX_VIEW_ZOOM_NOT_EXPORTED',
        feature: 'worksheet-view-zoom',
        action: available ? 'preserved' : 'dropped',
        severity: available ? 'info' : 'warning',
        message: available
          ? 'Worksheet zoom written to XLSX'
          : 'Worksheet zoom could not be written to XLSX',
        sheetId: sheet.id,
      });
    }
    for (const sheet of input.sheets) {
      if (!tabs.has(sheet.name)) continue;
      const available = status === 'preflight' || patchedTabs.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_TAB_COLOR_EXPORTED' : 'XLSX_TAB_COLOR_NOT_EXPORTED',
        feature: 'worksheet-tab-color',
        action: available ? 'preserved' : 'dropped',
        severity: available ? 'info' : 'warning',
        message: available
          ? 'Worksheet tab color written to XLSX'
          : 'Worksheet tab color could not be written to XLSX',
        sheetId: sheet.id,
      });
    }
    for (const sheet of input.sheets) {
      const plan = filters.get(sheet.name);
      if (!plan) continue;
      const available = status === 'preflight' || patchedFilters.has(sheet.name);
      add(report, {
        code: available ? 'XLSX_WORKSHEET_FILTER_EXPORTED' : 'XLSX_WORKSHEET_FILTER_PATCH_SKIPPED',
        feature: 'worksheet-filter',
        action: available ? 'approximated' : 'dropped',
        severity: 'warning',
        message: available
          ? 'Worksheet filter written with hidden row flags. Other editors may match values differently'
          : 'Worksheet filter and calculated visibility could not be written to XLSX',
        sheetId: sheet.id,
        address: address(plan.range.startRow, plan.range.startColumn),
      });
    }
    for (const sheet of printSheets) {
      const available = status === 'preflight' || patchedPrints.has(sheet.name);
      const scale = sheet.printSettings?.scale;
      const approximated =
        scale !== undefined && (typeof scale !== 'number' || !Number.isInteger(scale));
      add(report, {
        code: !available
          ? 'XLSX_PRINT_SETTINGS_NOT_EXPORTED'
          : approximated
            ? 'XLSX_PRINT_SCALE_APPROXIMATED'
            : 'XLSX_PRINT_SETTINGS_EXPORTED',
        feature: 'worksheet-print',
        action: !available ? 'dropped' : approximated ? 'approximated' : 'preserved',
        severity: available && !approximated ? 'info' : 'warning',
        message: !available
          ? 'One or more worksheet print settings could not be written to XLSX'
          : scale === 'fit-width'
            ? 'XLSX fit to width may paginate differently or override manual breaks'
            : scale === 'fit-page'
              ? 'XLSX fit to one page may scale differently in other editors'
              : scale === 'fit-height'
                ? 'XLSX fit to height may scale or paginate differently in other editors'
                : typeof scale === 'object'
                  ? 'XLSX print page limits may scale or paginate differently in other editors'
                  : approximated
                    ? 'XLSX fixed print scale was rounded to a whole percentage'
                    : 'Worksheet print settings written to XLSX',
        sheetId: sheet.id,
      });
    }
    finish(report, options);
    return report;
  };
  if (input.sheets.some((sheet) => unsupportedXlsxSheetName(sheet.name))) {
    // Preserve the complete compatibility report without retaining a second,
    // fully materialized copy of all cells in a SheetJS worksheet.
    const rejected = buildSheetJS(input, relaxed, true, true, false, undefined, undefined, true);
    prepareRules(planListRanges(rejected.workbook).add);
    throw new OpenSheetError(
      'UNSUPPORTED_FEATURE',
      XLSX_SHEET_NAME_MESSAGE,
      complete(rejected.report, 'preflight'),
    );
  }
  const prepared = buildSheetJS(
    input,
    relaxed,
    true,
    false,
    true,
    baseStyles.capture,
    filters,
    true,
  );
  const listRanges = planListRanges(prepared.workbook);
  prepareRules(listRanges.add);
  if (prepared.xlsxTextTooLong)
    throw new OpenSheetError(
      'UNSUPPORTED_FEATURE',
      `XLSX text cells must not exceed 32,767 UTF-16 code units; shorten the affected cells before exporting. First location: ${prepared.xlsxTextTooLong.sheetName}!${prepared.xlsxTextTooLong.address}`,
      complete(prepared.report, 'preflight'),
    );
  if (options.unsupported === 'strict') {
    const incompatible =
      prepared.report.summary.approximated ||
      prepared.report.summary.dropped ||
      prepared.report.summary.blocked;
    if (
      incompatible ||
      filters.size > 0 ||
      printSheets.some(
        ({ printSettings }) =>
          printSettings?.scale !== undefined &&
          (typeof printSettings.scale !== 'number' || !Number.isInteger(printSettings.scale)),
      ) ||
      Array.from(baseStyles.sheets.values()).some(({ omitted }) => omitted > 0) ||
      Array.from(validations.values()).some(
        ({ plan }) => plan.mapped < plan.total || plan.lists > 0 || plan.textLengths > 0,
      ) ||
      Array.from(conditionals.values()).some(
        ({ plan }) =>
          plan.mapped < plan.total ||
          plan.stopRules > 0 ||
          plan.textRules > 0 ||
          plan.formulaRules > 0,
      )
    )
      complete(prepared.report, 'preflight');
  }
  const sheetsWithValidationXml = Array.from(validations.values()).filter(
    ({ plan }) => plan.mapped,
  ).length;
  const sheetsWithConditionalXml = Array.from(conditionals.values()).filter(
    ({ plan }) => plan.mapped,
  ).length;
  // SheetJS 0.20.3 unescapes t="str" values twice, but shared strings once.
  const writeOptions = {
    type: 'array',
    bookType: 'xlsx',
    ...(prepared.needsSharedStrings ? { bookSST: true } : {}),
  } as const;
  const attachedLists = listRanges.attach();
  const original = bytes(
    writer.write(prepared.workbook, {
      ...writeOptions,
      ...(listRanges.needsSharedStrings ? { bookSST: true } : {}),
    }),
  );
  const freezes = new Map<string, { rows: number; columns: number }>();
  for (const sheet of input.sheets) {
    const rows = sheet.rows.order.reduce((sum, [, count]) => sum + count, 0);
    const columns = sheet.columns.order.reduce((sum, [, count]) => sum + count, 0);
    if ((sheet.freeze.rows || sheet.freeze.columns) && canWriteFreeze(sheet.freeze, rows, columns))
      freezes.set(sheet.name, sheet.freeze);
  }
  // Keep the repacking budget unchanged. A compressed fallback can still fit the
  // playground's input limit while dropping features that require patching.
  if (original.byteLength > 20 * 1024 * 1024) {
    const fallback = freezes.size
      ? buildSheetJS(input, relaxed, false, true, false, () => false, filters, true).report
      : prepared.report;
    const report = complete(fallback, 'skipped');
    if (attachedLists) listRanges.detach();
    const compressed = bytes(
      writer.write(prepared.workbook, { ...writeOptions, compression: true }),
    );
    return {
      bytes: attachedLists || compressed.byteLength < original.byteLength ? compressed : original,
      report,
    };
  }
  if (
    !freezes.size &&
    !sheetsWithValidationXml &&
    !sheetsWithConditionalXml &&
    !filters.size &&
    !tabs.size &&
    !hiddenGridLines.size &&
    !formulaViews.size &&
    !hiddenZeros.size &&
    !hiddenHeaders.size &&
    !zoomViews.size &&
    !printSettings.size &&
    !baseStyles.hasTargets()
  )
    return { bytes: original, report: complete(prepared.report, 'skipped') };
  if (!isStoredZip(original)) {
    if (attachedLists) listRanges.detach();
    return {
      bytes: attachedLists ? bytes(writer.write(prepared.workbook, writeOptions)) : original,
      report: complete(
        freezes.size
          ? buildSheetJS(input, relaxed, false, true, false, () => false, filters, true).report
          : prepared.report,
        'skipped',
      ),
    };
  }
  const archive = writer.CFB.read(original, { type: 'array' });
  if (
    !archive ||
    !Array.isArray(archive.FullPaths) ||
    !Array.isArray(archive.FileIndex) ||
    archive.FullPaths.length !== archive.FileIndex.length
  )
    throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid generated XLSX archive');
  const files: NonNullable<SheetJSWorkbook['files']> = Object.create(null);
  for (let i = 0; i < archive.FullPaths.length; i++) {
    const path = archive.FullPaths[i];
    if (!path.startsWith('Root Entry/'))
      throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid generated XLSX path');
    const name = path.slice('Root Entry/'.length);
    if (!name || name === '\u0001Sh33tJ5') continue;
    if (Object.hasOwn(files, name))
      throw new OpenSheetError('INVALID_ARGUMENT', 'Duplicate generated XLSX path');
    files[name] = archive.FileIndex[i];
  }
  const mappings = generatedWorksheetPaths(files, prepared.workbook.SheetNames);
  let stylesPath: string | undefined;
  let originalStyles: string | undefined;
  if (formats.size || baseStyles.hasTargets()) {
    try {
      stylesPath = generatedStylesPath(files);
      originalStyles = generatedXml(files, stylesPath);
    } catch (error) {
      if (formats.size || !(error instanceof OpenSheetError)) throw error;
    }
  }
  const basePatch =
    baseStyles.hasTargets() && originalStyles
      ? patchBaseStyles(originalStyles, mappings, baseStyles, (path) => generatedXml(files, path))
      : undefined;
  if (
    !basePatch &&
    !freezes.size &&
    !sheetsWithValidationXml &&
    !sheetsWithConditionalXml &&
    !filters.size &&
    !tabs.size &&
    !hiddenGridLines.size &&
    !formulaViews.size &&
    !hiddenZeros.size &&
    !hiddenHeaders.size &&
    !zoomViews.size &&
    !printSettings.size
  )
    return { bytes: original, report: complete(prepared.report, 'skipped') };
  let stylesheet = basePatch?.stylesheet ?? originalStyles;
  if (formats.size && stylesheet) {
    const marker = '<dxfs count="0"/>';
    const index = stylesheet.indexOf(marker);
    if (
      index < 0 ||
      !stylesheet.endsWith('</styleSheet>') ||
      [...stylesheet.matchAll(/<(?:[\w.-]+:)?dxfs(?=[\s/>])/g)].length !== 1
    )
      throw new OpenSheetError(
        'INVALID_ARGUMENT',
        'Unexpected generated XLSX differential styles layout',
      );
    const dxfs = `<dxfs count="${formats.size}">${[...formats.keys()].join('')}</dxfs>`;
    stylesheet = stylesheet.replace(marker, dxfs);
  }
  if (stylesPath && stylesheet && stylesheet !== originalStyles) {
    writer.CFB.utils.cfb_add(archive, `/${stylesPath}`, new TextEncoder().encode(stylesheet));
  }
  const needle = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
  let patchedFreezes = 0;
  let patchedValidations = 0;
  let patchedConditionals = 0;
  for (const [path, name] of mappings) {
    const freeze = freezes.get(name);
    const validation = validations.get(name)?.plan.xml;
    const conditional = conditionals.get(name)?.plan.xml;
    const filter = filters.get(name);
    const styled = basePatch?.worksheets.get(path);
    const print = printSettings.get(name);
    const tabColor = tabs.get(name);
    const hideGridLines = hiddenGridLines.has(name);
    const showFormulas = formulaViews.has(name);
    const hideZeros = hiddenZeros.has(name);
    const hideHeaders = hiddenHeaders.has(name);
    const zoom = zoomViews.get(name);
    if (
      !freeze &&
      !validation &&
      !conditional &&
      !styled &&
      !filter &&
      !print &&
      !tabColor &&
      !hideGridLines &&
      !showFormulas &&
      !hideZeros &&
      !hideHeaders &&
      zoom === undefined
    )
      continue;
    let xml = styled ?? generatedXml(files, path);
    if (freeze || hideGridLines || showFormulas || hideZeros || hideHeaders || zoom !== undefined) {
      const index = xml.indexOf(needle);
      const available = index >= 0 && xml.indexOf(needle, index + needle.length) < 0;
      if (freeze && !available)
        throw new OpenSheetError('INVALID_ARGUMENT', 'Unexpected generated worksheet view');
      if (available) {
        const attributes =
          (hideGridLines ? ' showGridLines="0"' : '') +
          (showFormulas ? ' showFormulas="1"' : '') +
          (hideZeros ? ' showZeros="0"' : '') +
          (hideHeaders ? ' showRowColHeaders="0"' : '') +
          (zoom === undefined ? '' : ` zoomScale="${zoom}" zoomScaleNormal="${zoom}"`);
        xml =
          xml.slice(0, index) +
          (freeze
            ? paneXml(freeze.rows, freeze.columns, attributes)
            : `<sheetViews><sheetView workbookViewId="0"${attributes}/></sheetViews>`) +
          xml.slice(index + needle.length);
        if (freeze) patchedFreezes++;
        if (hideGridLines) patchedGridLines.add(name);
        if (showFormulas) patchedFormulaViews.add(name);
        if (hideZeros) patchedZeroViews.add(name);
        if (hideHeaders) patchedHeaders.add(name);
        if (zoom !== undefined) patchedZoomViews.add(name);
      }
    }
    if (validation || conditional) {
      // The writer emits worksheet children in schema order. Conditional formatting
      // follows mergeCells and precedes validation, hyperlinks and print settings.
      const index = xml.search(/<(?:hyperlinks>|pageMargins\s|ignoredErrors>|\/worksheet>)/);
      if (
        index < 0 ||
        !xml.endsWith('</worksheet>') ||
        /<(?:\w+:)?(?:dataValidations|conditionalFormatting)[\s/>]/.test(xml)
      )
        throw new OpenSheetError('INVALID_ARGUMENT', 'Unexpected generated worksheet rule layout');
      xml = xml.slice(0, index) + (conditional ?? '') + (validation ?? '') + xml.slice(index);
      if (validation) patchedValidations++;
      if (conditional) patchedConditionals++;
    }
    if (filter) {
      const patched = patchWorksheetFilter(xml, filter);
      if (patched) {
        xml = patched;
        patchedFilters.add(name);
      }
    }
    if (print) {
      const patched = patchWorksheetPrint(xml, print);
      if (patched) {
        xml = patched;
        patchedPrints.add(name);
      }
    }
    if (tabColor) {
      const declaration = `<tabColor rgb="FF${tabColor.slice(1).toUpperCase()}"/>`;
      const properties = xml.indexOf('<sheetPr>');
      const dimension = xml.indexOf('<dimension ');
      if (!/<tabColor[\s/>]/.test(xml)) {
        if (properties >= 0) {
          const offset = properties + '<sheetPr>'.length;
          xml = xml.slice(0, offset) + declaration + xml.slice(offset);
          patchedTabs.add(name);
        } else if (dimension >= 0 && !/<sheetPr[\s/>]/.test(xml)) {
          xml =
            xml.slice(0, dimension) + `<sheetPr>${declaration}</sheetPr>` + xml.slice(dimension);
          patchedTabs.add(name);
        }
      }
    }
    writer.CFB.utils.cfb_add(archive, `/${path}`, new TextEncoder().encode(xml));
  }
  if (
    patchedFreezes !== freezes.size ||
    patchedValidations !== sheetsWithValidationXml ||
    patchedConditionals !== sheetsWithConditionalXml
  )
    throw new OpenSheetError('INVALID_ARGUMENT', 'Missing generated worksheet feature target');
  return {
    bytes: bytes(writer.CFB.write(archive, { type: 'array', fileType: 'zip' })),
    report: complete(prepared.report, 'patched', basePatch ? 'patched' : 'skipped'),
  };
}
