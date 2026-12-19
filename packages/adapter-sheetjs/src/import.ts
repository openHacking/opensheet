import {
  importPrintBreaks,
  importPrintMargins,
  importPrintOptions,
  importPrintSetup,
  printNameKind,
  printNamesForSheet,
} from './xlsx-print.js';
import { importPrintText } from './xlsx-print-text.js';
import {
  createWorkbookFile,
  LIMITS,
  OpenSheetError,
  address,
  parseAddress,
  validateWorkbookFile,
  encodeFileCells,
  isSafeLinkTarget,
  type CellRecord,
  type ConditionalRule,
  type NativeWorkbookFile,
  type NamedRange,
  type ValidationEntry,
  type WorkbookFile,
} from '@opensheetjs/core';
import { importCell } from './cells.js';
import { add, finish, report } from './report.js';
import {
  rawWorkbookListNames,
  rawHyperlinkTargets,
  reportWorksheetLosses,
  reportWorksheetStructure,
  worksheetListSource,
  type XlsxTextParts,
  type BaseStyleAudit,
  type ConditionalSources,
  type WorksheetStructure,
} from './worksheet-losses.js';
import { createPrecedenceNormalizer } from './formula.js';
import { inspectXlsxText } from './text-recovery.js';
import { definedNameIndex, referencesDefinedName } from './defined-name-scan.js';
import { planDefinedNameImport, verifiedListNames, type XlsxName } from './defined-name-mapping.js';
import {
  planValidationImport,
  verifiedListSource,
  type XlsxValidationSheet,
} from './validation-import.js';
import { constantBooleanCall } from './validation-formula.js';
import { referencedValidationLabels } from './validation-referenced.js';
import { planConditionalImport, readDifferentialFormat } from './conditional-import.js';
import type { AdapterOptions, CompatibilityReport, Issue, SheetJSWorkbook } from './types.js';
const hyperlinkRelationship =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
function listChoice(cell: any, constant?: boolean, restoredText?: string) {
  if (!cell || cell.F !== undefined || cell.D !== undefined) return;
  if (constant !== undefined) {
    if (
      cell.f !== undefined &&
      (typeof cell.f !== 'string' || constantBooleanCall(cell.f) !== constant)
    )
      return;
    if (
      (cell.t === 'b' && cell.v === constant) ||
      (typeof cell.f === 'string' && cell.v === undefined)
    )
      return constant;
    return;
  }
  if (cell.f !== undefined) return;
  if (cell.t === 's' && typeof cell.v === 'string') return restoredText ?? cell.v;
  if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) return cell.v;
  if (cell.t === 'b' && typeof cell.v === 'boolean') return cell.v;
}
function corroboratedLinkTarget(
  link: any,
  ref: string,
  candidates:
    | {
        links: Map<string, { target: string; byteDecoded: string }>;
        cells: Map<string, { id: string; ref: string; location?: string }>;
      }
    | undefined,
): string | undefined {
  if (!link || typeof link.id !== 'string' || !candidates) return;
  const cell = candidates.cells.get(ref);
  if (!cell || cell.id !== link.id || cell.location !== link.location || link.ref !== cell.ref)
    return;
  const candidate = candidates.links.get(link.id),
    rel = link.Rel;
  if (
    !candidate ||
    !rel ||
    rel.Id !== link.id ||
    rel.Type !== hyperlinkRelationship ||
    rel.TargetMode !== 'External' ||
    typeof rel.Target !== 'string' ||
    (rel.Target !== candidate.target && rel.Target !== candidate.byteDecoded) ||
    (link.location !== undefined && typeof link.location !== 'string')
  )
    return;
  const suffix = link.location ? `#${link.location}` : '';
  if (link.Target !== rel.Target + suffix) return;
  const target = candidate.target + suffix;
  return isSafeLinkTarget(target) ? target : undefined;
}

export function fromSheetJS(
  input: SheetJSWorkbook,
  options: AdapterOptions = {},
): { file: WorkbookFile; report: CompatibilityReport } {
  return convertSheetJS(input, options, undefined);
}

/** Convert verified XLSX rules into native validation metadata when representable. */
export function fromSheetJSWithValidation(
  input: SheetJSWorkbook,
  options: AdapterOptions = {},
): { file: NativeWorkbookFile; report: CompatibilityReport } {
  return convertWithRules(input, options, false);
}

/** Retain representable validation and conditional formatting from verified XLSX parts. */
export function fromSheetJSWithRules(
  input: SheetJSWorkbook,
  options: AdapterOptions = {},
): { file: NativeWorkbookFile; report: CompatibilityReport } {
  return convertWithRules(input, options, true);
}

function convertWithRules(
  input: SheetJSWorkbook,
  options: AdapterOptions,
  conditional: boolean,
): { file: NativeWorkbookFile; report: CompatibilityReport } {
  const retained = new Map<string, ValidationEntry[]>();
  const conditionalFormats = conditional ? new Map<string, ConditionalRule[]>() : undefined;
  const { file, report, namedRanges } = convertSheetJS(
    input,
    options,
    retained,
    conditionalFormats,
  );
  if (namedRanges?.length)
    return {
      file: {
        ...file,
        schemaVersion: 6,
        namedRanges,
        sheets: file.sheets.map((sheet) => ({
          ...sheet,
          validation: retained.get(sheet.id) ?? [],
          conditionalFormats: conditionalFormats?.get(sheet.id) ?? [],
        })),
      },
      report,
    };
  if (conditionalFormats?.size)
    return {
      file: {
        ...file,
        schemaVersion: 5,
        sheets: file.sheets.map((sheet) => ({
          ...sheet,
          validation: retained.get(sheet.id) ?? [],
          conditionalFormats: conditionalFormats.get(sheet.id) ?? [],
        })),
      },
      report,
    };
  return {
    file: retained.size
      ? {
          ...file,
          schemaVersion: 4,
          sheets: file.sheets.map((sheet) => ({
            ...sheet,
            validation: retained.get(sheet.id) ?? [],
          })),
        }
      : file,
    report,
  };
}

function convertSheetJS(
  input: SheetJSWorkbook,
  options: AdapterOptions,
  retained: Map<string, ValidationEntry[]> | undefined,
  retainedConditional?: Map<string, ConditionalRule[]>,
): { file: WorkbookFile; report: CompatibilityReport; namedRanges?: NamedRange[] } {
  if (
    !input ||
    !Array.isArray(input.SheetNames) ||
    input.SheetNames.length < 1 ||
    input.SheetNames.length > LIMITS.sheets
  )
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Invalid number of sheets');
  const definedNames = input.Workbook?.Names;
  if (definedNames != null && !Array.isArray(definedNames))
    throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid defined-name collection');
  if (definedNames)
    for (let i = 0; i < definedNames.length; i++) {
      const entry = definedNames[i];
      if (
        !Object.hasOwn(definedNames, i) ||
        !entry ||
        typeof entry !== 'object' ||
        typeof entry.Name !== 'string' ||
        !entry.Name
      )
        throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid defined-name collection');
    }
  const snapshot = createWorkbookFile();
  snapshot.sheets = [];
  snapshot.dateSystem = input.Workbook?.WBProps?.date1904 ? '1904' : '1900';
  const r = report();
  const names =
    retainedConditional && definedNames?.length
      ? planDefinedNameImport(definedNames as XlsxName[], input.SheetNames)
      : undefined;
  const nameIndex = definedNameIndex(definedNames ?? [], input.SheetNames.length);
  const qualifiedLocalNames = new Map(
    input.SheetNames.flatMap((name, index) => {
      const names = nameIndex.local.get(index);
      return typeof name === 'string' && (names || nameIndex.global.size)
        ? [[name.toUpperCase(), names ?? new Set<string>()] as const]
        : [];
    }),
  );
  if (nameIndex.incomplete)
    add(r, {
      code: 'DEFINED_NAME_SCAN_INCOMPLETE',
      feature: 'defined-name-reference',
      message: 'Some defined names could not be included in the formula reference scan',
      action: 'approximated',
      severity: 'warning',
    });
  const normalize = createPrecedenceNormalizer(!!names);
  const sources = retained && new Map<string, XlsxValidationSheet>();
  const conditionalSources: ConditionalSources | undefined = retainedConditional && {
    sheets: new Map(),
  };
  const textParts: XlsxTextParts = {
    sheets: new Map(),
    incomplete: false,
    entityIncomplete: false,
    richTextIncomplete: false,
  };
  const baseStyles = new Map<string, BaseStyleAudit>();
  const worksheetStructures = new Map<string, WorksheetStructure>();
  const validationParts = retained && new Map<string, Uint8Array>();
  const printDefinitions = ((definedNames ?? []) as XlsxName[]).filter(({ Name }) =>
    printNameKind(Name),
  );
  const rawPrintDefinitions = printDefinitions.length
    ? rawWorkbookListNames(input.files?.['xl/workbook.xml']?.content, input.SheetNames.length)
    : undefined;
  const freezes = reportWorksheetLosses(
    input.files,
    r,
    input.SheetNames,
    input.Workbook?.Sheets,
    sources,
    conditionalSources,
    textParts,
    baseStyles,
    worksheetStructures,
    validationParts,
  );
  const differentialFormats =
    conditionalSources?.styles?.map((xml) =>
      readDifferentialFormat(xml, conditionalSources.colors),
    ) ?? [];
  const textInspection = inspectXlsxText(textParts);
  let lookupListName: ReturnType<typeof verifiedListNames> | null = null;
  const listSheets = new Map<string, ReturnType<typeof verifiedListSource> | undefined>();
  let listSheetBytes = 16 * 1024 * 1024;
  const resolveListSheet = (requested: string) => {
    const matches = input.SheetNames.filter(
      (name) => typeof name === 'string' && name.toUpperCase() === requested.toUpperCase(),
    );
    if (matches.length !== 1) return;
    const [name] = matches;
    if (listSheets.has(name)) return listSheets.get(name);
    listSheets.set(name, undefined);
    const content = validationParts?.get(name);
    const ws = Object.hasOwn(input.Sheets, name) ? input.Sheets[name] : undefined;
    if (
      !content ||
      !ws ||
      textInspection.sheets.has(name) ||
      content.byteLength > Math.min(listSheetBytes, 4 * 1024 * 1024)
    )
      return;
    listSheetBytes -= content.byteLength;
    const source = sources?.get(name) ?? worksheetListSource(content);
    if (!source) return;
    const dense = Array.isArray(ws) ? ws : ws['!data'];
    const resolved = verifiedListSource(source, (row, column, constant) => {
      const ref = address(row, column);
      const cell = Array.isArray(dense)
        ? dense[row]?.[column]
        : Object.hasOwn(ws, ref)
          ? ws[ref]
          : undefined;
      return listChoice(cell, constant);
    });
    listSheets.set(name, resolved);
    return resolved;
  };
  let textRecoveryIncomplete = textInspection.incomplete;
  let entityRecoveryIncomplete = textInspection.entityIncomplete;
  let richTextIncomplete = textInspection.richTextIncomplete;
  const unverifiedText = (kind: 'astral' | 'entities') => {
    if (kind === 'astral') textRecoveryIncomplete = true;
    else entityRecoveryIncomplete = true;
  };
  let rawLinks: ReturnType<typeof rawHyperlinkTargets> | undefined;
  let rawLinksWithAscii: ReturnType<typeof rawHyperlinkTargets> | undefined;
  const styleIds = new Map<WorkbookFile['styles'][number], string>();
  const styleIndices = new Map<string, number>();
  for (const [index, name] of input.SheetNames.entries()) {
    const ws =
      input.Sheets && typeof input.Sheets === 'object' && Object.hasOwn(input.Sheets, name)
        ? input.Sheets[name]
        : undefined;
    if (!ws || typeof ws !== 'object') {
      const label = typeof name === 'string' && name.length <= 31 ? ` ${JSON.stringify(name)}` : '';
      throw new OpenSheetError(
        'INVALID_ARGUMENT',
        `Missing worksheet${label}; the file may be incomplete or the parser could not read it`,
      );
    }
    let maxRow = 1,
      maxCol = 1;
    if (names) {
      maxRow = Math.max(maxRow, names.dimensions[index].rows);
      maxCol = Math.max(maxCol, names.dimensions[index].columns);
    }
    const textAudit = textInspection.sheets.get(name);
    const repairedTexts = textAudit?.repairs;
    const inlineRuns = textAudit?.richText;
    const recoveredText = (cell: any, ref: string) => {
      const proof = repairedTexts?.get(ref);
      if (
        proof &&
        cell.t === 's' &&
        cell.f === undefined &&
        cell.F === undefined &&
        cell.D === undefined &&
        cell.v === proof.observed
      )
        return proof.value;
    };
    const collect = (row: number, col: number, c: any) => {
      if (c === undefined || c === null) return;
      if (row >= LIMITS.rows || col >= LIMITS.columns)
        throw new OpenSheetError('LIMIT_EXCEEDED', 'Workbook exceeds preview limits');
      maxRow = Math.max(maxRow, row + 1);
      maxCol = Math.max(maxCol, col + 1);
    };
    const hasDense = Array.isArray(ws) || Object.hasOwn(ws, '!data');
    const dense = Array.isArray(ws) ? ws : hasDense ? ws['!data'] : undefined;
    const visitCells = (visit: (row: number, col: number, cell: any) => void) => {
      if (hasDense) {
        if (!Array.isArray(dense))
          throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid dense worksheet data');
        if (dense.length > LIMITS.rows)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Dense worksheet too large');
        for (let row = 0; row < dense.length; row++) {
          if (dense[row] === undefined || dense[row] === null) continue;
          if (!Array.isArray(dense[row]))
            throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid dense worksheet row');
          if (dense[row].length > LIMITS.columns)
            throw new OpenSheetError('LIMIT_EXCEEDED', 'Too many columns');
          for (let col = 0; col < dense[row].length; col++) visit(row, col, dense[row][col]);
        }
      } else {
        for (const a of Object.keys(ws)) {
          if (a.startsWith('!')) continue;
          const p = parseAddress(a);
          visit(p.row, p.column, ws[a]);
        }
      }
    };
    visitCells(collect);
    const merges =
      Object.hasOwn(ws, '!merges') && Array.isArray(ws['!merges']) ? ws['!merges'] : [];
    if (merges.length > 10000) throw new OpenSheetError('LIMIT_EXCEEDED', 'Too many merged ranges');
    for (const m of merges) {
      if (!m.s || !m.e) throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid merge');
      maxRow = Math.max(maxRow, m.e.r + 1);
      maxCol = Math.max(maxCol, m.e.c + 1);
    }
    const rowMeta = (Object.hasOwn(ws, '!rows') && ws['!rows']) || [],
      colMeta = (Object.hasOwn(ws, '!cols') && ws['!cols']) || [];
    maxRow = Math.max(maxRow, rowMeta.length);
    maxCol = Math.max(maxCol, colMeta.length);
    const freeze = freezes.get(name);
    if (freeze) {
      maxRow = Math.max(maxRow, freeze.rows + 1);
      maxCol = Math.max(maxCol, freeze.columns + 1);
    }
    const conditional = conditionalSources?.sheets.get(name);
    const conditionalPlan = conditional && planConditionalImport(conditional, differentialFormats);
    if (conditionalPlan) {
      maxRow = Math.max(maxRow, conditionalPlan.dependencyRows);
      maxCol = Math.max(maxCol, conditionalPlan.dependencyColumns);
      for (const { range } of conditionalPlan.rules) {
        maxRow = Math.max(maxRow, range.endRow);
        maxCol = Math.max(maxCol, range.endColumn);
      }
    }
    const structure = worksheetStructures.get(name);
    if (structure?.filter?.native && Object.hasOwn(ws, '!fullref')) {
      delete structure.filter.native;
      structure.incomplete = true;
    }
    const print = printNamesForSheet(name, index, printDefinitions, rawPrintDefinitions);
    if (print.range) {
      maxRow = Math.max(maxRow, print.range.endRow);
      maxCol = Math.max(maxCol, print.range.endColumn);
    }
    const inspection = structure?.print;
    let approximatePrintText = false;
    let unspecifiedEvenPrintText = false;
    if (inspection && !inspection.incomplete) {
      const margins = importPrintMargins(inspection.source.pageMargins);
      if (margins) {
        print.margins = margins;
        inspection.settings.delete('XLSX_PRINT_MARGINS_DROPPED');
      }
      const appearance = importPrintOptions(inspection.source.printOptions);
      if (appearance) {
        print.appearance = appearance;
        inspection.settings.delete('XLSX_PRINT_OPTIONS_DROPPED');
      }
      const text = importPrintText(inspection.source.headerFooter);
      if (text) {
        if (
          text.settings.header ||
          text.settings.footer ||
          text.settings.first ||
          text.settings.even
        )
          print.headerFooter = text.settings;
        approximatePrintText = text.formatted;
        unspecifiedEvenPrintText = text.unspecifiedEven;
        inspection.settings.delete('XLSX_PRINT_HEADER_FOOTER_DROPPED');
      }
      if (importPrintSetup(inspection.source, print))
        inspection.settings.delete('XLSX_PRINT_PAGE_SETUP_DROPPED');
      if (importPrintBreaks(inspection.source, print))
        inspection.settings.delete('XLSX_PRINT_PAGE_BREAKS_DROPPED');
    }
    const nativeFilter = structure?.filter?.native;
    if (nativeFilter) {
      maxRow = Math.max(maxRow, nativeFilter.range.endRow);
      maxCol = Math.max(maxCol, nativeFilter.range.endColumn);
    }
    const sh = createWorkbookFile({
      sheets: [{ name, rows: Math.max(100, maxRow), columns: Math.max(26, maxCol) }],
    }).sheets[0];
    if (freeze) sh.freeze = freeze;
    if (structure?.tabColor) sh.tabColor = structure.tabColor.rgb;
    if (structure?.showGridLines === false) sh.showGridLines = false;
    if (structure?.showFormulas === true) sh.showFormulas = true;
    if (structure?.showZeros === false) sh.showZeros = false;
    if (structure?.showRowColHeaders === false) sh.showRowColHeaders = false;
    if (typeof structure?.zoomScale === 'number') sh.zoomScale = structure.zoomScale;
    if (Object.keys(print).length) {
      sh.printSettings = print;
      add(r, {
        code: 'XLSX_PRINT_SETTINGS_IMPORTED',
        feature: 'worksheet-print',
        message: 'Worksheet print settings imported',
        action: 'preserved',
        severity: 'info',
        sheetId: sh.id,
      });
      if (typeof print.scale === 'object')
        add(r, {
          code: 'XLSX_PRINT_PAGE_LIMITS_APPROXIMATED',
          feature: 'worksheet-print',
          message: 'Print page limits imported. Other editors may scale or paginate differently',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
        });
      else if (typeof print.scale === 'string')
        add(r, {
          code: `XLSX_PRINT_${print.scale.toUpperCase().replace('-', '_')}_APPROXIMATED`,
          feature: 'worksheet-print',
          message:
            print.scale === 'fit-page'
              ? 'Fit to one page imported. Other editors may scale differently'
              : print.scale === 'fit-height'
                ? 'Fit to height imported. Other editors may scale or paginate differently'
                : 'Fit to width imported. Other editors may scale or paginate differently',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
        });
      if (approximatePrintText)
        add(r, {
          code: 'XLSX_PRINT_HEADER_FOOTER_FONT_APPROXIMATED',
          feature: 'worksheet-print',
          message: 'Print header and footer text was imported without its font formatting',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
        });
      if (unspecifiedEvenPrintText)
        add(r, {
          code: 'XLSX_PRINT_EVEN_BAND_APPROXIMATED',
          feature: 'worksheet-print',
          message:
            'An omitted even-page header or footer is imported as blank. Other readers may repeat the ordinary text',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
        });
      if (
        print.rowBreaks?.length &&
        print.columnBreaks?.length &&
        !print.pageOrder &&
        !inspection?.source.pageSetup?.has('pageOrder')
      )
        add(r, {
          code: 'XLSX_PRINT_PAGE_ORDER_APPROXIMATED',
          feature: 'worksheet-print',
          message: 'Printed pages run across columns before continuing down rows',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
        });
    }
    if (nativeFilter) sh.filter = nativeFilter;
    const hidden = input.Workbook?.Sheets?.[index]?.Hidden;
    sh.hidden = !!hidden;
    if (hidden === 2) {
      sh.veryHidden = true;
      add(r, {
        code: 'XLSX_VERY_HIDDEN_SHEET_IMPORTED',
        feature: 'worksheet-visibility',
        message: 'Very hidden worksheet imported',
        action: 'preserved',
        severity: 'info',
        sheetId: sh.id,
      });
    }
    snapshot.sheets.push(sh);
    if (structure) reportWorksheetStructure(r, structure, sh.id);
    const baseStyle = baseStyles.get(name);
    if (baseStyle) {
      if (baseStyle.axes)
        add(r, {
          code: 'XLSX_AXIS_STYLES_NOT_IMPORTED',
          feature: 'style',
          message:
            'Row and column styles, including their default number formats, are not imported',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
          count: baseStyle.axes,
        });
      if (baseStyle.defaultStyle)
        add(r, {
          code: 'XLSX_DEFAULT_STYLE_NOT_IMPORTED',
          feature: 'style',
          message: 'The worksheet default style is not imported',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
        });
      if (baseStyle.unknown)
        add(r, {
          code: 'XLSX_STYLE_INSPECTION_INCOMPLETE',
          feature: 'style',
          message:
            'Some worksheet style indices could not be verified against the XLSX styles table',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          count: baseStyle.unknown,
        });
      if (baseStyle.protection)
        add(r, {
          code: 'XLSX_SHEET_PROTECTION_NOT_IMPORTED',
          feature: 'sheet-protection',
          message: 'Worksheet editing restrictions are not imported',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
          count: baseStyle.protection,
        });
    }
    if (conditionalPlan) {
      const {
        rules,
        total,
        mappedRules,
        cellIsRules,
        textRules,
        formulaRules,
        fixedColorRules,
        referencedComparisons,
      } = conditionalPlan;
      const guardedNumbers =
        mappedRules - cellIsRules - textRules - formulaRules - referencedComparisons;
      if (rules.length) retainedConditional!.set(sh.id, rules);
      if (guardedNumbers)
        add(r, {
          code: 'XLSX_NUMERIC_CONDITIONAL_IMPORTED',
          feature: 'conditional-formatting',
          action: 'preserved',
          severity: 'info',
          sheetId: sh.id,
          message: 'Guarded numeric conditional formatting imported from XLSX',
          count: guardedNumbers,
        });
      if (cellIsRules)
        add(r, {
          code: 'XLSX_CELL_IS_CONDITIONAL_IMPORTED',
          feature: 'conditional-formatting',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Cell comparisons imported as numeric rules. Blanks, text and logical values may be highlighted differently.',
          count: cellIsRules,
        });
      if (referencedComparisons)
        add(r, {
          code: 'XLSX_REFERENCED_CONDITIONAL_IMPORTED',
          feature: 'conditional-formatting',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Cell comparisons with worksheet references imported as numeric formulas. Matching for blanks, text, logical values and near-equal numbers may differ.',
          count: referencedComparisons,
        });
      if (textRules)
        add(r, {
          code: 'XLSX_TEXT_CONDITIONAL_IMPORTED',
          feature: 'conditional-formatting',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Text conditional formatting imported. Unicode comparisons and treatment of non-text cells may differ between editors.',
          count: textRules,
        });
      if (formulaRules)
        add(r, {
          code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED',
          feature: 'conditional-formatting',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Formula conditional formatting imported. OpenSheet may evaluate inputs differently.',
          count: formulaRules,
        });
      if (fixedColorRules)
        add(r, {
          code: 'XLSX_STYLE_COLORS_FIXED',
          feature: 'conditional-formatting',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message: 'Theme, indexed, and tinted conditional-format colors were stored as fixed RGB',
          count: fixedColorRules,
        });
      if (mappedRules < total)
        add(r, {
          code: 'CONDITIONAL_FORMATTING_UNSUPPORTED',
          feature: 'conditional-formatting',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
          message: mappedRules
            ? 'Some conditional formatting rules were omitted. Overlapping styles may change.'
            : 'Conditional formatting is not imported',
          count: total - mappedRules,
        });
    }
    sh.merges = merges.map((m: any) => ({
      startRow: m.s.r,
      startColumn: m.s.c,
      endRow: m.e.r + 1,
      endColumn: m.e.c + 1,
    }));
    const validation = sources?.get(name);
    const validationPlan =
      validation &&
      planValidationImport(
        validation,
        snapshot.dateSystem,
        (row, column, constant) => {
          const ref = address(row, column);
          const cell = hasDense
            ? dense?.[row]?.[column]
            : Object.hasOwn(ws, ref)
              ? ws[ref]
              : undefined;
          return listChoice(cell, constant, cell && recoveredText(cell, ref));
        },
        sh.merges,
        resolveListSheet,
        (formula) => {
          if (!definedNames?.length) return;
          if (lookupListName === null) {
            const raw = printDefinitions.length
              ? rawPrintDefinitions
              : rawWorkbookListNames(
                  input.files?.['xl/workbook.xml']?.content,
                  input.SheetNames.length,
                );
            lookupListName = raw && verifiedListNames(definedNames, raw, input.SheetNames);
          }
          return lookupListName?.(formula, index);
        },
      );
    const blocks = new Map<string, CellRecord[]>();
    const issue = (
      code: string,
      feature: string,
      message: string,
      action: Issue['action'] = 'dropped',
      a?: string,
    ) =>
      add(r, {
        code,
        feature,
        message,
        action,
        severity: action === 'blocked' ? 'error' : 'warning',
        sheetId: sh.id,
        address: a,
      });
    let restoredStyles = 0;
    let flattenedStyles = 0;
    let approximatedBorders = 0;
    let fixedColors = 0;
    visitCells((row, col, c) => {
      if (c === undefined || c === null) return;
      const ref = repairedTexts?.size || inlineRuns?.size ? address(row, col) : undefined;
      const locatedRun = ref !== undefined && inlineRuns?.delete(ref);
      const verifiedInlineRuns =
        !!locatedRun &&
        c.t === 's' &&
        typeof c.v === 'string' &&
        c.f === undefined &&
        c.F === undefined &&
        c.D === undefined;
      if (locatedRun && !verifiedInlineRuns) richTextIncomplete = true;
      if (ref !== undefined && repairedTexts?.size) {
        const proof = repairedTexts.get(ref);
        const recovered = proof && recoveredText(c, ref);
        if (proof && recovered !== undefined) {
          c = { ...c, v: recovered };
          add(r, {
            code:
              proof.kind === 'astral' ? 'XLSX_ASTRAL_TEXT_RECOVERED' : 'XLSX_ENTITY_TEXT_RECOVERED',
            feature: 'text',
            action: 'preserved',
            severity: 'info',
            sheetId: sh.id,
            address: ref,
            message:
              proof.kind === 'astral'
                ? 'Supplementary Unicode text recovered from a verified XLSX cell'
                : 'Literal entity text recovered from a verified XLSX cell',
          });
        } else if (proof && c.v !== proof.value) unverifiedText(proof.kind);
        repairedTexts.delete(ref);
      }
      let trustedLinkTarget: string | undefined;
      if (typeof c.l?.Target === 'string' && /[^\x00-\x7f]/.test(c.l.Target)) {
        const asciiRelationship =
          typeof c.l.Rel?.Target === 'string' && !/[^\x00-\x7f]/.test(c.l.Rel.Target);
        const candidates = asciiRelationship
          ? (rawLinksWithAscii ??= rawHyperlinkTargets(
              input.files,
              input.SheetNames,
              input.Workbook?.Sheets,
              true,
            ))
          : (rawLinks ??= rawHyperlinkTargets(
              input.files,
              input.SheetNames,
              input.Workbook?.Sheets,
            ));
        trustedLinkTarget = corroboratedLinkTarget(c.l, address(row, col), candidates.get(name));
        if (trustedLinkTarget !== undefined && trustedLinkTarget !== c.l.Target)
          add(r, {
            code: 'XLSX_LINK_URL_UTF8_RESTORED',
            feature: 'link',
            message: 'Unicode link target restored from a verified XLSX relationship',
            action: 'preserved',
            severity: 'info',
            sheetId: sh.id,
            address: address(row, col),
          });
      }
      const { record, readOnly } = importCell(
        c,
        row,
        col,
        snapshot.dateSystem,
        issue,
        normalize,
        trustedLinkTarget,
        !baseStyle?.covered,
        verifiedInlineRuns,
      );
      if (baseStyle?.styles.size) {
        const cell = row * LIMITS.columns + col;
        const mapped = baseStyle.styles.get(cell);
        if (mapped) {
          let id = styleIds.get(mapped.style);
          if (id === undefined) {
            const index = snapshot.styles.length;
            id = `s${index}`;
            snapshot.styles.push(mapped.style);
            styleIds.set(mapped.style, id);
            styleIndices.set(id, index);
          }
          record.styleId = id;
          restoredStyles++;
          if (mapped.namedStyle) flattenedStyles++;
          if (mapped.borderApproximation) approximatedBorders++;
          if (mapped.fixedColors) fixedColors++;
          baseStyle.styles.delete(cell);
        }
      }
      if (record.input.type === 'formula') {
        const expression = record.input.expression;
        const dropped = names
          ? names.referencesDropped(expression, index)
          : referencesDefinedName(
              expression,
              nameIndex.global,
              nameIndex.local.get(index),
              qualifiedLocalNames,
            );
        if (dropped)
          issue(
            'DEFINED_NAME_REFERENCE_DROPPED',
            'defined-name-reference',
            'Formula references a defined name that is not preserved',
            'dropped',
            address(row, col),
          );
        if (names) record.input.expression = names.preventShadowFallback(expression, index);
      }
      if (readOnly) snapshot.extensions['opensheet.readOnly'] = true;
      validationPlan?.inspect(row, col, record.input);
      const blockKey = `${Math.floor(row / 64)}/${Math.floor(col / 32)}`;
      if (!blocks.has(blockKey)) blocks.set(blockKey, []);
      blocks.get(blockKey)!.push(record);
      r.summary.exact++;
    });
    if (restoredStyles)
      add(r, {
        code: 'XLSX_BASE_STYLES_IMPORTED',
        feature: 'style',
        message: 'Supported base cell style properties imported',
        action: 'preserved',
        severity: 'info',
        sheetId: sh.id,
        count: restoredStyles,
      });
    if (flattenedStyles)
      add(r, {
        code: 'XLSX_NAMED_STYLE_FLATTENED',
        feature: 'style',
        action: 'approximated',
        severity: 'warning',
        message: 'Named cell styles were imported as individual cell formatting',
        sheetId: sh.id,
        count: flattenedStyles,
      });
    if (approximatedBorders)
      add(r, {
        code: 'XLSX_BORDER_COLOR_APPROXIMATED',
        feature: 'style',
        message: 'Automatic or non-opaque thin borders use the OpenSheet outline color',
        action: 'approximated',
        severity: 'warning',
        sheetId: sh.id,
        count: approximatedBorders,
      });
    if (fixedColors)
      add(r, {
        code: 'XLSX_STYLE_COLORS_FIXED',
        feature: 'style',
        message: 'Theme, indexed, and tinted cell colors were stored as fixed RGB',
        action: 'approximated',
        severity: 'warning',
        sheetId: sh.id,
        count: fixedColors,
      });
    if (baseStyle) {
      for (const [position, { partial }] of baseStyle.styles) {
        if (partial) continue;
        baseStyle.cells++;
        baseStyle.firstCell ??= address(
          Math.floor(position / LIMITS.columns),
          position % LIMITS.columns,
        );
      }
      baseStyle.styles.clear();
      if (baseStyle.cells)
        add(r, {
          code: 'STYLE_NOT_IMPORTED',
          feature: 'style',
          message: 'Some base cell style properties are not imported',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
          address: baseStyle.firstCell,
          count: baseStyle.cells,
        });
    }
    for (const pending of repairedTexts?.values() ?? []) unverifiedText(pending.kind);
    if (inlineRuns?.size) richTextIncomplete = true;
    sh.blocks = [...blocks].map(([address, cells]) => {
      const [row, column] = address.split('/').map(Number);
      return { row, column, data: encodeFileCells(cells, styleIndices) };
    });
    rowMeta.forEach((m: any, i: number) => {
      if (m)
        (sh.rows.meta ??= {})[i] = {
          ...(typeof m.hpt === 'number'
            ? { size: (m.hpt * 96) / 72 }
            : typeof m.hpx === 'number'
              ? { size: m.hpx }
              : {}),
          ...(m.hidden ? { hidden: true } : {}),
        };
    });
    if (nativeFilter)
      for (const row of structure?.filter?.hiddenRows ?? []) {
        const rows = (sh.rows.meta ??= {});
        rows[row] = { ...rows[row], hidden: true };
      }
    colMeta.forEach((m: any, i: number) => {
      if (m) {
        (sh.columns.meta ??= {})[i] = {
          ...(m.width === 0
            ? { size: 0 }
            : typeof m.wpx === 'number'
              ? { size: m.wpx }
              : typeof m.wch === 'number'
                ? { size: m.wch * 7 + 5 }
                : {}),
          ...(m.hidden ? { hidden: true } : {}),
        };
        if (
          m.width !== 0 &&
          (typeof m.width === 'number' || (typeof m.wch === 'number' && typeof m.wpx !== 'number'))
        )
          issue(
            'WIDTH_APPROXIMATED',
            'column-width',
            'Spreadsheet column width is font-dependent and its pixel width is approximate',
            'approximated',
          );
      }
    });
    for (const k of Object.keys(ws))
      if (
        k.startsWith('!') &&
        !['!ref', '!data', '!merges', '!rows', '!cols'].includes(k) &&
        !(k === '!autofilter' && structure?.filter) &&
        !(
          k === '!margins' &&
          (print.margins || inspection?.settings.has('XLSX_PRINT_MARGINS_DROPPED'))
        )
      )
        issue('UNSUPPORTED_METADATA', k, `Worksheet metadata ${k} is not preserved`);
    if (validation && validationPlan) {
      const plan = validationPlan.finish();
      if (plan.preserved) {
        retained!.set(sh.id, plan.entries);
        for (const [axis, count] of [
          [sh.rows, plan.rows],
          [sh.columns, plan.columns],
        ] as const)
          if (count > axis.nextId) {
            // XLSX positions are imported as contiguous native axis identities.
            axis.nextId = count;
            axis.order = [[0, count, 1]];
          }
      }
      const decimals =
        plan.preserved -
        plan.wholeRules -
        Object.values(plan.referencedRules).reduce((count, rules) => count + rules, 0) -
        plan.timeRules -
        plan.dates -
        plan.inlineLists -
        plan.rangeLists -
        plan.textLengths -
        plan.formulas;
      if (decimals)
        add(r, {
          code: 'XLSX_DECIMAL_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'preserved',
          severity: 'info',
          sheetId: sh.id,
          message: 'Numeric validation rules imported from XLSX decimal rules',
          count: decimals,
        });
      for (const domain of ['decimal', 'whole', 'time', 'date', 'textLength'] as const) {
        const count = plan.referencedRules[domain];
        if (!count) continue;
        const limits =
          domain === 'time'
            ? ' Values and thresholds must be times within one day.'
            : domain === 'textLength'
              ? ' OpenSheet requires text and counts Unicode code points.'
              : '';
        add(r, {
          code: `XLSX_REFERENCED_${domain === 'textLength' ? 'TEXT_LENGTH' : domain.toUpperCase()}_IMPORTED`,
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message: `${referencedValidationLabels[domain]} validation with cell references imported as formulas. Editing a threshold can trigger validation of dependent cells.${limits}`,
          count,
        });
      }
      if (plan.wholeRules)
        add(r, {
          code: 'XLSX_WHOLE_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Whole-number validation imported as a formula. Other editors may treat value types differently.',
          count: plan.wholeRules,
        });
      if (plan.timeRules)
        add(r, {
          code: 'XLSX_TIME_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Time validation imported as a formula for numeric times within one day. Other editors may accept elapsed times.',
          count: plan.timeRules,
        });
      if (plan.dates)
        add(r, {
          code: 'XLSX_DATE_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'preserved',
          severity: 'info',
          sheetId: sh.id,
          message: 'Date validation imported with serial bounds in the workbook date system',
          count: plan.dates,
        });
      if (plan.inlineLists)
        add(r, {
          code: 'XLSX_INLINE_LIST_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'XLSX list options imported as text. Matching in OpenSheet is case- and type-sensitive.',
          count: plan.inlineLists,
        });
      if (plan.textLengths)
        add(r, {
          code: 'XLSX_TEXT_LENGTH_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Text length rules imported. OpenSheet counts Unicode code points and checks text values only.',
          count: plan.textLengths,
        });
      if (plan.formulas)
        add(r, {
          code: 'XLSX_CUSTOM_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'Custom validation imported. OpenSheet may compare mixed types or handle blank dependencies differently.',
          count: plan.formulas,
        });
      if (plan.rangeLists)
        add(r, {
          code: 'XLSX_RANGE_LIST_VALIDATION_IMPORTED',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message:
            'List options copied from worksheet cells. Source edits will not update the options.',
          count: plan.rangeLists,
        });
      if (plan.presentation.customMessages)
        add(r, {
          code: 'XLSX_VALIDATION_MESSAGES_DROPPED',
          feature: 'data-validation',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
          message: 'Custom input prompts and error messages were omitted from retained rules',
          count: plan.presentation.customMessages,
        });
      if (plan.presentation.hiddenDropdown)
        add(r, {
          code: 'XLSX_VALIDATION_DROPDOWN_SHOWN',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message: 'List rules with hidden dropdowns use the OpenSheet choice control',
          count: plan.presentation.hiddenDropdown,
        });
      if (plan.presentation.informationAlert)
        add(r, {
          code: 'XLSX_VALIDATION_INFORMATION_AS_WARNING',
          feature: 'data-validation',
          action: 'approximated',
          severity: 'warning',
          sheetId: sh.id,
          message: 'Information alerts use the OpenSheet validation warning review',
          count: plan.presentation.informationAlert,
        });
      if (plan.preserved < validation.rules.length)
        add(r, {
          code: 'DATA_VALIDATION_UNSUPPORTED',
          feature: 'data-validation',
          action: 'dropped',
          severity: 'warning',
          sheetId: sh.id,
          message: plan.preserved
            ? 'Some data validation rules are not imported'
            : 'Data validation rules are not imported',
          count: validation.rules.length - plan.preserved,
        });
    }
  }
  if (textRecoveryIncomplete)
    add(r, {
      code: 'XLSX_ASTRAL_TEXT_INSPECTION_INCOMPLETE',
      feature: 'text',
      action: 'approximated',
      severity: 'warning',
      message: 'Some supplementary Unicode text could not be verified against the XLSX parts',
    });
  if (entityRecoveryIncomplete)
    add(r, {
      code: 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE',
      feature: 'text',
      action: 'approximated',
      severity: 'warning',
      message: 'Some literal entity text could not be verified against the XLSX parts',
    });
  if (richTextIncomplete)
    add(r, {
      code: 'XLSX_RICH_TEXT_INSPECTION_INCOMPLETE',
      feature: 'rich-text',
      action: 'approximated',
      severity: 'warning',
      message: 'Some inline text runs could not be verified against the XLSX parts',
    });
  if (input.vbaraw)
    add(r, {
      code: 'MACROS_REMOVED',
      feature: 'macros',
      message: 'Macros are never executed or exported',
      action: 'dropped',
      severity: 'warning',
    });
  const namedRanges = names?.materialize(snapshot.sheets.map(({ id }) => id));
  if (namedRanges?.length)
    add(r, {
      code: 'XLSX_NAMED_RANGES_IMPORTED',
      feature: 'defined-names',
      message: 'Named ranges imported',
      action: 'preserved',
      severity: 'info',
      count: namedRanges.length,
    });
  if (names?.comments)
    add(r, {
      code: 'XLSX_DEFINED_NAME_COMMENTS_DROPPED',
      feature: 'defined-names',
      message: 'Defined name comments are not preserved',
      action: 'dropped',
      severity: 'warning',
      count: names.comments,
    });
  if (names?.hidden)
    add(r, {
      code: 'XLSX_DEFINED_NAME_VISIBILITY_DROPPED',
      feature: 'defined-names',
      message: 'Hidden defined names become visible',
      action: 'dropped',
      severity: 'warning',
      count: names.hidden,
    });
  for (const definition of printDefinitions) {
    const area = printNameKind(definition.Name) === 'area';
    const sheet =
      typeof definition.Sheet === 'number' ? snapshot.sheets[definition.Sheet] : undefined;
    const settings = sheet?.printSettings;
    if (area ? settings?.range : settings?.repeatRows || settings?.repeatColumns) continue;
    const sheetId = sheet?.id;
    add(r, {
      code: area ? 'XLSX_PRINT_AREA_DROPPED' : 'XLSX_PRINT_TITLES_DROPPED',
      feature: 'worksheet-print',
      message: area
        ? 'Worksheet print areas are not imported'
        : 'Repeating print rows and columns are not imported',
      action: 'dropped',
      severity: 'warning',
      sheetId,
    });
  }
  const droppedNames = (names?.dropped ?? definedNames?.length ?? 0) - printDefinitions.length;
  if (droppedNames)
    add(r, {
      code: 'NAMES_UNSUPPORTED',
      feature: 'defined-names',
      message: namedRanges?.length
        ? 'Some defined names are not preserved'
        : 'Defined names are not preserved',
      action: 'dropped',
      severity: 'warning',
      count: droppedNames,
    });
  add(r, {
    code: 'DATA_INTERCHANGE',
    feature: 'xlsx-container',
    message:
      'Data conversion only: embedded images, charts, macros, and unknown file parts are not preserved',
    action: 'preserved',
    severity: 'info',
  });
  snapshot.extensions['opensheet.importReport'] = JSON.parse(JSON.stringify(r));
  finish(r, options);
  return {
    file: validateWorkbookFile(snapshot),
    report: r,
    ...(namedRanges?.length ? { namedRanges } : {}),
  };
}
