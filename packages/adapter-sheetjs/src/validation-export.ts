import {
  address,
  intersects,
  LIMITS,
  OpenSheetError,
  parseRange,
  validationWorkbookFileSchema,
} from '@opensheetjs/core';
import type { ValidationWorkbookFile, WorkbookFile } from '@opensheetjs/core';
import { add } from './report.js';
import type { CompatibilityReport, SheetJSWorkbook } from './types.js';
import {
  decimalOperators,
  isXlsxDecimalBound,
  isXlsxTextLengthBound,
} from './validation-decimal.js';
import { isXlsxDateBound } from './date-serial.js';
import { canWriteRangeChoice, inlineListFormula, type ListValue } from './validation-list.js';
import { validationFormula } from './validation-formula.js';
import { exportReferencedValidation, referencedValidationLabels } from './validation-referenced.js';
import {
  numericValidationBounds,
  numericValidationOperands,
} from './validation-numeric-formula.js';
import { hasSheetJsEntityText } from './xlsx-text-entities.js';

const optionsSheetName = 'OpenSheet Lists';
const optionRange = (sheet: string, column: number, count: number) => {
  const letter = address(0, column).slice(0, -1);
  return `'${sheet}'!$${letter}$1:$${letter}$${count}`;
};

function indexListSheets(workbook: SheetJSWorkbook, existing: Map<string, string>) {
  const tabs = workbook.Workbook.Sheets;
  const used = new Set(workbook.SheetNames.map((name) => name.toUpperCase()));
  // Avoid binding explicit references to a previously missing worksheet.
  for (const ws of Object.values(workbook.Sheets)) {
    for (const key in ws) {
      const formula = ws[key]?.f;
      if (typeof formula !== 'string') continue;
      for (const [name] of formula.matchAll(/OpenSheet Lists(?: \d+)?/gi))
        used.add(name.toUpperCase());
    }
  }
  let sheet = optionsSheetName;
  for (let suffix = 2; used.has(sheet.toUpperCase()); suffix++)
    sheet = `${optionsSheetName} ${suffix}`;
  let inspected = 0;
  for (const [index, name] of workbook.SheetNames.entries()) {
    if (tabs[index]?.Hidden !== 1 || !/^OpenSheet Lists(?: \d+)?$/i.test(name)) continue;
    const ws = workbook.Sheets[name];
    const range = parseRange(ws['!ref']);
    if (range.endRow > 1000 || (inspected += range.endRow * range.endColumn) > 100000) break;
    for (let column = 0; column < range.endColumn; column++) {
      const values: ListValue[] = [];
      for (let row = 0; row < range.endRow; row++) {
        const cell = ws[address(row, column)];
        if (!cell) break;
        if (
          cell.f !== undefined ||
          !(
            (cell.t === 's' && typeof cell.v === 'string') ||
            (cell.t === 'n' && typeof cell.v === 'number') ||
            (cell.t === 'b' && typeof cell.v === 'boolean')
          ) ||
          !canWriteRangeChoice(cell.v)
        )
          break;
        values.push(cell.v);
      }
      if (values.length)
        existing.set(JSON.stringify(values), optionRange(name, column, values.length));
    }
  }
  return sheet;
}

/** Keep generated data off user worksheets, and reuse identical previously exported vectors. */
export function planListRanges(workbook: SheetJSWorkbook) {
  const existing = new Map<string, string>();
  const tabs = workbook.Workbook.Sheets;
  let sheet: string | undefined;
  const vectors: ListValue[][] = [];
  let cells = 0;
  let text = 0;
  let sharedStrings = false;
  return {
    add(values: ListValue[]) {
      if (!values.every(canWriteRangeChoice)) return;
      sheet ??= indexListSheets(workbook, existing);
      const key = JSON.stringify(values);
      const previous = existing.get(key);
      if (previous !== undefined) return previous;
      const units = values.reduce<number>(
        (n, value) => n + (typeof value === 'string' ? value.length : 0),
        0,
      );
      if (
        workbook.SheetNames.length >= LIMITS.sheets ||
        vectors.length >= LIMITS.columns ||
        cells + values.length > 65536 ||
        text + units > 1_000_000
      )
        return;
      const ref = optionRange(sheet, vectors.length, values.length);
      vectors.push(values);
      existing.set(key, ref);
      cells += values.length;
      text += units;
      sharedStrings ||= values.some(
        (value) => typeof value === 'string' && hasSheetJsEntityText(value),
      );
      return ref;
    },
    get needsSharedStrings() {
      return sharedStrings;
    },
    attach() {
      if (!sheet || !vectors.length) return false;
      const rows = Math.max(...vectors.map((values) => values.length));
      const ws: Record<string, unknown> = { '!ref': `A1:${address(rows - 1, vectors.length - 1)}` };
      vectors.forEach((values, column) => {
        values.forEach((value, row) => {
          ws[address(row, column)] = {
            t: typeof value === 'string' ? 's' : typeof value === 'boolean' ? 'b' : 'n',
            v: value,
          };
        });
      });
      workbook.SheetNames.push(sheet);
      workbook.Sheets[sheet] = ws;
      tabs.push({ name: sheet, Hidden: 1 });
      return true;
    },
    detach() {
      if (!sheet) return;
      workbook.SheetNames.pop();
      delete workbook.Sheets[sheet];
      tabs.pop();
    },
  };
}

export function planValidationExport(
  sheet: ValidationWorkbookFile['sheets'][number],
  dateSystem: WorkbookFile['dateSystem'],
  listRange?: (values: ListValue[]) => string | undefined,
) {
  const parsed = validationWorkbookFileSchema.shape.sheets.element.shape.validation.safeParse(
    sheet.validation,
  );
  if (!parsed.success)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid XLSX validation source rules');
  const rows = sheet.rows.order.reduce((sum, [, count]) => sum + count, 0);
  const columns = sheet.columns.order.reduce((sum, [, count]) => sum + count, 0);
  const ids = new Set<string>();
  const entries = parsed.data;
  for (const { id, range } of entries) {
    if (
      ids.has(id) ||
      range.startRow >= range.endRow ||
      range.startColumn >= range.endColumn ||
      range.endRow > rows ||
      range.endColumn > columns
    )
      throw new OpenSheetError(
        'INVALID_ARGUMENT',
        'Invalid XLSX validation source range or identity',
      );
    ids.add(id);
  }
  const rules: string[] = [];
  let dates = 0;
  let lists = 0;
  let rangeLists = 0;
  let textLengths = 0;
  let formulas = 0;
  let wholeRules = 0;
  let timeRules = 0;
  const referencedRules = { decimal: 0, whole: 0, time: 0, date: 0, textLength: 0 };
  for (const entry of entries) {
    const { rule, range } = entry;
    // Excel applies a single validation per cell. Retaining only one of several
    // OpenSheet rules would change which inputs pass in their intersection.
    if (entries.some((other) => other !== entry && intersects(range, other.range))) continue;
    const start = address(range.startRow, range.startColumn);
    const end = address(range.endRow - 1, range.endColumn - 1);
    const sqref = start === end ? start : `${start}:${end}`;
    const style = rule.policy === 'reject' ? 'stop' : 'warning';
    const attributes = `allowBlank="${rule.allowBlank ? 1 : 0}" showErrorMessage="1" errorStyle="${style}" sqref="${sqref}"`;
    if (rule.kind === 'list') {
      const inline = inlineListFormula(rule.values);
      const formula = inline ?? listRange?.(rule.values);
      if (!formula) continue;
      lists++;
      if (!inline) rangeLists++;
      rules.push(
        `<dataValidation type="list" ${attributes}><formula1>${formula}</formula1></dataValidation>`,
      );
      continue;
    }
    if (rule.kind === 'formula') {
      const referenced = exportReferencedValidation(rule.expression, start, range, dateSystem);
      if (
        referenced &&
        referenced.dependencies.every(
          ({ range }) => range.endRow <= rows && range.endColumn <= columns,
        )
      ) {
        const { domain, operator, first, second } = referenced;
        const formula2 = second === undefined ? '' : `<formula2>${second}</formula2>`;
        rules.push(
          `<dataValidation type="${domain}" operator="${decimalOperators[operator]}" ${attributes}><formula1>${first}</formula1>${formula2}</dataValidation>`,
        );
        referencedRules[domain]++;
        continue;
      }
      const numeric = numericValidationBounds(rule.expression, start);
      if (numeric) {
        const { domain, bounds } = numeric;
        const { first, second } = numericValidationOperands(domain, bounds);
        const formula2 = second === undefined ? '' : `<formula2>${second}</formula2>`;
        rules.push(
          `<dataValidation type="${domain}" operator="${decimalOperators[bounds.operator]}" ${attributes}><formula1>${first}</formula1>${formula2}</dataValidation>`,
        );
        if (domain === 'whole') wholeRules++;
        else timeRules++;
        continue;
      }
      const formula = validationFormula(rule.expression, range);
      const dependency = formula?.dependency?.range;
      if (!formula || (dependency && (dependency.endRow > rows || dependency.endColumn > columns)))
        continue;
      const xml = formula.expression.replaceAll('<', '&lt;').replaceAll('>', '&gt;');
      formulas++;
      rules.push(
        `<dataValidation type="custom" ${attributes}><formula1>${xml}</formula1></dataValidation>`,
      );
      continue;
    }
    const fits =
      rule.kind === 'date'
        ? (value: number) => isXlsxDateBound(value, dateSystem)
        : rule.kind === 'textLength'
          ? isXlsxTextLengthBound
          : isXlsxDecimalBound;
    if (!fits(rule.first) || (rule.second !== undefined && !fits(rule.second))) continue;
    const formula2 = rule.second === undefined ? '' : `<formula2>${rule.second}</formula2>`;
    const type = rule.kind === 'number' ? 'decimal' : rule.kind;
    if (type === 'date') dates++;
    if (type === 'textLength') textLengths++;
    rules.push(
      `<dataValidation type="${type}" operator="${decimalOperators[rule.operator]}" ${attributes}><formula1>${rule.first}</formula1>${formula2}</dataValidation>`,
    );
  }
  return {
    total: entries.length,
    mapped: rules.length,
    dates,
    lists,
    rangeLists,
    textLengths,
    formulas,
    wholeRules,
    timeRules,
    referencedRules,
    xml: rules.length
      ? `<dataValidations count="${rules.length}">${rules.join('')}</dataValidations>`
      : '',
  };
}

export function reportValidationExport(
  report: CompatibilityReport,
  sheetId: string,
  plan: ReturnType<typeof planValidationExport>,
  status: 'preflight' | 'patched' | 'skipped',
) {
  const decimals =
    plan.mapped -
    plan.dates -
    plan.lists -
    plan.textLengths -
    plan.formulas -
    plan.wholeRules -
    plan.timeRules -
    Object.values(plan.referencedRules).reduce((count, rules) => count + rules, 0);
  if (status === 'patched' && decimals)
    add(report, {
      code: 'XLSX_DECIMAL_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message: 'Numeric validation rules written as XLSX decimal rules',
      action: 'preserved',
      severity: 'info',
      sheetId,
      count: decimals,
    });
  if (status !== 'skipped' && plan.wholeRules)
    add(report, {
      code: 'XLSX_WHOLE_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message:
        'Whole-number validation uses XLSX whole rules. Other editors may treat value types differently.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.wholeRules,
    });
  if (status !== 'skipped' && plan.timeRules)
    add(report, {
      code: 'XLSX_TIME_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message: 'Time validation uses XLSX time rules. Other editors may accept elapsed times.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.timeRules,
    });
  if (status !== 'skipped') {
    for (const domain of ['decimal', 'whole', 'time', 'date', 'textLength'] as const) {
      const count = plan.referencedRules[domain];
      if (!count) continue;
      const limits =
        domain === 'time'
          ? ' Some editors accept elapsed times.'
          : domain === 'textLength'
            ? ' Other editors may count characters or accept non-text values differently.'
            : '';
      add(report, {
        code: `XLSX_REFERENCED_${domain === 'textLength' ? 'TEXT_LENGTH' : domain.toUpperCase()}_EXPORTED`,
        feature: 'data-validation',
        message: `Referenced ${referencedValidationLabels[domain].toLowerCase()} validation retains cell references. Other editors may allow edits that invalidate dependent cells.${limits}`,
        action: 'approximated',
        severity: 'warning',
        sheetId,
        count,
      });
    }
  }
  if (status === 'patched' && plan.dates)
    add(report, {
      code: 'XLSX_DATE_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message: 'Date validation written with serial bounds in the workbook date system',
      action: 'preserved',
      severity: 'info',
      sheetId,
      count: plan.dates,
    });
  if (status !== 'skipped' && plan.lists > plan.rangeLists)
    add(report, {
      code: 'XLSX_LIST_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message:
        status === 'patched'
          ? 'Text options written as XLSX drop-down lists. Other editors may match case or value types differently.'
          : 'XLSX drop-down lists may match case or value types differently.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.lists - plan.rangeLists,
    });
  if (status !== 'skipped' && plan.rangeLists)
    add(report, {
      code: 'XLSX_RANGE_LIST_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message:
        'Typed options use a hidden worksheet. Other editors may match case or value types differently.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.rangeLists,
    });
  if (status !== 'skipped' && plan.textLengths)
    add(report, {
      code: 'XLSX_TEXT_LENGTH_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message:
        status === 'patched'
          ? 'Text length rules written to XLSX. Other editors may count characters or accept non-text values differently.'
          : 'XLSX editors may count characters or accept non-text values differently.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.textLengths,
    });
  if (status !== 'skipped' && plan.formulas)
    add(report, {
      code: 'XLSX_CUSTOM_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message:
        'Other XLSX editors may compare mixed types or handle blank dependencies differently in custom validation.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.formulas,
    });
  const unsupported = plan.total - plan.mapped;
  if (unsupported)
    add(report, {
      code: 'XLSX_VALIDATION_NOT_EXPORTED',
      feature: 'data-validation',
      message:
        'XLSX export requires supported, non-overlapping worksheet validation rules with Excel-compatible values',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: unsupported,
    });
  if (status === 'skipped' && plan.mapped)
    add(report, {
      code: 'XLSX_VALIDATION_REPACK_SKIPPED',
      feature: 'data-validation',
      message: 'Worksheet validation could not be written within the XLSX archive repacking limits',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: plan.mapped,
    });
}
