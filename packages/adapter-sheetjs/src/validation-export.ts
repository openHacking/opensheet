import { address, OpenSheetError, validationWorkbookFileSchema } from '@opensheetjs/core';
import type { ValidationEntry, ValidationWorkbookFile } from '@opensheetjs/core';
import { add } from './report.js';
import type { CompatibilityReport } from './types.js';

const operators = {
  eq: 'equal',
  neq: 'notEqual',
  lt: 'lessThan',
  lte: 'lessThanOrEqual',
  gt: 'greaterThan',
  gte: 'greaterThanOrEqual',
  between: 'between',
  notBetween: 'notBetween',
};

function xlsxBound(value: number): boolean {
  const magnitude = Math.abs(value);
  return (
    (value === 0 || (magnitude >= 2.2251e-308 && magnitude <= 9.99999999999999e307)) &&
    Number(value.toPrecision(15)) === value
  );
}

function overlaps(a: ValidationEntry['range'], b: ValidationEntry['range']): boolean {
  return (
    a.startRow < b.endRow &&
    b.startRow < a.endRow &&
    a.startColumn < b.endColumn &&
    b.startColumn < a.endColumn
  );
}

export function planValidationExport(sheet: ValidationWorkbookFile['sheets'][number]) {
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
  for (const entry of entries) {
    const { rule, range } = entry;
    if (
      rule.kind !== 'number' ||
      !xlsxBound(rule.first) ||
      (rule.second !== undefined && !xlsxBound(rule.second))
    )
      continue;
    // Excel applies a single validation per cell. Retaining only one of several
    // OpenSheet rules would change which inputs pass in their intersection.
    if (entries.some((other) => other !== entry && overlaps(range, other.range))) continue;
    const start = address(range.startRow, range.startColumn);
    const end = address(range.endRow - 1, range.endColumn - 1);
    const sqref = start === end ? start : `${start}:${end}`;
    const style = rule.policy === 'reject' ? 'stop' : 'warning';
    const formula2 = rule.second === undefined ? '' : `<formula2>${rule.second}</formula2>`;
    rules.push(
      `<dataValidation type="decimal" operator="${operators[rule.operator]}" allowBlank="${rule.allowBlank ? 1 : 0}" showErrorMessage="1" errorStyle="${style}" sqref="${sqref}"><formula1>${rule.first}</formula1>${formula2}</dataValidation>`,
    );
  }
  return {
    total: entries.length,
    mapped: rules.length,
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
  if (status === 'patched' && plan.mapped)
    add(report, {
      code: 'XLSX_DECIMAL_VALIDATION_EXPORTED',
      feature: 'data-validation',
      message: 'Numeric validation rules written as XLSX decimal rules',
      action: 'preserved',
      severity: 'info',
      sheetId,
      count: plan.mapped,
    });
  const unsupported = plan.total - plan.mapped;
  if (unsupported)
    add(report, {
      code: 'XLSX_VALIDATION_NOT_EXPORTED',
      feature: 'data-validation',
      message:
        'XLSX export supports only non-overlapping numeric validation with Excel-compatible bounds',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: unsupported,
    });
  if (status === 'skipped' && plan.mapped)
    add(report, {
      code: 'XLSX_VALIDATION_REPACK_SKIPPED',
      feature: 'data-validation',
      message: 'Numeric validation could not be written within the XLSX archive repacking limits',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: plan.mapped,
    });
}
