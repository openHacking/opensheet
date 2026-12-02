import {
  address,
  conditionalWorkbookFileSchema,
  OpenSheetError,
  type ConditionalRule,
  type ConditionalWorkbookFile,
} from '@opensheetjs/core';
import { add } from './report.js';
import type { CompatibilityReport } from './types.js';
import { isXlsxDecimalBound } from './validation-decimal.js';

const comparisons = { eq: '=', neq: '<>', lt: '<', lte: '<=', gt: '>', gte: '>=' } as const;

function numericFormula(
  cell: string,
  condition: Extract<ConditionalRule['condition'], { kind: 'number' }>,
) {
  const { operator, first, second } = condition;
  let test: string;
  if (operator === 'between') test = `AND(${cell}>=${first},${cell}<=${second})`;
  else if (operator === 'notBetween') test = `OR(${cell}<${first},${cell}>${second})`;
  else test = `${cell}${comparisons[operator]}${first}`;
  // Spreadsheet comparisons can coerce blank and nonnumeric cells. Native numeric
  // rules match only numbers, so keep the type check inside the relative expression.
  return `IF(ISNUMBER(${cell}),${test},FALSE())`.replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

function differentialFormat(style: ConditionalRule['style']) {
  const rgb = (color: string) => `FF${color.slice(1).toUpperCase()}`;
  const font =
    (style.bold === undefined ? '' : style.bold ? '<b/>' : '<b val="0"/>') +
    (style.italic === undefined ? '' : style.italic ? '<i/>' : '<i val="0"/>') +
    (style.underline === undefined ? '' : style.underline ? '<u/>' : '<u val="none"/>') +
    (style.color ? `<color rgb="${rgb(style.color)}"/>` : '');
  const fill = style.background
    ? `<fill><patternFill><bgColor rgb="${rgb(style.background)}"/></patternFill></fill>`
    : '';
  return `<dxf>${font ? `<font>${font}</font>` : ''}${fill}</dxf>`;
}

export function planConditionalExport(
  sheet: ConditionalWorkbookFile['sheets'][number],
  formats: Map<string, number>,
) {
  const parsed =
    conditionalWorkbookFileSchema.shape.sheets.element.shape.conditionalFormats.safeParse(
      sheet.conditionalFormats,
    );
  if (!parsed.success)
    throw new OpenSheetError(
      'INVALID_ARGUMENT',
      'Invalid XLSX conditional formatting source rules',
    );
  const rows = sheet.rows.order.reduce((sum, [, count]) => sum + count, 0);
  const columns = sheet.columns.order.reduce((sum, [, count]) => sum + count, 0);
  const ids = new Set<string>();
  const rules: string[] = [];
  let stopRules = 0;
  for (const [position, { id, range, condition, style, stopIfTrue }] of parsed.data.entries()) {
    if (
      ids.has(id) ||
      range.startRow >= range.endRow ||
      range.startColumn >= range.endColumn ||
      range.endRow > rows ||
      range.endColumn > columns
    )
      throw new OpenSheetError(
        'INVALID_ARGUMENT',
        'Invalid XLSX conditional formatting source range or identity',
      );
    ids.add(id);
    if (
      condition.kind !== 'number' ||
      !isXlsxDecimalBound(condition.first) ||
      (condition.second !== undefined && !isXlsxDecimalBound(condition.second))
    )
      continue;
    const start = address(range.startRow, range.startColumn);
    const end = address(range.endRow - 1, range.endColumn - 1);
    const sqref = start === end ? start : `${start}:${end}`;
    const format = differentialFormat(style);
    const index = formats.get(format) ?? formats.size;
    formats.set(format, index);
    const stop = stopIfTrue ? ' stopIfTrue="1"' : '';
    if (stopIfTrue) stopRules++;
    rules.push(
      `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" dxfId="${index}" priority="${position + 1}"${stop}><formula>${numericFormula(start, condition)}</formula></cfRule></conditionalFormatting>`,
    );
  }
  return { total: parsed.data.length, mapped: rules.length, stopRules, xml: rules.join('') };
}

export function reportConditionalExport(
  report: CompatibilityReport,
  sheetId: string,
  plan: ReturnType<typeof planConditionalExport>,
  status: 'preflight' | 'patched' | 'skipped',
) {
  if (status === 'patched' && plan.mapped > plan.stopRules)
    add(report, {
      code: 'XLSX_NUMERIC_CONDITIONAL_EXPORTED',
      feature: 'conditional-formatting',
      message: 'Numeric conditional formatting written as XLSX expression rules',
      action: 'preserved',
      severity: 'info',
      sheetId,
      count: plan.mapped - plan.stopRules,
    });
  if (status !== 'skipped' && plan.stopRules)
    add(report, {
      code: 'XLSX_CONDITIONAL_STOP_ON_SAVE',
      feature: 'conditional-formatting',
      message: 'XLSX includes stop-if-true, but LibreOffice can remove it when saving the file',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.stopRules,
    });
  if (plan.total > plan.mapped)
    add(report, {
      code: 'XLSX_CONDITIONAL_NOT_EXPORTED',
      feature: 'conditional-formatting',
      message:
        'XLSX export supports only numeric conditional formatting with Excel-compatible bounds',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: plan.total - plan.mapped,
    });
  if (status === 'skipped' && plan.mapped)
    add(report, {
      code: 'XLSX_CONDITIONAL_REPACK_SKIPPED',
      feature: 'conditional-formatting',
      message:
        'Numeric conditional formatting could not be written within the XLSX archive repacking limits',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: plan.mapped,
    });
}
