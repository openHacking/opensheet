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
import { textConditionalFormula } from './conditional-text.js';
import { conditionalFormula } from './conditional-formula.js';
import { presenceConditionalFormula, presenceConditionalType } from './conditional-presence.js';
import { toXlsxFormula } from './formula.js';

const comparisons = { eq: '=', neq: '<>', lt: '<', lte: '<=', gt: '>', gte: '>=' } as const;

function numericFormula(
  cell: string,
  condition: Extract<ConditionalRule['condition'], { kind: 'number' }>,
) {
  const { operator, first, second } = condition;
  if (!isXlsxDecimalBound(first) || (second !== undefined && !isXlsxDecimalBound(second))) return;
  let test: string;
  if (operator === 'between') test = `AND(${cell}>=${first},${cell}<=${second})`;
  else if (operator === 'notBetween') test = `OR(${cell}<${first},${cell}>${second})`;
  else test = `${cell}${comparisons[operator]}${first}`;
  // Calc can report a logical cell as both ISNUMBER and ISLOGICAL.
  return `IF(AND(ISNUMBER(${cell}),NOT(ISLOGICAL(${cell}))),${test},FALSE())`;
}

function differentialFormat(style: ConditionalRule['style']) {
  const rgb = (color: string) => `FF${color.slice(1).toUpperCase()}`;
  const font =
    (style.bold === undefined ? '' : style.bold ? '<b/>' : '<b val="0"/>') +
    (style.italic === undefined ? '' : style.italic ? '<i/>' : '<i val="0"/>') +
    (style.strike === undefined ? '' : style.strike ? '<strike/>' : '<strike val="0"/>') +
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
  let exactNumbers = 0;
  let textRules = 0;
  let formulaRules = 0;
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
    const start = address(range.startRow, range.startColumn);
    const presence =
      condition.kind === 'formula' && presenceConditionalType(condition.expression, start);
    const formulaRule =
      condition.kind === 'formula' &&
      !presence &&
      conditionalFormula(condition.expression, 'native', range);
    const expression =
      condition.kind === 'number'
        ? numericFormula(start, condition)
        : condition.kind === 'text'
          ? textConditionalFormula(start, condition)
          : presence
            ? presenceConditionalFormula(presence, start)
            : formulaRule && formulaRule.rows <= rows && formulaRule.columns <= columns
              ? formulaRule.expression
              : undefined;
    if (!expression) continue;
    const formula = toXlsxFormula(expression)
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;');
    const end = address(range.endRow - 1, range.endColumn - 1);
    const sqref = start === end ? start : `${start}:${end}`;
    const format = differentialFormat(style);
    const index = formats.get(format) ?? formats.size;
    formats.set(format, index);
    const stop = stopIfTrue ? ' stopIfTrue="1"' : '';
    if (stopIfTrue) stopRules++;
    if (condition.kind === 'number' && !stopIfTrue) exactNumbers++;
    if (condition.kind === 'text') textRules++;
    if (condition.kind === 'formula') formulaRules++;
    rules.push(
      `<conditionalFormatting sqref="${sqref}"><cfRule type="${presence || 'expression'}" dxfId="${index}" priority="${position + 1}"${stop}><formula>${formula}</formula></cfRule></conditionalFormatting>`,
    );
  }
  return {
    total: parsed.data.length,
    mapped: rules.length,
    stopRules,
    exactNumbers,
    textRules,
    formulaRules,
    xml: rules.join(''),
  };
}

export function reportConditionalExport(
  report: CompatibilityReport,
  sheetId: string,
  plan: ReturnType<typeof planConditionalExport>,
  status: 'preflight' | 'patched' | 'skipped',
) {
  if (status === 'patched' && plan.exactNumbers)
    add(report, {
      code: 'XLSX_NUMERIC_CONDITIONAL_EXPORTED',
      feature: 'conditional-formatting',
      message: 'Numeric conditional formatting written as XLSX expression rules',
      action: 'preserved',
      severity: 'info',
      sheetId,
      count: plan.exactNumbers,
    });
  if (status !== 'skipped' && plan.textRules)
    add(report, {
      code: 'XLSX_TEXT_CONDITIONAL_EXPORTED',
      feature: 'conditional-formatting',
      message:
        'Text conditional formatting uses XLSX text functions. Unicode case and character handling may differ between editors.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.textRules,
    });
  if (status !== 'skipped' && plan.formulaRules)
    add(report, {
      code: 'XLSX_FORMULA_CONDITIONAL_EXPORTED',
      feature: 'conditional-formatting',
      message:
        'Formula conditional formatting written to XLSX. Other editors may evaluate inputs differently.',
      action: 'approximated',
      severity: 'warning',
      sheetId,
      count: plan.formulaRules,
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
        'XLSX export omitted conditional rules with unsupported predicates, text or numeric bounds',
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
        'Conditional formatting could not be written within the XLSX archive repacking limits',
      action: 'dropped',
      severity: 'warning',
      sheetId,
      count: plan.mapped,
    });
}
