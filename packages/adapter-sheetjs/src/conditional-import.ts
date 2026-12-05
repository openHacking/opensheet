import { LIMITS, address, type ConditionalRule, type Rect } from '@opensheetjs/core';
import { decimalOperators, parseXlsxDecimalLiteral } from './validation-decimal.js';
import { directXmlChildren, xmlAttribute } from './worksheet-losses.js';
import { conditionalFormula } from './conditional-formula.js';
import { resolveStyleColor, type StyleColors } from './xlsx-style-colors.js';
import { parseXlsxTargets, xlsxFormulaTarget } from './xlsx-targets.js';
import {
  isPresenceConditional,
  presenceConditionalFormula,
  presenceConditionalType,
  type PresenceConditionalType,
} from './conditional-presence.js';
import {
  guardedTextConditional,
  literalTextConditional,
  literalTextTypes,
} from './conditional-text.js';

const numberToken = '[+-]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:E[+-]?\\d+)?';
const operators = {
  '=': 'eq',
  '<>': 'neq',
  '<': 'lt',
  '<=': 'lte',
  '>': 'gt',
  '>=': 'gte',
} as const;
type NumberCondition = Extract<ConditionalRule['condition'], { kind: 'number' }>;

function guardedNumber(formula: string, cell: string): NumberCondition | undefined {
  if (formula.length > 512) return;
  const source = xmlAttribute(formula).trim().toUpperCase();
  const numeric = `ISNUMBER\\(${cell}\\)`;
  const guarded = `AND\\(${numeric},NOT\\(ISLOGICAL\\(${cell}\\)\\)\\)`;
  const match = new RegExp(`^IF\\((?:${numeric}|${guarded}),(.+),FALSE\\(\\)\\)$`).exec(source);
  if (!match) return;
  const test = match[1];
  const comparison = new RegExp(`^${cell}(<>|<=|>=|=|<|>)(${numberToken})$`).exec(test);
  if (comparison) {
    const operator = operators[comparison[1] as keyof typeof operators];
    const first = parseXlsxDecimalLiteral(comparison[2]);
    if (first !== undefined) return { kind: 'number', operator, first };
    return;
  }
  const interval = new RegExp(
    `^(AND|OR)\\(${cell}(>=|<)(${numberToken}),${cell}(<=|>)(${numberToken})\\)$`,
  ).exec(test);
  if (!interval) return;
  const [, join, lower, left, upper, right] = interval;
  const inside = join === 'AND';
  if (lower !== (inside ? '>=' : '<') || upper !== (inside ? '<=' : '>')) return;
  const first = parseXlsxDecimalLiteral(left);
  const second = parseXlsxDecimalLiteral(right);
  if (first !== undefined && second !== undefined && first <= second)
    return { kind: 'number', operator: inside ? 'between' : 'notBetween', first, second };
}

function bool(value: string | undefined, fallback: boolean) {
  if (value === undefined) return fallback;
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
}

type DifferentialFormat = { style: ConditionalRule['style']; fixedColors: boolean };

export function readDifferentialFormat(
  xml: string,
  colors?: StyleColors,
): DifferentialFormat | undefined {
  const differential = directXmlChildren(xml, 'dxf', 2);
  if (
    !differential ||
    differential.fields.size ||
    new Set(differential.children.map(({ name }) => name)).size !== differential.children.length
  )
    return;
  const style: ConditionalRule['style'] = {};
  let fixedColors = false;
  for (const { name, xml } of differential.children) {
    if (name === 'font') {
      const font = directXmlChildren(xml, 'font', 5);
      if (
        !font ||
        font.fields.size ||
        new Set(font.children.map(({ name }) => name)).size !== font.children.length
      )
        return;
      for (const { name, fields, body } of font.children) {
        if (!fields || body.trim()) return;
        if (name === 'color') {
          const color = resolveStyleColor(fields, colors);
          if (!color) return;
          style.color = color.rgb;
          fixedColors ||= color.fixed;
        } else {
          if (fields.size !== Number(fields.has('val'))) return;
          const value = fields.get('val');
          if (name === 'b' || name === 'i' || name === 'strike') {
            const active = bool(value, true);
            if (active === undefined) return;
            style[name === 'b' ? 'bold' : name === 'i' ? 'italic' : 'strike'] = active;
          } else if (
            name === 'u' &&
            (value === undefined || value === 'single' || value === 'none')
          ) {
            style.underline = value !== 'none';
          } else return;
        }
      }
    } else if (name === 'fill') {
      const fill = directXmlChildren(xml, 'fill', 1);
      if (!fill || fill.fields.size || fill.children.length !== 1) return;
      const pattern = directXmlChildren(fill.children[0].xml, 'patternFill', 1);
      if (!pattern || pattern.children.length !== 1) return;
      const [color] = pattern.children;
      const plain = !pattern.fields.size && color.name === 'bgColor';
      const solid =
        pattern.fields.size === 1 &&
        pattern.fields.get('patternType') === 'solid' &&
        color.name === 'fgColor';
      const background =
        (plain || solid) && !color.body.trim() && resolveStyleColor(color.fields, colors);
      if (!background) return;
      style.background = background.rgb;
      fixedColors ||= background.fixed;
    } else return;
  }
  if (Object.keys(style).length) return { style, fixedColors };
}

function unsigned(value: string | undefined) {
  if (value && /^(?:0|[1-9]\d{0,9})$/.test(value) && Number(value) <= 0xffffffff)
    return Number(value);
}

type RuleType = 'expression' | 'cellIs' | keyof typeof literalTextTypes | PresenceConditionalType;

function isRuleType(type: string | undefined): type is RuleType {
  return (
    type === 'expression' ||
    type === 'cellIs' ||
    isPresenceConditional(type) ||
    (type !== undefined && Object.hasOwn(literalTextTypes, type))
  );
}

function ruleAttributes(fields: Map<string, string>, type: RuleType) {
  return [...fields].every(([name, value]) => {
    if (['type', 'priority', 'dxfId', 'stopIfTrue'].includes(name)) return true;
    if (name === 'operator') return type === 'cellIs' || Object.hasOwn(literalTextTypes, type);
    if (['aboveAverage', 'equalAverage', 'bottom', 'percent'].includes(name))
      return value === '0' || value === 'false';
    if (name === 'rank') return value === '0';
    return name === 'text' && (Object.hasOwn(literalTextTypes, type) || value === '');
  });
}

function cellIs(condition: string | undefined, formulas: string[]): NumberCondition | undefined {
  const operator = (Object.keys(decimalOperators) as NumberCondition['operator'][]).find(
    (key) => decimalOperators[key] === condition,
  );
  if (!operator) return;
  const interval = operator === 'between' || operator === 'notBetween';
  if (formulas.length !== (interval ? 2 : 1)) return;
  const first = parseXlsxDecimalLiteral(xmlAttribute(formulas[0]));
  if (first === undefined) return;
  if (!interval) return { kind: 'number', operator, first };
  const second = parseXlsxDecimalLiteral(xmlAttribute(formulas[1]));
  if (second !== undefined && first <= second) return { kind: 'number', operator, first, second };
}

export function planConditionalImport(
  sources: string[],
  styles: ReadonlyArray<DifferentialFormat | undefined>,
) {
  const priorities = new Set<number>();
  const retained: {
    priority: number;
    ranges: Rect[];
    rule: Omit<ConditionalRule, 'id' | 'range'>;
    cellIs: boolean;
    fixedColors: boolean;
    presence?: PresenceConditionalType;
    formula?: NonNullable<ReturnType<typeof conditionalFormula>>;
  }[] = [];
  let total = 0;
  let ambiguous = false;
  for (const source of sources) {
    const group = directXmlChildren(source, 'conditionalFormatting', 1024);
    if (!group?.children.length) {
      total++;
      continue;
    }
    total += group.children.length;
    if (total > 1024) {
      ambiguous = true;
      continue;
    }
    const ranges =
      group.fields.size === 1 ? parseXlsxTargets(group.fields.get('sqref')) : undefined;
    const outsideSheetLimits = ranges?.some(
      (range) => range.endRow > LIMITS.rows || range.endColumn > LIMITS.columns,
    );
    for (const child of group.children) {
      const { fields } = child;
      const type = fields?.get('type');
      const priority = unsigned(fields?.get('priority'));
      if (!priority || priorities.has(priority)) ambiguous = true;
      if (priority) priorities.add(priority);
      if (
        !priority ||
        child.name !== 'cfRule' ||
        !fields ||
        !ranges ||
        outsideSheetLimits ||
        !isRuleType(type) ||
        !ruleAttributes(fields, type)
      )
        continue;
      const index = unsigned(fields.get('dxfId'));
      const format = index === undefined ? undefined : styles[index];
      const stopIfTrue = bool(fields.get('stopIfTrue'), false);
      if (!format || stopIfTrue === undefined) continue;
      const definition = directXmlChildren(child.xml, 'cfRule', type === 'cellIs' ? 2 : 1);
      if (
        !definition?.children.length ||
        definition.children.some(
          (formula) =>
            formula.name !== 'formula' ||
            formula.fields?.size !== 0 ||
            formula.body.includes('<') ||
            formula.body.length > (type === 'cellIs' ? 256 : type === 'expression' ? 24576 : 4096),
        )
      )
        continue;
      const formulas = definition.children.map(({ body }) => body);
      const range = ranges[0];
      const origin = address(range.startRow, range.startColumn);
      const multiArea = ranges.length > 1;
      const hasFirstOrigin = ranges.every(
        (area) => area.startRow >= range.startRow && area.startColumn >= range.startColumn,
      );
      const preset = isPresenceConditional(type);
      // Calc saves blank presets as expressions. Recognize their canonical
      // self-reference only when the first rectangle also starts at the group's top left.
      const presence =
        (preset || (type === 'expression' && hasFirstOrigin)) &&
        presenceConditionalType(xmlAttribute(formulas[0]), origin);
      if (preset && presence !== type) continue;
      // Built-in comparisons apply to each covered cell. Expression rules
      // still need the separate relative-reference checks for all areas.
      const condition = presence
        ? { kind: 'formula' as const, expression: presenceConditionalFormula(presence, origin) }
        : type === 'cellIs'
          ? cellIs(fields.get('operator'), formulas)
          : type === 'expression'
            ? multiArea
              ? undefined
              : (guardedNumber(formulas[0], origin) ??
                (formulas[0].length <= 4096
                  ? guardedTextConditional(formulas[0], origin)
                  : undefined))
            : preset
              ? undefined
              : literalTextConditional(type, fields, formulas[0], origin);
      const formula =
        type === 'expression' && !condition
          ? conditionalFormula(xmlAttribute(formulas[0]), 'spreadsheet', xlsxFormulaTarget(ranges))
          : undefined;
      const mapped =
        condition ?? (formula && { kind: 'formula' as const, expression: formula.expression });
      if (mapped)
        retained.push({
          priority,
          ranges,
          rule: {
            condition: mapped,
            style: { ...format.style },
            stopIfTrue,
          },
          cellIs: type === 'cellIs',
          fixedColors: format.fixedColors,
          presence: presence || undefined,
          formula,
        });
    }
  }
  let text = 0;
  let entries = 0;
  const selected = ambiguous
    ? []
    : retained
        .sort((a, b) => a.priority - b.priority)
        .filter(({ ranges, rule: { condition }, presence }) => {
          const length =
            condition.kind === 'formula'
              ? condition.expression.length
              : condition.kind === 'text'
                ? condition.value.length
                : 0;
          // Native workbook restore bounds the combined text of worksheet rules.
          // Retain every area of a source rule or report the entire source rule as omitted.
          const ruleText = presence
            ? ranges.reduce(
                (size, range) =>
                  size +
                  presenceConditionalFormula(presence, address(range.startRow, range.startColumn))
                    .length,
                0,
              )
            : length * ranges.length;
          if (entries + ranges.length > 1024 || text + ruleText > 1_000_000) return false;
          entries += ranges.length;
          text += ruleText;
          return true;
        });
  const rules: ConditionalRule[] = selected.flatMap(({ ranges, priority, rule, presence }) =>
    ranges.map((range, index) => ({
      ...rule,
      id: ranges.length === 1 ? `xlsx-${priority}` : `xlsx-${priority}-${index + 1}`,
      range: { ...range },
      condition: presence
        ? {
            kind: 'formula',
            expression: presenceConditionalFormula(
              presence,
              address(range.startRow, range.startColumn),
            ),
          }
        : { ...rule.condition },
      style: { ...rule.style },
    })),
  );
  const cellIsRules = selected.filter((entry) => entry.cellIs).length;
  const textRules = selected.filter(({ rule: { condition } }) => condition.kind === 'text').length;
  const formulas = selected.flatMap(({ formula }) => (formula ? [formula] : []));
  return {
    total,
    mappedRules: selected.length,
    rules,
    cellIsRules,
    textRules,
    formulaRules: formulas.length + selected.filter(({ presence }) => presence).length,
    fixedColorRules: selected.filter(({ fixedColors }) => fixedColors).length,
    dependencyRows: Math.max(0, ...formulas.map(({ rows }) => rows)),
    dependencyColumns: Math.max(0, ...formulas.map(({ columns }) => columns)),
  };
}
