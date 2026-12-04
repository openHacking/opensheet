import { LIMITS, parseAddress, type CellValue, type Rect } from '@opensheetjs/core';
import { evaluateFormula, functionDefinition } from '@opensheetjs/formula';
import { parseXlsxDecimalLiteral } from './validation-decimal.js';
import type { XlsxFormulaTarget } from './xlsx-targets.js';

type Comparison = '=' | '<>' | '<' | '<=' | '>' | '>=';
type Predicate = {
  expression: string;
  dependency?: {
    range: Rect;
    position: (row: number, column: number) => { row: number; column: number };
  };
  matches: (value: CellValue) => boolean;
};

export function constantBooleanCall(expression: string): boolean | undefined {
  const name = /^\s*(TRUE|FALSE)\s*\(\s*\)\s*$/i.exec(expression)?.[1];
  return name === undefined ? undefined : name.toUpperCase() === 'TRUE';
}

/** A bounded subset with Boolean results and at most one same-sheet scalar dependency. */
export function validationFormula(
  source: string,
  target: XlsxFormulaTarget,
): Predicate | undefined {
  // Excel's Validation.Add API limits Formula1 to 255 characters.
  if (source.length > 256) return;
  const expression = source.trim().replace(/^=/, '').trim();
  if (expression.length > 255) return;
  const constant = /^(TRUE|FALSE)(?:\(\s*\))?$/i.exec(expression);
  if (constant) {
    const name = constant[1].toUpperCase();
    return { expression: `${name}()`, matches: () => name === 'TRUE' };
  }
  const comparison =
    /^(\$?[A-Z]{1,3}\$?[1-9]\d{0,6})\s*(<>|<=|>=|=|<|>)\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)$/i.exec(
      expression,
    );
  const predicate = /^([A-Z]+)\s*\(\s*(\$?[A-Z]{1,3}\$?[1-9]\d{0,6})\s*\)$/i.exec(expression);
  const name = predicate?.[1].toUpperCase();
  const supported = name && functionDefinition(name)?.evaluation === 'predicate';
  const cell = (supported ? predicate?.[2] : comparison?.[1])?.toUpperCase();
  if (!cell) return;
  const start = parseAddress(cell);
  const fixedColumn = cell.startsWith('$');
  const fixedRow = /\$\d/.test(cell);
  if (
    (!fixedRow && target.sharedStartRow === false) ||
    (!fixedColumn && target.sharedStartColumn === false)
  )
    return;
  const endRow = start.row + (fixedRow ? 1 : target.endRow - target.startRow);
  const endColumn = start.column + (fixedColumn ? 1 : target.endColumn - target.startColumn);
  if (endRow > LIMITS.rows || endColumn > LIMITS.columns) return;
  const dependency: NonNullable<Predicate['dependency']> = {
    range: { startRow: start.row, startColumn: start.column, endRow, endColumn },
    position: (row, column) => ({
      row: start.row + (fixedRow ? 0 : row - target.startRow),
      column: start.column + (fixedColumn ? 0 : column - target.startColumn),
    }),
  };
  if (supported)
    return {
      expression: `${name}(${cell})`,
      dependency,
      matches: (value) =>
        evaluateFormula({ kind: 'call', name, args: [{ kind: 'literal', value }] }, () => null) ===
        true,
    };
  if (!comparison) return;
  const operator = comparison[2] as Comparison;
  const right = parseXlsxDecimalLiteral(comparison[3]);
  if (right === undefined) return;
  return {
    expression: `${cell}${operator}${right}`,
    dependency,
    matches(value) {
      if (value !== null && typeof value === 'object') return false;
      // Native comparisons treat blank references as zero and order text and
      // logical values above numbers. Target blanks are handled by allowBlank.
      const left = value ?? 0;
      const order = typeof left === 'number' ? Math.sign(left - right) : 1;
      switch (operator) {
        case '=':
          return order === 0;
        case '<>':
          return order !== 0;
        case '<':
          return order < 0;
        case '<=':
          return order <= 0;
        case '>':
          return order > 0;
        case '>=':
          return order >= 0;
      }
    },
  };
}
