import { fail, FormulaError } from './errors.js';
import type { AST, FormulaValue, Reference } from './types.js';

import { checked, number, truth } from './coercion.js';
import { acceptsFunctionArity, functionDefinition } from './functions.js';
import { Aggregate } from './aggregate.js';
import { lookup } from './lookup.js';
import { switchValue } from './switch.js';
import { conditional, sumProduct } from './conditional.js';
import { calendar, evaluateDate, type DateSystem } from './dates.js';
import {
  combinations,
  directedRound,
  factorial,
  integerQuotient,
  modulo,
  nearestMultiple,
  nearestRound,
  roundMultiple,
  roundToParity,
} from './numeric.js';
import {
  evaluateText,
  extractText,
  findText,
  formulaText,
  FORMULA_TEXT_LIMIT,
  parseNumberText,
  TextJoin,
} from './text.js';
export { supportedFunctions } from './functions.js';

const errorTypeCodes = new Map([
  ['#NULL!', 1],
  ['#DIV/0!', 2],
  ['#VALUE!', 3],
  ['#REF!', 4],
  ['#NAME?', 5],
  ['#NUM!', 6],
  ['#N/A', 7],
  ['#GETTING_DATA', 8],
]);

function evaluateScalarInspection(name: string, value: FormulaValue): boolean | number {
  const error = value !== null && typeof value === 'object' ? value.error : undefined;
  if (error === '#LIMIT!' || error === '#CYCLE!') fail(error);
  switch (name) {
    case 'ISBLANK':
      return value === null;
    case 'ISNUMBER':
      return typeof value === 'number';
    case 'ISTEXT':
      return typeof value === 'string';
    case 'ISNONTEXT':
      return typeof value !== 'string';
    case 'ISLOGICAL':
      return typeof value === 'boolean';
    case 'ISERROR':
      return error !== undefined;
    case 'ISERR':
      return error !== undefined && error !== '#N/A';
    case 'ISNA':
      return error === '#N/A';
    case 'TYPE':
      if (error !== undefined) return 16;
      if (typeof value === 'string') return 2;
      if (typeof value === 'boolean') return 4;
      return 1;
    case 'ERROR.TYPE':
      return errorTypeCodes.get(error ?? '') ?? fail('#N/A');
    default:
      return fail('#NAME?');
  }
}

export function evaluateFormula(
  ast: AST,
  read: (ref: Reference) => FormulaValue,
  maxCells = 200000,
  dateSystem: DateSystem = '1900',
  textWork?: { remaining: number },
  clock = Date.now,
): FormulaValue {
  let budget = maxCells;
  let instant: number | undefined;
  const readClock = () => (instant ??= clock());
  type Result = FormulaValue | FormulaValue[];
  const single = (v: Result): FormulaValue => (Array.isArray(v) ? fail() : v);
  const readReference = (ref: Reference): FormulaValue => {
    const value = read(ref);
    return typeof value === 'number' && !Number.isFinite(value) ? { error: '#NUM!' } : value;
  };
  function run(n: AST): Result {
    if (--budget < 0) fail('#LIMIT!');
    if (n.kind === 'literal' || n.kind === 'ref') {
      const value = n.kind === 'literal' ? n.value : readReference(n);
      return typeof value === 'number' && !Number.isFinite(value) ? fail('#NUM!') : value;
    }
    if (n.kind === 'range') return fail();
    if (n.kind === 'name') return fail(n.error ?? '#NAME?');
    if (n.kind === 'unary') {
      const v = number(single(run(n.value)));
      return n.op === '-' ? -v : n.op === '%' ? v / 100 : v;
    }
    if (n.kind === 'binary') {
      const a = checked(single(run(n.left))),
        b = checked(single(run(n.right)));
      if (n.op === '&') {
        const result = formulaText(a) + formulaText(b);
        return result.length <= FORMULA_TEXT_LIMIT ? result : fail();
      }
      if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) {
        const x = typeof a === 'string' ? a.toLowerCase() : (a ?? 0),
          y = typeof b === 'string' ? b.toLowerCase() : (b ?? 0);
        const rank = (value: typeof x) =>
          typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2;
        const cmp = x === y ? 0 : typeof x === typeof y ? (x < y ? -1 : 1) : rank(x) - rank(y);
        return n.op === '='
          ? cmp === 0
          : n.op === '<>'
            ? cmp !== 0
            : n.op === '<'
              ? cmp < 0
              : n.op === '>'
                ? cmp > 0
                : n.op === '<='
                  ? cmp <= 0
                  : cmp >= 0;
      }
      const x = number(a),
        y = number(b);
      const result =
        n.op === '+'
          ? x + y
          : n.op === '-'
            ? x - y
            : n.op === '*'
              ? x * y
              : n.op === '/'
                ? y === 0
                  ? fail('#DIV/0!')
                  : x / y
                : x ** y;
      return Number.isFinite(result) ? result : fail('#NUM!');
    }
    const definition = functionDefinition(n.name);
    if (!definition) return fail('#NAME?');
    if (!acceptsFunctionArity(definition, n.args.length)) fail();
    if (
      definition.evaluation === 'conditional' ||
      definition.evaluation === 'sumproduct' ||
      definition.evaluation === 'lookup' ||
      definition.evaluation === 'switch' ||
      definition.evaluation === 'delimiter' ||
      definition.evaluation === 'calendar'
    ) {
      const iterator =
        definition.evaluation === 'calendar'
          ? calendar(n.name, n.args, dateSystem)
          : definition.evaluation === 'sumproduct'
            ? sumProduct(n.args)
            : (definition.evaluation === 'lookup'
                ? lookup
                : definition.evaluation === 'switch'
                  ? switchValue
                  : definition.evaluation === 'delimiter'
                    ? extractText
                    : conditional)(n.name, n.args, (textWork ??= { remaining: 1_000_000 }));
      let step = iterator.next();
      while (!step.done) step = iterator.next(single(run(step.value)));
      return step.value;
    }
    if (n.name === 'TRUE' || n.name === 'FALSE') return n.name === 'TRUE';
    if (n.name === 'IF') {
      return single(
        truth(single(run(n.args[0]))) ? run(n.args[1]) : n.args[2] ? run(n.args[2]) : false,
      );
    }
    if (n.name === 'IFS') {
      for (let i = 0; i < n.args.length; i += 2)
        if (truth(single(run(n.args[i])))) return single(run(n.args[i + 1]));
      return fail('#N/A');
    }
    if (n.name === 'IFERROR' || n.name === 'IFNA') {
      try {
        const v = run(n.args[0]);
        checked(single(v));
        return v;
      } catch (e) {
        if (
          e instanceof FormulaError &&
          e.code !== '#LIMIT!' &&
          e.code !== '#CYCLE!' &&
          (n.name === 'IFERROR' || e.code === '#N/A')
        )
          return run(n.args[1]);
        throw e;
      }
    }
    if (definition.evaluation === 'predicate') {
      const [argument] = n.args;
      if (argument.kind === 'range') fail();
      let value: FormulaValue;
      try {
        value = single(run(argument));
      } catch (error) {
        if (!(error instanceof FormulaError)) throw error;
        value = { error: error.code };
      }
      return evaluateScalarInspection(n.name, value);
    }
    if (definition.evaluation === 'aggregate' || definition.evaluation === 'text') {
      const argument = (node: AST) => {
        try {
          return single(run(node));
        } catch (error) {
          if (!(error instanceof FormulaError) || error.code === '#LIMIT!') throw error;
          return { error: error.code };
        }
      };
      const aggregate =
        definition.evaluation === 'aggregate'
          ? new Aggregate(n.name)
          : n.name === 'TEXTJOIN'
            ? new TextJoin(argument(n.args[0]), argument(n.args[1]))
            : new TextJoin();
      for (const arg of n.name === 'TEXTJOIN' ? n.args.slice(2) : n.args) {
        if (arg.kind === 'range') {
          if (--budget < 0) fail('#LIMIT!');
          for (
            let row = Math.min(arg.start.row, arg.end.row);
            row <= Math.max(arg.start.row, arg.end.row);
            row++
          )
            for (
              let column = Math.min(arg.start.column, arg.end.column);
              column <= Math.max(arg.start.column, arg.end.column);
              column++
            ) {
              if (--budget < 0) fail('#LIMIT!');
              aggregate.add(readReference({ ...arg.start, row, column }), true);
            }
          continue;
        }
        let value: Result;
        try {
          value = run(arg);
        } catch (error) {
          if (!(error instanceof FormulaError) || error.code === '#LIMIT!') throw error;
          value = { error: error.code };
        }
        aggregate.add(single(value), arg.kind === 'ref');
      }
      return aggregate.result();
    }
    const vals = n.args.map((arg) => checked(single(run(arg))));
    if (n.name === 'FIND' || n.name === 'SEARCH')
      return findText(vals, n.name === 'SEARCH', (textWork ??= { remaining: 1_000_000 }));
    if (n.name === 'NUMBERVALUE')
      return parseNumberText(vals, (textWork ??= { remaining: 1_000_000 }));
    const date = evaluateDate(n.name, vals, dateSystem, readClock);
    if (date !== undefined) return date;
    const text = evaluateText(n.name, vals);
    if (text !== undefined) return text;
    if (n.name === 'ROUNDUP' || n.name === 'ROUNDDOWN')
      return directedRound(number(vals[0]), number(vals[1]), n.name === 'ROUNDUP');
    if (n.name === 'TRUNC')
      return directedRound(number(vals[0]), vals.length === 2 ? number(vals[1]) : 0, false);
    if (n.name === 'MROUND') return nearestMultiple(number(vals[0]), number(vals[1]));
    if (n.name === 'EVEN' || n.name === 'ODD')
      return roundToParity(number(vals[0]), n.name === 'ODD');
    if (n.name === 'CEILING' || n.name === 'FLOOR') {
      const value = number(vals[0]);
      const significance = number(vals[1]);
      if (value > 0 && significance < 0) fail('#NUM!');
      if (n.name === 'FLOOR' && value !== 0 && significance === 0) fail('#DIV/0!');
      return roundMultiple(value, significance, n.name === 'CEILING', Number(significance < 0));
    }
    if (
      n.name === 'CEILING.MATH' ||
      n.name === 'FLOOR.MATH' ||
      n.name === 'CEILING.PRECISE' ||
      n.name === 'FLOOR.PRECISE' ||
      n.name === 'ISO.CEILING'
    )
      return roundMultiple(
        number(vals[0]),
        vals.length > 1 ? number(vals[1]) : 1,
        n.name === 'CEILING.MATH' || n.name === 'CEILING.PRECISE' || n.name === 'ISO.CEILING',
        vals.length > 2 ? number(vals[2]) : 0,
      );
    if (n.name === 'INT') return Math.floor(number(vals[0])) || 0;
    if (n.name === 'MOD') return modulo(number(vals[0]), number(vals[1]));
    if (n.name === 'QUOTIENT') return integerQuotient(number(vals[0]), number(vals[1]));
    if (n.name === 'FACT' || n.name === 'FACTDOUBLE')
      return factorial(number(vals[0]), n.name === 'FACT' ? 1n : 2n);
    if (n.name === 'COMBIN' || n.name === 'COMBINA')
      return combinations(number(vals[0]), number(vals[1]), n.name === 'COMBINA');
    if (n.name === 'NOT') return !truth(vals[0]);
    if (n.name === 'ABS') return Math.abs(number(vals[0]));
    if (n.name === 'N') return typeof vals[0] === 'number' ? vals[0] : Number(vals[0] === true);
    if (n.name === 'SIGN') return Math.sign(number(vals[0])) || 0;
    if (n.name === 'SQRT') {
      const value = number(vals[0]);
      return value < 0 ? fail('#NUM!') : Math.sqrt(value) || 0;
    }
    if (n.name === 'EXP') {
      const value = Math.exp(number(vals[0]));
      return Number.isFinite(value) ? value : fail('#NUM!');
    }
    if (n.name === 'LN' || n.name === 'LOG10' || n.name === 'LOG') {
      const value = number(vals[0]);
      const base = vals.length === 2 ? number(vals[1]) : 10;
      if (value <= 0 || base <= 0 || base === 1) fail('#NUM!');
      if (n.name === 'LN') return Math.log(value);
      if (base === 10) return Math.log10(value);
      if (base === 2) return Math.log2(value);
      return Math.log(value) / Math.log(base) || 0;
    }
    if (n.name === 'ROUND') {
      const digits = Math.trunc(number(vals[1]));
      return nearestRound(number(vals[0]), digits);
    }
    if (n.name === 'PI') return Math.PI;
    if (n.name === 'RADIANS') return number(vals[0]) * (Math.PI / 180) || 0;
    if (n.name === 'DEGREES') {
      const degrees = number(vals[0]) * (180 / Math.PI);
      return Number.isFinite(degrees) ? degrees || 0 : fail('#NUM!');
    }
    if (n.name === 'SIN') return Math.sin(number(vals[0])) || 0;
    if (n.name === 'COS') return Math.cos(number(vals[0]));
    if (n.name === 'TAN') return Math.tan(number(vals[0])) || 0;
    if (n.name === 'ASIN' || n.name === 'ACOS') {
      const value = number(vals[0]);
      if (Math.abs(value) > 1) return fail('#NUM!');
      return n.name === 'ASIN' ? Math.asin(value) || 0 : Math.acos(value);
    }
    if (n.name === 'ATAN') return Math.atan(number(vals[0])) || 0;
    if (n.name === 'ATAN2') {
      const x = number(vals[0]) || 0;
      const y = number(vals[1]) || 0;
      return x === 0 && y === 0 ? fail('#DIV/0!') : Math.atan2(y, x) || 0;
    }
    return fail('#NAME?');
  }
  try {
    const result = single(run(ast));
    return typeof result === 'number' && !Number.isFinite(result) ? { error: '#NUM!' } : result;
  } catch (e) {
    if (e instanceof FormulaError) return { error: e.code };
    throw e;
  }
}
