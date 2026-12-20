import { checked, compareTypedScalars as compare, number, truth } from './coercion.js';
import { wildcard } from './criteria.js';
import { fail } from './errors.js';
import { orderStatistic } from './order-statistics.js';
import { area, cell, type Area } from './ranges.js';
import type { AST, FormulaValue } from './types.js';

const vectorLength = (range: Area) =>
  range.rows === 1 ? range.columns : range.columns === 1 ? range.rows : fail();
const vectorCell = (range: Area, index: number) =>
  cell(range, range.rows === 1 ? 0 : index, range.rows === 1 ? index : 0);
const optionalArgument = (arg: AST | undefined) =>
  arg?.kind === 'literal' && arg.value === null ? undefined : arg;

function* rank(average: boolean, args: AST[]): Generator<AST, FormulaValue, FormulaValue> {
  const target = number(yield args[0]);
  const source = args[1];
  const range = source.kind === 'range' ? area(source) : undefined;
  const ascending = args[2] !== undefined && number(yield args[2]) !== 0;
  let before = 0;
  let ties = 0;
  const count = (value: FormulaValue) => {
    checked(value);
    if (typeof value !== 'number') return;
    if (value === target) ties++;
    else if (ascending ? value < target : value > target) before++;
  };
  if (range) {
    for (let row = 0; row < range.rows; row++)
      for (let column = 0; column < range.columns; column++) count(yield cell(range, row, column));
  } else count(yield source);
  if (ties === 0) return fail('#N/A');
  return before + 1 + (average ? (ties - 1) / 2 : 0);
}

/** Shared iterator for scalar lookups, rankings and order statistics. */
export function* lookup(
  name: string,
  args: AST[],
  work = { remaining: 1_000_000 },
): Generator<AST, FormulaValue, FormulaValue> {
  if (name === 'RANK' || name === 'RANK.EQ' || name === 'RANK.AVG')
    return yield* rank(name === 'RANK.AVG', args);
  if (
    name === 'MEDIAN' ||
    name === 'LARGE' ||
    name === 'SMALL' ||
    name === 'PERCENTILE' ||
    name === 'PERCENTILE.INC' ||
    name === 'PERCENTILE.EXC' ||
    name === 'QUARTILE' ||
    name === 'QUARTILE.INC' ||
    name === 'QUARTILE.EXC'
  )
    return yield* orderStatistic(name, args);
  if (name === 'INDEX') {
    const range = area(args[0]);
    let row = Math.trunc(number(yield args[1])),
      column = args[2] ? Math.trunc(number(yield args[2])) : 1;
    if (!args[2] && range.rows === 1) {
      column = row;
      row = 1;
    }
    if (row < 1 || column < 1) return fail(); // Array/reference-valued INDEX is not in this profile.
    if (row > range.rows || column > range.columns) return fail('#REF!');
    return (yield cell(range, row - 1, column - 1)) ?? 0;
  }
  const xlookup = name === 'XLOOKUP';
  const fallback = xlookup ? optionalArgument(args[3]) : undefined;
  const xmatch = name === 'XMATCH';
  const horizontal = name === 'HLOOKUP';
  const tableLookup = horizontal || name === 'VLOOKUP';
  const target = checked(yield args[0]);
  const range = area(args[1]);
  let resultRange: Area | undefined,
    length: number,
    resultIndex = 0,
    mode = 0,
    direction = 1,
    ordered = false;
  if (tableLookup) {
    resultIndex = Math.trunc(number(yield args[2])) - 1;
    if (resultIndex < 0) return fail();
    if (resultIndex >= (horizontal ? range.rows : range.columns)) return fail('#REF!');
    ordered = !args[3] || truth(yield args[3]);
    if (ordered) mode = -1;
    length = horizontal ? range.columns : range.rows;
  } else {
    length = vectorLength(range);
    if (name === 'MATCH') {
      const matchType = args[2] ? number(yield args[2]) : 1;
      if (![0, 1, -1].includes(matchType)) return fail();
      ordered = matchType !== 0;
      mode = -matchType;
    } else {
      if (xlookup) {
        resultRange = area(args[2]);
        if (resultRange.rows !== range.rows || resultRange.columns !== range.columns) return fail();
      }
      const matchMode = optionalArgument(args[xlookup ? 4 : 2]),
        searchMode = optionalArgument(args[xlookup ? 5 : 3]);
      if (matchMode) mode = number(yield matchMode);
      if (searchMode) direction = number(yield searchMode);
      if (
        ![0, -1, 1, 2].includes(mode) ||
        ![1, -1, 2, -2].includes(direction) ||
        (mode === 2 && Math.abs(direction) === 2)
      )
        return fail();
    }
  }
  if (Math.abs(direction) === 2) {
    // The caller must supply sorted keys; checking every key would defeat binary search.
    let low = 0,
      high = length;
    const ascending = direction === 2;
    while (low < high) {
      const mid = low + Math.floor((high - low) / 2);
      const comparison = compare(checked(yield vectorCell(range, mid)), target, work);
      if (comparison === undefined) return fail();
      if (ascending ? comparison < 0 : comparison > 0) low = mid + 1;
      else high = mid;
    }
    let found = -1;
    if (low < length) {
      const comparison = compare(checked(yield vectorCell(range, low)), target, work);
      if (comparison === undefined) return fail();
      if (comparison === 0) found = low;
    }
    if (found < 0 && mode !== 0) {
      const candidate = (mode === -1) === ascending ? low - 1 : low;
      if (candidate >= 0 && candidate < length) found = candidate;
    }
    if (found < 0) return fallback ? yield fallback : { error: '#N/A' };
    if (xmatch) return found + 1;
    return (yield vectorCell(resultRange!, found)) ?? 0;
  }
  const pattern =
    typeof target === 'string' && !ordered && (!(xlookup || xmatch) || mode === 2)
      ? wildcard(target, work)
      : undefined;
  let found = -1,
    best: FormulaValue = null,
    previous: FormulaValue = null,
    hasPrevious = false;
  for (let step = 0; step < length; step++) {
    const index = direction === -1 ? length - step - 1 : step;
    const value = checked(
      yield tableLookup
        ? cell(range, horizontal ? 0 : index, horizontal ? index : 0)
        : vectorCell(range, index),
    );
    if (ordered && hasPrevious) {
      const order = compare(previous, value, work);
      if (order === undefined || (mode === -1 ? order > 0 : order < 0)) return fail();
    }
    previous = value;
    hasPrevious = true;
    // Exact wildcard searches do not use an ordered comparison.
    const cmp = pattern ? undefined : compare(value, target, work);
    if (ordered && cmp === undefined) return fail();
    const equal = pattern ? typeof value === 'string' && pattern(value) : cmp === 0;
    if (equal) {
      found = index;
      best = value;
      if (!ordered) break;
      continue;
    }
    if (
      (mode === -1 && cmp !== undefined && cmp < 0) ||
      (mode === 1 && cmp !== undefined && cmp > 0)
    ) {
      const comparison = found < 0 ? 0 : compare(value, best, work)!;
      const better =
        found < 0 ||
        (mode === -1 ? comparison > 0 : comparison < 0) ||
        (ordered && comparison === 0);
      if (better) {
        found = index;
        best = value;
      }
    }
  }
  if (found < 0) return fallback ? yield fallback : { error: '#N/A' };
  if (name === 'MATCH' || xmatch) return found + 1;
  return (
    (yield tableLookup
      ? cell(range, horizontal ? resultIndex : found, horizontal ? found : resultIndex)
      : vectorCell(resultRange!, found)) ?? 0
  );
}
