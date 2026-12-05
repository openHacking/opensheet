import { normalizeFormulaPrecedence } from '@opensheetjs/core';
import { functionDefinition, parseNamedFormula } from '@opensheetjs/formula';

/** Calc can reject empty trailing lookup options. Interior slots still carry meaning. */
function omitTrailingLookupOptions(expression: string): string {
  if (!/XLOOKUP|XMATCH/i.test(expression) || !/,\s*\)/.test(expression)) return expression;
  const calls: ({ name: string; start: number; commas: number[] } | undefined)[] = [];
  let output = '';
  let copied = 0;
  const tokens =
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.])(?:_xlfn\.)?(XLOOKUP|XMATCH)\s*\(|[(),[\]{}]/gi;
  for (const { 0: token, 1: name, index } of expression.matchAll(tokens)) {
    if (token === '(') calls.push(undefined);
    else if (name)
      calls.push({ name: name.toUpperCase(), start: index + token.length, commas: [] });
    else if (token === ',') calls.at(-1)?.commas.push(index);
    else if (token === ')') {
      if (!calls.length) return expression;
      const call = calls.pop();
      if (!call) continue;
      const { start, commas } = call;
      const { minArgs, maxArgs } = functionDefinition(call.name)!;
      if (commas.length < minArgs || commas.length >= maxArgs) continue;
      if (
        commas
          .slice(0, minArgs)
          .some((comma, i) => !expression.slice(i === 0 ? start : commas[i - 1] + 1, comma).trim())
      )
        continue;
      let end = index;
      for (let i = commas.length - 1; i >= minArgs - 1; i--) {
        if (expression.slice(commas[i] + 1, end).trim()) break;
        end = commas[i];
      }
      if (end < index) {
        output += expression.slice(copied, end);
        copied = index;
      }
    } else if (token.length === 1) return expression;
  }
  return calls.length ? expression : output + expression.slice(copied);
}

/** Keep out-of-range numeric literals as numeric errors in spreadsheet readers. */
function encodeOverflowingLiterals(expression: string): string {
  if (expression.length > 32768 || !/(?:[eE][+-]?\d{2}|\d{128})/.test(expression))
    return expression;
  const tokens =
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.$])((?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)(?![\w.$])/g;
  const encoded = expression.replace(tokens, (token, numeric: string | undefined) =>
    numeric !== undefined && !Number.isFinite(Number(numeric)) ? '#NUM!' : token,
  );
  if (encoded === expression) return expression;
  try {
    // The parser must recognize the same tree. This protects identifiers, external
    // references, structured references and formulas outside the supported grammar.
    if (
      JSON.stringify(parseNamedFormula(expression)) === JSON.stringify(parseNamedFormula(encoded))
    )
      return encoded;
  } catch {
    // Leave formulas that cannot be verified in their original form.
  }
  return expression;
}

/** OOXML requires the future-function prefix for these supported modern functions. */
export function toXlsxFormula(expression: string): string {
  return omitTrailingLookupOptions(encodeOverflowingLiterals(expression)).replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.])(?:_xlfn\.)?(CONCAT|TEXTJOIN|TEXTBEFORE|TEXTAFTER|IFNA|IFS|DAYS|XLOOKUP|XMATCH|CEILING\.MATH|FLOOR\.MATH|ISOWEEKNUM|UNICHAR|UNICODE|MINIFS|MAXIFS|XOR|NUMBERVALUE)(?=\s*\()/gi,
    (token, name: string | undefined) => (name ? `_xlfn.${name.toUpperCase()}` : token),
  );
}

/** Conservatively flag cases where OpenSheet's current power grammar can differ from Excel. */
export function mayDifferInPowerPrecedence(expression: string): boolean {
  if (!expression.includes('^')) return false;
  const powers = [0];
  let expectOperand = true;
  let prefixSign = false;
  let power = false;
  const number = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
  for (let i = 0; i < expression.length; i++) {
    const character = expression[i];
    number.lastIndex = i;
    const numeric = expectOperand ? number.exec(expression) : null;
    if (numeric) {
      i = number.lastIndex - 1;
      expectOperand = false;
    } else if (character === '"' || character === "'") {
      const quote = character;
      while (++i < expression.length) {
        if (expression[i] !== quote) continue;
        if (expression[i + 1] === quote) i++;
        else break;
      }
      expectOperand = false;
    } else if (/\s/.test(character)) continue;
    else if (character === '(') {
      powers.push(0);
      expectOperand = true;
    } else if (character === ')') {
      if (powers.length > 1) powers.pop();
      expectOperand = false;
    } else if (character === '^') {
      power = true;
      if (++powers[powers.length - 1] > 1) return true;
      expectOperand = true;
    } else if ('+-*/&=<>:,'.includes(character)) {
      if (expectOperand && (character === '-' || character === '+')) {
        prefixSign = true;
      } else powers[powers.length - 1] = 0;
      expectOperand = true;
    } else if (character !== '%') expectOperand = false;
  }
  return power && prefixSign;
}
/** Per-conversion bounded memoization avoids retaining workbook formulas after conversion. */
export function createPrecedenceNormalizer(names = false) {
  const cache = new Map<string, string | null>();
  return (expression: string, source: 'native' | 'spreadsheet'): string | undefined => {
    const cacheable = expression.length <= 256;
    const key = cacheable ? `${source}:${expression}` : '';
    if (cacheable && cache.has(key)) return cache.get(key) ?? undefined;
    const normalized = normalizeFormulaPrecedence(expression, source, names);
    if (cacheable && cache.size < 256 && (normalized === undefined || normalized.length <= 1024))
      cache.set(key, normalized ?? null);
    return normalized;
  };
}
