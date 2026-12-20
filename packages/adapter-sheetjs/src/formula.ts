import { LIMITS, normalizeFormulaPrecedence } from '@opensheetjs/core';
import { evaluateFormula, functionDefinition, parseNamedFormula } from '@opensheetjs/formula';

function hasInvalidNumericText(args: string): boolean {
  try {
    const call = parseNamedFormula(`NUMBERVALUE(${args})`);
    return (
      call.kind === 'call' &&
      call.args.every((arg) => arg.kind === 'literal') &&
      typeof evaluateFormula(call, () => null) !== 'number'
    );
  } catch {
    return true;
  }
}

/** Keep native option defaults when readers would interpret an omitted argument differently. */
function encodeOptionalArguments(expression: string): string {
  if (
    !/NUMBERVALUE/i.test(expression) &&
    (!/XLOOKUP|XMATCH/i.test(expression) || !/,\s*\)/.test(expression))
  )
    return expression;
  const calls: ({ name: string; start: number; commas: number[] } | undefined)[] = [];
  const edits: { start: number; end: number; text: string }[] = [];
  const tokens =
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.])(?:_xlfn\.)?(NUMBERVALUE|XLOOKUP|XMATCH)\s*\(|[(),[\]{}]/gi;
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
      if (call.name === 'NUMBERVALUE') {
        if (commas.length > 2) continue;
        const input = expression.slice(start, commas[0] ?? index).trim();
        if (!input) continue;
        if (input.startsWith('"') && hasInvalidNumericText(expression.slice(start, index)))
          continue;
        const separators = ['"."', '","'];
        for (const [option, separator] of separators.entries()) {
          const comma = commas[option];
          if (comma === undefined) {
            edits.push({
              start: index,
              end: index,
              text: ',' + separators.slice(option).join(','),
            });
            break;
          }
          const end = commas[option + 1] ?? index;
          if (!expression.slice(comma + 1, end).trim())
            edits.push({ start: comma + 1, end, text: separator });
        }
        continue;
      }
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
      if (end < index) edits.push({ start: end, end: index, text: '' });
    } else if (token.length === 1) return expression;
  }
  if (calls.length || !edits.length) return expression;
  let output = '';
  let copied = 0;
  for (const edit of edits.sort((a, b) => a.start - b.start)) {
    output += expression.slice(copied, edit.start) + edit.text;
    copied = edit.end;
  }
  output += expression.slice(copied);
  return output.length <= LIMITS.text ? output : expression;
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

/** Write the OOXML spelling of supported modern functions. */
export function toXlsxFormula(expression: string): string {
  return encodeOptionalArguments(encodeOverflowingLiterals(expression)).replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.])(?:_xlfn\.)?(CONCAT|TEXTJOIN|TEXTBEFORE|TEXTAFTER|IFNA|IFS|SWITCH|DAYS|XLOOKUP|XMATCH|RANK\.(?:EQ|AVG)|(?:PERCENTILE|QUARTILE)\.(?:INC|EXC)|(?:VAR|STDEV)\.[PS]|(?:CEILING|FLOOR)\.(?:MATH|PRECISE)|ISO\.CEILING|ISOWEEKNUM|UNICHAR|UNICODE|MINIFS|MAXIFS|XOR|NUMBERVALUE|COMBINA)(?=\s*\()/gi,
    (token, name: string | undefined) => {
      if (!name) return token;
      const normalized = name.toUpperCase();
      return normalized === 'ISO.CEILING' ? normalized : `_xlfn.${normalized}`;
    },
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
