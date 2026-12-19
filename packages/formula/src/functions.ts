export interface FunctionDefinition {
  readonly name: string;
  readonly minArgs: number;
  readonly maxArgs: number;
  /** Number of arguments added together above the minimum. Defaults to one. */
  readonly argumentStep?: 2;
  readonly signature: string;
  readonly evaluation:
    | 'scalar'
    | 'predicate'
    | 'aggregate'
    | 'lazy'
    | 'text'
    | 'conditional'
    | 'sumproduct'
    | 'lookup'
    | 'switch'
    | 'delimiter'
    | 'calendar';
  readonly description: string;
}

/** Shared runtime/help contract. Coercion details and exclusions live in docs/formulas.md. */
const definitionsInput: ReadonlyArray<
  readonly [
    name: string,
    minArgs: number,
    maxArgs: number,
    signature: string,
    evaluation: FunctionDefinition['evaluation'],
    description: string,
    options?: {
      allowEmptyOptionalArguments?: true;
      emptyArgumentStart?: number;
      emptyOptionalArgumentDefault?: number;
      repeatPair?: true;
      repeatParameters?: 2;
    },
  ]
> = [
  [
    'ROUNDUP',
    2,
    2,
    'ROUNDUP(number, digits)',
    'scalar',
    'Round away from zero on the shortest decimal representation; digits truncate toward zero.',
  ],
  [
    'ROUNDDOWN',
    2,
    2,
    'ROUNDDOWN(number, digits)',
    'scalar',
    'Round toward zero on the shortest decimal representation; digits truncate toward zero.',
  ],
  [
    'CEILING',
    2,
    2,
    'CEILING(number, significance)',
    'scalar',
    'Round to a multiple using legacy sign rules for negative numbers and significance.',
  ],
  [
    'CEILING.PRECISE',
    1,
    2,
    'CEILING.PRECISE(number, [significance])',
    'scalar',
    'Round up to a multiple of the absolute significance, which defaults to 1.',
    { allowEmptyOptionalArguments: true, emptyOptionalArgumentDefault: 1 },
  ],
  [
    'ISO.CEILING',
    1,
    2,
    'ISO.CEILING(number, [significance])',
    'scalar',
    'Round up to a multiple of the absolute significance, which defaults to 1.',
    { allowEmptyOptionalArguments: true, emptyOptionalArgumentDefault: 1 },
  ],
  [
    'CEILING.MATH',
    1,
    3,
    'CEILING.MATH(number, [significance], [mode])',
    'scalar',
    'Round up to a multiple. Nonzero mode reverses the direction for negative numbers.',
  ],
  [
    'TRUNC',
    1,
    2,
    'TRUNC(number, [digits])',
    'scalar',
    'Drop digits toward zero. Defaults to an integer.',
  ],
  [
    'MROUND',
    2,
    2,
    'MROUND(number, multiple)',
    'scalar',
    'Round to the nearest multiple of the same sign, with ties away from zero.',
  ],
  ['EVEN', 1, 1, 'EVEN(number)', 'scalar', 'Round away from zero to an even integer.'],
  ['ODD', 1, 1, 'ODD(number)', 'scalar', 'Round away from zero to an odd integer.'],
  ['SIGN', 1, 1, 'SIGN(number)', 'scalar', 'Return -1, 0 or 1 according to the sign.'],
  ['SQRT', 1, 1, 'SQRT(number)', 'scalar', 'Return the nonnegative square root.'],
  ['EXP', 1, 1, 'EXP(number)', 'scalar', 'Raise e to the specified exponent.'],
  ['LN', 1, 1, 'LN(number)', 'scalar', 'Return the natural logarithm of a positive number.'],
  ['LOG10', 1, 1, 'LOG10(number)', 'scalar', 'Return the base-10 logarithm of a positive number.'],
  ['PI', 0, 0, 'PI()', 'scalar', 'Return the constant pi.'],
  ['RADIANS', 1, 1, 'RADIANS(angle)', 'scalar', 'Convert degrees to radians.'],
  ['DEGREES', 1, 1, 'DEGREES(angle)', 'scalar', 'Convert radians to degrees.'],
  ['SIN', 1, 1, 'SIN(angle)', 'scalar', 'Return the sine of an angle in radians.'],
  ['COS', 1, 1, 'COS(angle)', 'scalar', 'Return the cosine of an angle in radians.'],
  ['TAN', 1, 1, 'TAN(angle)', 'scalar', 'Return the tangent of an angle in radians.'],
  [
    'ASIN',
    1,
    1,
    'ASIN(number)',
    'scalar',
    'Return the arcsine in radians for a number from -1 to 1.',
  ],
  [
    'ACOS',
    1,
    1,
    'ACOS(number)',
    'scalar',
    'Return the arccosine in radians for a number from -1 to 1.',
  ],
  ['ATAN', 1, 1, 'ATAN(number)', 'scalar', 'Return the arctangent in radians.'],
  [
    'ATAN2',
    2,
    2,
    'ATAN2(x_num, y_num)',
    'scalar',
    'Return the angle in radians from the positive x-axis to (x, y).',
  ],
  [
    'LOG',
    1,
    2,
    'LOG(number, [base])',
    'scalar',
    'Return the logarithm in a positive base other than 1. The base defaults to 10 when absent.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'FLOOR',
    2,
    2,
    'FLOOR(number, significance)',
    'scalar',
    'Round to a multiple using legacy sign rules for negative numbers and significance.',
  ],
  [
    'FLOOR.PRECISE',
    1,
    2,
    'FLOOR.PRECISE(number, [significance])',
    'scalar',
    'Round down to a multiple of the absolute significance, which defaults to 1.',
    { allowEmptyOptionalArguments: true, emptyOptionalArgumentDefault: 1 },
  ],
  [
    'FLOOR.MATH',
    1,
    3,
    'FLOOR.MATH(number, [significance], [mode])',
    'scalar',
    'Round down to a multiple. Nonzero mode reverses the direction for negative numbers.',
  ],
  [
    'INT',
    1,
    1,
    'INT(number)',
    'scalar',
    'Floor to the nearest integer, including negative numbers.',
  ],
  [
    'MOD',
    2,
    2,
    'MOD(number, divisor)',
    'scalar',
    'Remainder with divisor sign; zero divisor returns DIV/0.',
  ],
  [
    'QUOTIENT',
    2,
    2,
    'QUOTIENT(numerator, denominator)',
    'scalar',
    'Return the integer part of decimal division, truncated toward zero.',
  ],
  ['FACT', 1, 1, 'FACT(number)', 'scalar', 'Return the factorial of a nonnegative integer.'],
  [
    'FACTDOUBLE',
    1,
    1,
    'FACTDOUBLE(number)',
    'scalar',
    'Return the product of positive integers of the same parity up to the given integer.',
  ],
  [
    'COMBIN',
    2,
    2,
    'COMBIN(number, number_chosen)',
    'scalar',
    'Count unordered selections without repetition.',
  ],
  [
    'COMBINA',
    2,
    2,
    'COMBINA(number, number_chosen)',
    'scalar',
    'Count unordered selections with repetition.',
  ],
  ['IFNA', 2, 2, 'IFNA(value, fallback)', 'lazy', 'Evaluate fallback only for the NA error.'],
  [
    'IFS',
    2,
    254,
    'IFS(test, value, ...)',
    'lazy',
    'Evaluate pairs in order and return the first matching scalar value; no match returns NA.',
    { repeatPair: true },
  ],
  [
    'SWITCH',
    3,
    254,
    'SWITCH(expression, value, result, ...)',
    'switch',
    'Return the first matching result or an optional final default. No match without a default returns NA.',
    { repeatParameters: 2 },
  ],
  [
    'CHOOSE',
    2,
    255,
    'CHOOSE(index_num, value1, [value2], ...)',
    'switch',
    'Select and evaluate one scalar choice by its one-based, truncated index.',
    { allowEmptyOptionalArguments: true, emptyArgumentStart: 0 },
  ],
  [
    'DATE',
    3,
    3,
    'DATE(year, month, day)',
    'scalar',
    'Construct a serial in the workbook date system, normalizing month/day overflow.',
  ],
  [
    'DATEVALUE',
    1,
    1,
    'DATEVALUE(date_text)',
    'scalar',
    'Convert an ISO date or local date-time string to a whole workbook date serial.',
  ],
  ['YEAR', 1, 1, 'YEAR(serial)', 'scalar', 'Gregorian year in the workbook date system.'],
  ['TODAY', 0, 0, 'TODAY()', 'scalar', 'Current UTC date as a workbook date serial.'],
  ['NOW', 0, 0, 'NOW()', 'scalar', 'Current UTC date and time as a workbook date serial.'],
  ['MONTH', 1, 1, 'MONTH(serial)', 'scalar', 'Month number in the workbook date system.'],
  [
    'DAY',
    1,
    1,
    'DAY(serial)',
    'scalar',
    'Day of month, including the 1900 compatibility leap day.',
  ],
  [
    'WORKDAY',
    2,
    3,
    'WORKDAY(start_date, days, [holidays])',
    'calendar',
    'Shift by whole working days, excluding Saturdays, Sundays and optional holidays.',
  ],
  [
    'NETWORKDAYS',
    2,
    3,
    'NETWORKDAYS(start_date, end_date, [holidays])',
    'calendar',
    'Count working days between two dates inclusive, with optional holidays.',
  ],
  [
    'WORKDAY.INTL',
    2,
    4,
    'WORKDAY.INTL(start_date, days, [weekend], [holidays])',
    'calendar',
    'Shift by whole working days with a custom weekend and optional holidays.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'NETWORKDAYS.INTL',
    2,
    4,
    'NETWORKDAYS.INTL(start_date, end_date, [weekend], [holidays])',
    'calendar',
    'Count working days inclusive with a custom weekend and optional holidays.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'DAYS',
    2,
    2,
    'DAYS(end, start)',
    'scalar',
    'Subtract date serials; ISO date text is supported, ambiguous locale text is not.',
  ],
  [
    'DATEDIF',
    3,
    3,
    'DATEDIF(start_date, end_date, unit)',
    'scalar',
    'Count complete days, months or years with D, M or Y, or return the remainder with MD, YM or YD.',
  ],
  [
    'DAYS360',
    2,
    3,
    'DAYS360(start_date, end_date, [method])',
    'scalar',
    'Count days on a 360-day calendar. FALSE uses the US method; TRUE uses the European method.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'YEARFRAC',
    2,
    3,
    'YEARFRAC(start_date, end_date, [basis])',
    'scalar',
    'Return the whole-day interval as a fraction of a year. Bases 0–4 are US 30/360, actual/actual, actual/360, actual/365 and European 30/360.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'EDATE',
    2,
    2,
    'EDATE(start_date, months)',
    'scalar',
    'Shift by calendar months and clamp to the last day of shorter months.',
  ],
  [
    'EOMONTH',
    2,
    2,
    'EOMONTH(start_date, months)',
    'scalar',
    'Return the last day of the shifted calendar month.',
  ],
  [
    'TIME',
    3,
    3,
    'TIME(hour, minute, second)',
    'scalar',
    'Build a time fraction from whole units, wrapping at midnight.',
  ],
  [
    'WEEKDAY',
    1,
    2,
    'WEEKDAY(serial, [return_type])',
    'scalar',
    'Weekday number with a configurable starting day and numbering base.',
  ],
  [
    'WEEKNUM',
    1,
    2,
    'WEEKNUM(serial, [return_type])',
    'scalar',
    'Calendar week number with a configurable week start or ISO mode.',
  ],
  [
    'ISOWEEKNUM',
    1,
    1,
    'ISOWEEKNUM(serial)',
    'scalar',
    'ISO week number for a Monday-starting week.',
  ],
  [
    'TIMEVALUE',
    1,
    1,
    'TIMEVALUE(time_text)',
    'scalar',
    'Parse a 24-hour clock time as a day fraction.',
  ],
  ['HOUR', 1, 1, 'HOUR(serial)', 'scalar', 'Hour of the time rounded to the nearest second.'],
  ['MINUTE', 1, 1, 'MINUTE(serial)', 'scalar', 'Minute of the time rounded to the nearest second.'],
  ['SECOND', 1, 1, 'SECOND(serial)', 'scalar', 'Second of the time rounded to the nearest second.'],
  [
    'SUMPRODUCT',
    1,
    255,
    'SUMPRODUCT(array1, [array2], ...)',
    'sumproduct',
    'Sum products of corresponding entries in equally shaped ranges.',
  ],
  [
    'SUMIF',
    2,
    3,
    'SUMIF(range, criterion, [sumRange])',
    'conditional',
    'Sum matching numeric cells; optional value range extends from its top-left.',
  ],
  [
    'SUMIFS',
    3,
    255,
    'SUMIFS(sumRange, criteriaRange, criterion, ...)',
    'conditional',
    'Sum numeric cells matching every criterion; shapes must agree.',
    { repeatPair: true },
  ],
  [
    'COUNTBLANK',
    1,
    1,
    'COUNTBLANK(range)',
    'conditional',
    'Count blanks and empty text in a referenced range.',
  ],
  [
    'COUNTIF',
    2,
    2,
    'COUNTIF(range, criterion)',
    'conditional',
    'Count matching cells with case-insensitive criteria and escaped wildcards.',
  ],
  [
    'COUNTIFS',
    2,
    254,
    'COUNTIFS(criteriaRange, criterion, ...)',
    'conditional',
    'Count cells matching every criterion; shapes must agree.',
    { repeatPair: true },
  ],
  [
    'AVERAGEIF',
    2,
    3,
    'AVERAGEIF(range, criterion, [averageRange])',
    'conditional',
    'Average matching numeric cells; no numeric matches returns DIV/0.',
  ],
  [
    'AVERAGEIFS',
    3,
    255,
    'AVERAGEIFS(averageRange, criteriaRange, criterion, ...)',
    'conditional',
    'Average numeric cells matching every criterion; shapes must agree.',
    { repeatPair: true },
  ],
  [
    'MINIFS',
    3,
    253,
    'MINIFS(minRange, criteriaRange, criterion, ...)',
    'conditional',
    'Find the smallest numeric cell matching every criterion. Returns zero without numeric matches.',
    { repeatPair: true },
  ],
  [
    'MAXIFS',
    3,
    253,
    'MAXIFS(maxRange, criteriaRange, criterion, ...)',
    'conditional',
    'Find the largest numeric cell matching every criterion. Returns zero without numeric matches.',
    { repeatPair: true },
  ],
  [
    'INDEX',
    2,
    3,
    'INDEX(range, row, [column])',
    'lookup',
    'Return one cell; positive scalar indices only.',
  ],
  [
    'MATCH',
    2,
    3,
    'MATCH(value, vector, [matchType])',
    'lookup',
    'Exact/wildcard or ordered approximate match. A missing match type defaults to 1; an empty slot uses 0.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'VLOOKUP',
    3,
    4,
    'VLOOKUP(value, table, column, [approximate])',
    'lookup',
    'Exact/wildcard or ordered approximate match. A missing option defaults to approximate; an empty slot uses exact.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'HLOOKUP',
    3,
    4,
    'HLOOKUP(value, table, row, [approximate])',
    'lookup',
    'Search the first row for an exact, wildcard or ordered approximate match and return a cell below it.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'XLOOKUP',
    3,
    6,
    'XLOOKUP(value, vector, results, [missing], [matchMode], [searchMode])',
    'lookup',
    'Search for a scalar result by exact, nearest or wildcard match. Empty optional arguments default to #N/A on a miss, exact matching and forward search.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'XMATCH',
    2,
    4,
    'XMATCH(value, vector, [matchMode], [searchMode])',
    'lookup',
    'Return the matching 1-based position with exact, nearest, wildcard or sorted binary lookup.',
    { allowEmptyOptionalArguments: true },
  ],
  ['TRUE', 0, 0, 'TRUE()', 'scalar', 'Return the logical value true.'],
  ['FALSE', 0, 0, 'FALSE()', 'scalar', 'Return the logical value false.'],
  ['ISBLANK', 1, 1, 'ISBLANK(value)', 'predicate', 'Test whether the scalar value is blank.'],
  ['ISNUMBER', 1, 1, 'ISNUMBER(value)', 'predicate', 'Test whether the value is a number.'],
  ['ISTEXT', 1, 1, 'ISTEXT(value)', 'predicate', 'Test whether the value is text.'],
  [
    'ISNONTEXT',
    1,
    1,
    'ISNONTEXT(value)',
    'predicate',
    'Test whether the value has a type other than text.',
  ],
  ['ISLOGICAL', 1, 1, 'ISLOGICAL(value)', 'predicate', 'Test whether the value is logical.'],
  [
    'ISERROR',
    1,
    1,
    'ISERROR(value)',
    'predicate',
    'Test whether the value is a spreadsheet error.',
  ],
  ['ISERR', 1, 1, 'ISERR(value)', 'predicate', 'Test for a spreadsheet error other than #N/A.'],
  ['ISNA', 1, 1, 'ISNA(value)', 'predicate', 'Test for #N/A.'],
  [
    'TYPE',
    1,
    1,
    'TYPE(value)',
    'predicate',
    'Identify the evaluated scalar as a number (1), text (2), logical value (4), or error (16).',
  ],
  [
    'ERROR.TYPE',
    1,
    1,
    'ERROR.TYPE(error_val)',
    'predicate',
    'Return the spreadsheet error code number, or #N/A for an unrecognized error or non-error value.',
  ],
  [
    'LEFT',
    1,
    2,
    'LEFT(text, [count])',
    'scalar',
    'Leading Unicode code points; count defaults to 1.',
  ],
  [
    'RIGHT',
    1,
    2,
    'RIGHT(text, [count])',
    'scalar',
    'Trailing Unicode code points; count defaults to 1.',
  ],
  [
    'MID',
    3,
    3,
    'MID(text, start, count)',
    'scalar',
    'Unicode code-point substring from a 1-based position.',
  ],
  ['LEN', 1, 1, 'LEN(text)', 'scalar', 'Count Unicode code points, not grapheme clusters.'],
  [
    'TRIM',
    1,
    1,
    'TRIM(text)',
    'scalar',
    'Remove leading/trailing ASCII spaces and collapse repeated ASCII spaces.',
  ],
  ['UPPER', 1, 1, 'UPPER(text)', 'scalar', 'Locale-independent Unicode uppercase.'],
  ['LOWER', 1, 1, 'LOWER(text)', 'scalar', 'Locale-independent Unicode lowercase.'],
  ['PROPER', 1, 1, 'PROPER(text)', 'scalar', 'Capitalize the start of each Unicode word.'],
  ['T', 1, 1, 'T(value)', 'scalar', 'Keep text and return empty text for other scalar values.'],
  [
    'N',
    1,
    1,
    'N(value)',
    'scalar',
    'Keep numbers, convert logical values to 1 or 0, and return 0 for text or blanks.',
  ],
  ['EXACT', 2, 2, 'EXACT(text1, text2)', 'scalar', 'Compare text with case and spacing preserved.'],
  [
    'NUMBERVALUE',
    1,
    3,
    'NUMBERVALUE(text, [decimal_separator], [group_separator])',
    'scalar',
    'Convert numeric text with explicit separators. Defaults to a decimal point and comma grouping.',
    { allowEmptyOptionalArguments: true },
  ],
  ['UNICODE', 1, 1, 'UNICODE(text)', 'scalar', 'Return the code point of the first character.'],
  ['UNICHAR', 1, 1, 'UNICHAR(number)', 'scalar', 'Return the Unicode character for a code point.'],
  ['CLEAN', 1, 1, 'CLEAN(text)', 'scalar', 'Remove ASCII control characters U+0000 to U+001F.'],
  [
    'SUBSTITUTE',
    3,
    4,
    'SUBSTITUTE(text, old_text, new_text, [instance_num])',
    'scalar',
    'Replace literal, case-sensitive matches, or a single 1-based occurrence.',
  ],
  [
    'REPLACE',
    4,
    4,
    'REPLACE(old_text, start_num, num_chars, new_text)',
    'scalar',
    'Replace text at a 1-based Unicode code-point position.',
  ],
  [
    'REPT',
    2,
    2,
    'REPT(text, number_times)',
    'scalar',
    'Repeat text a whole number of times within the text output limit.',
  ],
  [
    'FIND',
    2,
    3,
    'FIND(find_text, within_text, [start_num])',
    'scalar',
    'Find literal text with case sensitivity and return a 1-based Unicode position.',
  ],
  [
    'SEARCH',
    2,
    3,
    'SEARCH(find_text, within_text, [start_num])',
    'scalar',
    'Find text case-insensitively using optional wildcards and return a 1-based Unicode position.',
  ],
  [
    'TEXTBEFORE',
    2,
    6,
    'TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])',
    'delimiter',
    'Return text before the selected literal delimiter. A negative instance searches from the end.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'TEXTAFTER',
    2,
    6,
    'TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])',
    'delimiter',
    'Return text after the selected literal delimiter. A negative instance searches from the end.',
    { allowEmptyOptionalArguments: true },
  ],
  [
    'CONCAT',
    1,
    253,
    'CONCAT(text, ...)',
    'text',
    'Concatenate scalars/ranges in row-major order; 32767 UTF-16 code-unit output limit.',
  ],
  [
    'TEXTJOIN',
    3,
    254,
    'TEXTJOIN(delimiter, ignoreEmpty, text, ...)',
    'text',
    'Join scalar/range text with a scalar delimiter; at most 252 text arguments.',
  ],
  ['SUM', 1, 255, 'SUM(value, ...)', 'aggregate', 'Sum numeric values.'],
  ['PRODUCT', 1, 255, 'PRODUCT(number1, ...)', 'aggregate', 'Multiply numeric values.'],
  ['SUMSQ', 1, 255, 'SUMSQ(number1, ...)', 'aggregate', 'Sum the squares of numeric values.'],
  [
    'GCD',
    1,
    255,
    'GCD(number, ...)',
    'aggregate',
    'Find the greatest common divisor of nonnegative values truncated to integers.',
  ],
  [
    'LCM',
    1,
    255,
    'LCM(number, ...)',
    'aggregate',
    'Find the least common multiple of nonnegative values truncated to integers.',
  ],
  ['AVERAGE', 1, 255, 'AVERAGE(value, ...)', 'aggregate', 'Mean of numeric values.'],
  ['MIN', 1, 255, 'MIN(value, ...)', 'aggregate', 'Smallest numeric value, or zero.'],
  ['MAX', 1, 255, 'MAX(value, ...)', 'aggregate', 'Largest numeric value, or zero.'],
  [
    'COUNT',
    1,
    255,
    'COUNT(value, ...)',
    'aggregate',
    'Count numbers; direct logical and numeric text arguments also count.',
  ],
  [
    'COUNTA',
    1,
    255,
    'COUNTA(value, ...)',
    'aggregate',
    'Count nonblank values, including empty text and errors.',
  ],
  [
    'IF',
    2,
    3,
    'IF(test, whenTrue, [whenFalse])',
    'lazy',
    'Evaluate only the selected branch; omitted false branch returns false.',
  ],
  ['IFERROR', 2, 2, 'IFERROR(value, fallback)', 'lazy', 'Evaluate fallback only for an error.'],
  [
    'AND',
    1,
    255,
    'AND(value, ...)',
    'aggregate',
    'All logical values must be true; referenced text and blanks are ignored.',
  ],
  [
    'OR',
    1,
    255,
    'OR(value, ...)',
    'aggregate',
    'At least one logical value must be true; referenced text and blanks are ignored.',
  ],
  [
    'XOR',
    1,
    254,
    'XOR(value, ...)',
    'aggregate',
    'Return true for an odd number of true values; referenced text and blanks are ignored.',
  ],
  ['NOT', 1, 1, 'NOT(value)', 'scalar', 'Invert a logical value.'],
  [
    'ROUND',
    2,
    2,
    'ROUND(number, digits)',
    'scalar',
    'Round halfway away from zero; digits truncate toward zero.',
  ],
  ['ABS', 1, 1, 'ABS(number)', 'scalar', 'Absolute numeric value.'],
];

export const functionDefinitions: readonly FunctionDefinition[] = Object.freeze(
  definitionsInput.map(([name, minArgs, maxArgs, signature, evaluation, description, options]) =>
    Object.freeze({
      name,
      minArgs,
      maxArgs,
      signature,
      evaluation,
      description,
      ...(options?.repeatPair && { argumentStep: 2 as const }),
    }),
  ),
);
const definitions = new Map(functionDefinitions.map((definition) => [definition.name, definition]));
const functionOptions = new Map(
  definitionsInput.map(([name, , , , , , options]) => [name, options]),
);
export function emptyOptionalArgumentValue(name: string): number | null {
  return functionOptions.get(name)?.emptyOptionalArgumentDefault ?? null;
}
export function acceptsOmittedArgument(name: string, index: number): boolean {
  const definition = definitions.get(name);
  const options = functionOptions.get(name);
  return (
    !!definition &&
    options?.allowEmptyOptionalArguments === true &&
    index >= (options.emptyArgumentStart ?? definition.minArgs) &&
    index < definition.maxArgs
  );
}
export const supportedFunctions: readonly string[] = Object.freeze(
  functionDefinitions.map(({ name }) => name),
);
export function functionDefinition(name: string): FunctionDefinition | undefined {
  return definitions.get(name);
}

export function acceptsFunctionArity(definition: FunctionDefinition, count: number): boolean {
  const { minArgs, maxArgs, argumentStep } = definition;
  return (
    Number.isInteger(count) &&
    count >= minArgs &&
    count <= maxArgs &&
    (argumentStep === undefined || (count - minArgs) % argumentStep === 0)
  );
}

export function signatureParameter(definition: FunctionDefinition, argument: number) {
  if (argument >= definition.maxArgs) return undefined;
  const offset = definition.signature.indexOf('(') + 1;
  const spans = [...definition.signature.slice(offset, -1).matchAll(/[^,\s][^,]*/g)];
  if (spans.at(-1)?.[0] === '...') {
    spans.pop();
    const repeat =
      functionOptions.get(definition.name)?.repeatParameters ?? definition.argumentStep ?? 1;
    if (argument >= spans.length)
      argument = spans.length - repeat + ((argument - spans.length) % repeat);
  }
  const span = spans[argument];
  if (!span) return undefined;
  const start = offset + span.index;
  return { start, end: start + span[0].trimEnd().length };
}
