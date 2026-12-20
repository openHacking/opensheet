import type { CellValue } from './types.js';

function normalizeFormat(format: string) {
  return format.includes('\\') ? format.replace(/\\([-:/ ])/g, '$1') : format;
}

const datePattern = '(?:yyyy-mm-dd|m{1,2}/d{1,2}/(?:yyyy|yy))';
const dateOnly = new RegExp(`^${datePattern}$`, 'i');
const dateAndTime = new RegExp(`^(${datePattern}[ T])?(h{1,2}):mm(?::(ss))?$`, 'i');
const elapsedTime =
  /^(?:\[(h{1,2})\]:mm(?::(ss))?|\[(m{1,2})\]:ss|\[(s{1,2})\](?:\.(0{1,3}))?)(?:;@)?$/i;
const integerDigits = '0{1,12}|#,##0{1,3}|0{1,3}(?:,000){1,3}';
const fractionDigits = '(?=[0#]{1,12}(?![0#]))0*#*';
const scaleCommas = ',{0,3}';
const decimalTokens = String.raw`\$?(?:${integerDigits})(?:\.(?:${fractionDigits}))?${scaleCommas}%?`;
const decimalPattern = new RegExp(
  String.raw`^\$?(${integerDigits})(?:\.(${fractionDigits}))?(${scaleCommas})%?$`,
);
const quotedLiteral = String.raw`"([^"\\\r\n]*)"`;
const affixedDecimal = new RegExp(`^(?:${quotedLiteral})?(${decimalTokens})(?:${quotedLiteral})?$`);
const quotedZero = new RegExp(`^${quotedLiteral}$`);
const textPattern = new RegExp(`^(?:${quotedLiteral})?@(?:${quotedLiteral})?$`);
const conditionPrefix = /^\[(?:<=|>=|<>|=|<|>)/;
const numberCondition = /^\[(<=|>=|<>|=|<|>)\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\s*\]/i;
const exponentialPattern = /^(##)?0(?:\.(0{1,12}))?([Ee])([+-])(0{1,3})$/;
const fractionPattern = /^# (?:(\?{1,3})\/\1|\?\/([2-9]|[1-9][0-9]{1,2}))$/;
const numberFormatters = new Map<number, Intl.NumberFormat>();

function numberFormatter(
  decimals: number,
  grouping: boolean,
  percent = false,
  notation: 'standard' | 'scientific' | 'engineering' = 'standard',
  minimumDecimals = decimals,
  minimumIntegerDigits = 1,
): Intl.NumberFormat {
  const mode = notation === 'scientific' ? 4 : notation === 'engineering' ? 8 : 0;
  const key =
    ((decimals * 13 + minimumDecimals) * 12 + mode + Number(grouping) * 2 + Number(percent)) * 12 +
    minimumIntegerDigits -
    1;
  let formatter = numberFormatters.get(key);
  if (!formatter) {
    formatter = new Intl.NumberFormat('en-US', {
      style: percent ? 'percent' : 'decimal',
      notation,
      minimumIntegerDigits,
      minimumFractionDigits: minimumDecimals,
      maximumFractionDigits: decimals,
      useGrouping: grouping,
    });
    numberFormatters.set(key, formatter);
  }
  return formatter;
}

function formatExponential(value: number, match: RegExpExecArray): string {
  if (!Number.isFinite(value)) return String(value);
  const [, engineering, fraction, marker, exponentSign, exponentDigits] = match;
  const formatter = numberFormatter(
    fraction?.length ?? 0,
    false,
    false,
    engineering ? 'engineering' : 'scientific',
  );
  const [mantissa, exponent] = formatter.format(value === 0 ? 0 : value).split('E');
  const negative = exponent.startsWith('-');
  const sign = negative ? '-' : exponentSign === '+' ? '+' : '';
  const digits = (negative ? exponent.slice(1) : exponent).padStart(exponentDigits.length, '0');
  return `${mantissa}${marker}${sign}${digits}`;
}

function nearestFraction(value: number, limit: number): [number, number] {
  let previousNumerator = 0;
  let previousDenominator = 1;
  let numerator = 1;
  let denominator = 0;
  let remainder = value;

  // Keep consecutive continued-fraction convergents until the next would exceed the limit.
  for (;;) {
    const quotient = Math.floor(remainder);
    if (previousDenominator + quotient * denominator > limit) break;
    [previousNumerator, numerator] = [numerator, previousNumerator + quotient * numerator];
    [previousDenominator, denominator] = [
      denominator,
      previousDenominator + quotient * denominator,
    ];
    const fractionalPart = remainder - quotient;
    if (fractionalPart === 0) return [numerator, denominator];
    remainder = 1 / fractionalPart;
  }

  // The last admissible intermediate fraction is the only other nearest candidate.
  const steps = Math.floor((limit - previousDenominator) / denominator);
  const candidateNumerator = previousNumerator + steps * numerator;
  const candidateDenominator = previousDenominator + steps * denominator;
  return Math.abs(value - candidateNumerator / candidateDenominator) <
    Math.abs(value - numerator / denominator)
    ? [candidateNumerator, candidateDenominator]
    : [numerator, denominator];
}

function formatFraction(value: number, match: RegExpExecArray): string {
  if (!Number.isFinite(value)) return String(value);
  const [, placeholders, fixedDenominator] = match;
  const numeratorWidth = placeholders?.length ?? 1;
  const denominatorWidth = fixedDenominator?.length ?? numeratorWidth;
  const magnitude = Math.abs(value);
  let whole = Math.floor(magnitude);
  const fraction = magnitude - whole;
  const fixed = Number(fixedDenominator);
  const [numerator, denominator] = fixed
    ? [Math.round(fraction * fixed), fixed]
    : nearestFraction(fraction, 10 ** denominatorWidth - 1);
  const carried = numerator === denominator;
  if (carried) whole++;

  const figureSpace = '\u2007';
  const sign = value < 0 && (whole !== 0 || numerator !== 0) ? '-' : '';
  const isWhole = numerator === 0 || carried;
  const integer = whole || isWhole ? numberFormatter(0, false).format(whole) : '';
  if (isWhole) {
    return `${sign}${integer} ${figureSpace.repeat(numeratorWidth)} ${figureSpace.repeat(denominatorWidth)}`;
  }
  const numeratorText = String(numerator).padStart(numeratorWidth, figureSpace);
  const denominatorText = String(denominator).padEnd(denominatorWidth, figureSpace);
  return `${sign}${integer} ${numeratorText}/${denominatorText}`;
}

function calendarDate(day: number, format: string, system: '1900' | '1904'): string {
  if (day < 0) return '#####';
  let year: number, month: number, date: number;
  if (system === '1900' && day === 0) [year, month, date] = [1900, 1, 0];
  else if (system === '1900' && day === 60) [year, month, date] = [1900, 2, 29];
  else {
    const origin = system === '1904' ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
    const d = new Date(origin + (day - (system === '1900' && day > 60 ? 1 : 0)) * 86400000);
    if (Number.isNaN(d.getTime())) return String(day);
    [year, month, date] = [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()];
  }
  if (/^yyyy-mm-dd$/i.test(format))
    return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(date).padStart(2, '0')}`;
  const tokens = /^(m{1,2})\/(d{1,2})\/(yyyy|yy)$/i.exec(format)!;
  const mo = tokens[1].length === 2 ? String(month).padStart(2, '0') : String(month);
  const da = tokens[2].length === 2 ? String(date).padStart(2, '0') : String(date);
  const yr =
    tokens[3].length === 2 ? String(year % 100).padStart(2, '0') : String(year).padStart(4, '0');
  return `${mo}/${da}/${yr}`;
}

function decimalSection(format: string) {
  const match = affixedDecimal.exec(format);
  if (match) return { prefix: match[1] ?? '', pattern: match[2], suffix: match[3] ?? '' };
}

function splitFormatSections(format: string) {
  if (/[\r\n]/.test(format)) return;
  const parts: string[] = [];
  let start = 0;
  let quoted = false;
  for (let index = 0; index < format.length; index++) {
    if (format[index] === '"') quoted = !quoted;
    else if (format[index] === ';' && !quoted) {
      parts.push(format.slice(start, index));
      if (parts.length === 4) return;
      start = index + 1;
    }
  }
  if (quoted) return;
  parts.push(format.slice(start));
  return parts;
}

function decimalSections(format: string, first = format.indexOf(';')) {
  if (first < 0 && !format.includes('"')) return;
  const parts = splitFormatSections(format);
  if (!parts) return;
  const [positive, negative, zero, text] = parts;
  const positiveSection = decimalSection(positive);
  if (!positiveSection) return;
  if (negative === undefined) return { positive: positiveSection };
  const parentheses = negative.startsWith('(') && negative.endsWith(')');
  const negativeSection = decimalSection(
    parentheses ? negative.slice(1, -1) : negative.replace(/^(\$?)-/, '$1'),
  );
  if (!negativeSection) return;
  const zeroSection = zero === undefined ? positiveSection : decimalSection(zero);
  const zeroText = zero === undefined ? undefined : quotedZero.exec(zero)?.[1];
  if (!zeroSection && zeroText === undefined) return;
  const textSection = text === undefined ? undefined : textPattern.exec(text);
  if (text !== undefined && !textSection) return;
  return {
    positive: positiveSection,
    negative: negativeSection,
    parentheses,
    minus: negative.startsWith('-'),
    dollarMinus: negative.startsWith('$-'),
    zero: zeroSection,
    zeroText,
    textSection,
  };
}

const comparisons = {
  '<': (value: number, limit: number) => value < limit,
  '<=': (value: number, limit: number) => value <= limit,
  '=': (value: number, limit: number) => value === limit,
  '<>': (value: number, limit: number) => value !== limit,
  '>=': (value: number, limit: number) => value >= limit,
  '>': (value: number, limit: number) => value > limit,
};

function conditionalDecimalSections(format: string) {
  if (format.length > 200 || !conditionPrefix.test(format)) return;
  const parts = splitFormatSections(format);
  if (!parts) return;
  const text = textPattern.exec(parts[parts.length - 1]);
  if (text) parts.pop();
  if (parts.length > 3) return;

  let catchAll = false;
  const sections = [];
  for (const [index, part] of parts.entries()) {
    const condition = numberCondition.exec(part);
    if (catchAll || (condition && index > 1) || (!condition && index === 0)) return;
    catchAll = !condition;
    const threshold = condition ? Number(condition[2]) : 0;
    if (!Number.isFinite(threshold)) return;
    if (condition && threshold === 0 && /[1-9]/.test(condition[2].split(/e/i)[0])) return;
    const compare = condition ? comparisons[condition[1] as keyof typeof comparisons] : undefined;
    const body = part.slice(condition?.[0].length ?? 0);
    const literal = quotedZero.exec(body)?.[1];
    const parentheses = body.startsWith('(') && body.endsWith(')');
    const decimal = decimalSection(parentheses ? body.slice(1, -1) : body.replace(/^(\$?)-/, '$1'));
    if (!decimal && literal === undefined) return;
    sections.push({ compare, threshold, literal, decimal, parentheses, body });
  }
  return { sections, text };
}

function formatDecimal(value: number, format: string): string {
  const decimal = decimalPattern.exec(format);
  const fraction = decimal ? (decimal[2] ?? '') : (format.match(/\.([0#]{1,12})/)?.[1] ?? '');
  const minimumDecimals = decimal ? fraction.lastIndexOf('0') + 1 : fraction.length;
  const integer = decimal?.[1];
  const minimumIntegerDigits =
    !integer || integer === '0' || integer === '#,##0' ? 1 : integer.replace(/[^0]/g, '').length;
  const scale = decimal?.[3].length ?? 0;
  const percent = format.includes('%');
  const percentValue = percent && !scale ? value * 100 : value;
  const usePercentStyle = percent && (scale > 0 || !Number.isFinite(percentValue));
  const formatter = numberFormatter(
    fraction.length,
    integer?.includes(',') ?? format.includes(','),
    usePercentStyle,
    'standard',
    minimumDecimals,
    minimumIntegerDigits,
  );
  let text: string;
  if (scale && Number.isFinite(value)) {
    // Shift the shortest decimal representation so division cannot round it before Intl does.
    const [mantissa, exponent = '0'] = String(value).split('e');
    const decimalValue = `${Object.is(value, -0) ? '-0' : mantissa}e${Number(exponent) - scale * 3}`;
    // ECMA-402 accepts exact decimal strings. The ES2022 TypeScript declaration predates this.
    text = (formatter.format as (input: number | string) => string)(decimalValue);
  } else {
    text = formatter.format(usePercentStyle ? value : percentValue);
  }
  if (percent && !usePercentStyle) text += '%';
  if (format.includes('$')) text = text.startsWith('-') ? '-$' + text.slice(1) : '$' + text;
  return text;
}

function formatDecimalSection(
  value: number,
  section: NonNullable<ReturnType<typeof decimalSection>>,
) {
  return section.prefix + formatDecimal(value, section.pattern) + section.suffix;
}

function formatElapsedTime(value: number, match: RegExpExecArray): string {
  const [, hours, hourSeconds, minutes, seconds, fraction] = match;
  const precision = fraction?.length ?? 0;
  const scale = 10 ** precision;
  const minutePrecision = hours && !hourSeconds;
  const units = Math.round(Math.abs(value) * (minutePrecision ? 1440 : 86400 * scale));
  if (!Number.isSafeInteger(units)) return String(value);
  const sign = value < 0 && units !== 0 ? '-' : '';
  const part = (number: number, width = 2) => String(number).padStart(width, '0');

  if (hours) {
    const unitsPerHour = minutePrecision ? 60 : 3600;
    const remainder = units % unitsPerHour;
    const hour = part(Math.floor(units / unitsPerHour), hours.length);
    if (minutePrecision) return `${sign}${hour}:${part(remainder)}`;
    return `${sign}${hour}:${part(Math.floor(remainder / 60))}:${part(remainder % 60)}`;
  }
  if (minutes) {
    return `${sign}${part(Math.floor(units / 60), minutes.length)}:${part(units % 60)}`;
  }
  const wholeSeconds = part(Math.floor(units / scale), seconds.length);
  return precision
    ? `${sign}${wholeSeconds}.${part(units % scale, precision)}`
    : sign + wholeSeconds;
}

/** Conservative display profile; other codes are retained but may render approximately. */
export function isSupportedNumberFormat(format: string): boolean {
  if (conditionPrefix.test(format)) return Boolean(conditionalDecimalSections(format));
  const code = normalizeFormat(format);
  return (
    /^general$/i.test(code) ||
    code === '@' ||
    decimalPattern.test(code) ||
    exponentialPattern.test(format) ||
    fractionPattern.test(format) ||
    !!decimalSections(format) ||
    dateOnly.test(code) ||
    dateAndTime.test(code) ||
    elapsedTime.test(code)
  );
}

export function formatValue(
  value: CellValue,
  format?: string,
  dateSystem: '1900' | '1904' = '1900',
): string {
  if (value === null) return '';
  if (typeof value === 'object') return value.error;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (!format || format === '@' || /^general$/i.test(format)) return String(value);
  if (conditionPrefix.test(format)) {
    const plan = conditionalDecimalSections(format);
    if (typeof value === 'string')
      return plan?.text ? (plan.text[1] ?? '') + value + (plan.text[2] ?? '') : value;
    const section = plan?.sections.find(
      ({ compare, threshold }) => !compare || compare(value, threshold),
    );
    if (!section) return String(value);
    if (!section.decimal) return section.literal ?? String(value);
    const amount = formatDecimalSection(Math.abs(value), section.decimal);
    if (section.parentheses) return `(${amount})`;
    if (section.body.startsWith('$-')) return '$-' + amount.slice(1);
    if (section.body.startsWith('-')) return '-' + amount;
    return amount;
  }
  if (typeof value === 'string') {
    const section = format.includes('@') ? decimalSections(format)?.textSection : undefined;
    return section ? (section[1] ?? '') + value + (section[2] ?? '') : value;
  }
  const exponential = exponentialPattern.exec(format);
  if (exponential) return formatExponential(value, exponential);
  const fraction = fractionPattern.exec(format);
  if (fraction) return formatFraction(value, fraction);
  const separator = format.indexOf(';');
  const sections = decimalSections(format, separator);
  if (sections) {
    if (!sections.negative) {
      const sign = value < 0 || Object.is(value, -0) ? '-' : '';
      return sign + formatDecimalSection(Math.abs(value), sections.positive);
    }
    if (value === 0) return sections.zeroText ?? formatDecimalSection(0, sections.zero!);
    if (value > 0) return formatDecimalSection(value, sections.positive);
    const magnitude = formatDecimalSection(-value, sections.negative);
    if (sections.parentheses) return `(${magnitude})`;
    if (sections.dollarMinus) return '$-' + magnitude.slice(1);
    if (sections.minus) return '-' + magnitude;
    return magnitude;
  }
  if (separator >= 0) {
    const first = format.slice(0, separator);
    if (decimalPattern.test(first)) return formatDecimal(value, first);
  }
  format = normalizeFormat(format);
  const elapsed = elapsedTime.exec(format);
  if (elapsed) return formatElapsedTime(value, elapsed);
  const dateTime = dateAndTime.exec(format);
  if (dateTime) {
    if (value < 0) return '#####';
    const seconds = dateTime[3] !== undefined;
    const unitsPerDay = seconds ? 86400 : 1440;
    const rounded = Math.round(value * unitsPerDay);
    if (!Number.isSafeInteger(rounded)) return String(value);
    const day = Math.floor(rounded / unitsPerDay);
    const remainder = rounded % unitsPerDay;
    const hours = Math.floor(remainder / (seconds ? 3600 : 60));
    const minutes = Math.floor((remainder % (seconds ? 3600 : 60)) / (seconds ? 60 : 1));
    const hourText = dateTime[2].length === 2 ? String(hours).padStart(2, '0') : String(hours);
    const time = `${hourText}:${String(minutes).padStart(2, '0')}${seconds ? `:${String(remainder % 60).padStart(2, '0')}` : ''}`;
    return dateTime[1]
      ? `${calendarDate(day, dateTime[1].slice(0, -1), dateSystem)}${dateTime[1].slice(-1)}${time}`
      : time;
  }
  if (dateOnly.test(format)) return calendarDate(Math.floor(value), format, dateSystem);
  if (/[yd]/i.test(format)) {
    if (dateSystem === '1900' && Math.floor(value) === 60) return '1900-02-29';
    const origin = dateSystem === '1904' ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
    const day = value - (dateSystem === '1900' && value >= 60 ? 1 : 0);
    const date = new Date(origin + day * 86400000);
    return Number.isNaN(date.getTime()) ? String(value) : date.toISOString().slice(0, 10);
  }
  return formatDecimal(value, format);
}
