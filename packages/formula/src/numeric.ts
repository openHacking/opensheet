import { fail } from './errors.js';

function decimal(value: number) {
  const [mantissa, exponent = '0'] = value.toString().split('e');
  return {
    coefficient: BigInt(mantissa.replace('.', '')),
    exponent: Number(exponent) - (mantissa.split('.')[1]?.length ?? 0),
  };
}

function nearestCoefficient(coefficient: bigint, discardedDigits: number): bigint {
  const divisor = 10n ** BigInt(discardedDigits);
  const quotient = coefficient / divisor;
  return (coefficient % divisor) * 2n >= divisor ? quotient + 1n : quotient;
}

/** Round the shortest round-trippable decimal to nearest, with ties away from zero. */
export function nearestRound(value: number, digits: number): number {
  if (!value || digits >= 324) return value || 0;
  if (digits < -308) return 0;
  const { coefficient, exponent } = decimal(Math.abs(value));
  const shift = exponent + digits;
  if (shift >= 0) return value;
  const rounded = nearestCoefficient(coefficient, -shift);
  const result = Math.sign(value) * Number(`${rounded}e${-digits}`);
  return Number.isFinite(result) ? result || 0 : fail('#NUM!');
}

/** Render the rounded digits directly so binary conversion cannot undo a decimal carry. */
export function fixedDecimalParts(value: number, places: number) {
  const digits = Math.trunc(places);
  if (digits > 127) fail();
  const decimals = Math.max(0, digits);
  const decimalValue = decimal(Math.abs(value));
  const exponent = Math.max(decimalValue.exponent, -digits);
  const coefficient =
    digits < -308
      ? 0n
      : nearestCoefficient(decimalValue.coefficient, exponent - decimalValue.exponent);
  if (coefficient === 0n) return { integer: '0', fraction: '0'.repeat(decimals), negative: false };
  const padded = (coefficient.toString() + '0'.repeat(exponent + decimals)).padStart(
    decimals + 1,
    '0',
  );
  const point = padded.length - decimals;
  return {
    integer: padded.slice(0, point),
    fraction: padded.slice(point),
    negative: value < 0,
  };
}

/** Quantize the shortest round-trippable decimal, avoiding binary scale artifacts. */
export function directedRound(value: number, places: number, away: boolean): number {
  const digits = Math.trunc(places);
  if (!value || digits >= 324) return value || 0;
  if (digits < -308) return away ? fail('#NUM!') : 0;
  const { coefficient, exponent } = decimal(Math.abs(value));
  const shift = exponent + digits;
  if (shift >= 0) return value;
  const divisor = 10n ** BigInt(-shift);
  let quotient = coefficient / divisor;
  if (away && coefficient % divisor !== 0n) quotient++;
  const result = Math.sign(value) * Number(`${quotient}e${-digits}`);
  return Number.isFinite(result) ? result || 0 : fail('#NUM!');
}

function commonDecimals(value: number, divisor: number) {
  const a = decimal(value),
    b = decimal(divisor);
  const exponent = Math.min(a.exponent, b.exponent);
  const numerator = a.coefficient * 10n ** BigInt(a.exponent - exponent);
  const denominator = b.coefficient * 10n ** BigInt(b.exponent - exponent);
  return { numerator, denominator, exponent };
}

/** Round to a multiple in decimal space without forming a binary64 quotient. */
export function roundMultiple(value: number, significance: number, ceiling: boolean, mode: number) {
  if (!value || !significance) return 0;
  const { numerator, denominator, exponent } = commonDecimals(
    Math.abs(value),
    Math.abs(significance),
  );
  // Nonzero mode reverses the direction for negative inputs only.
  const away = value < 0 ? ceiling === (mode !== 0) : ceiling;
  let quotient = numerator / denominator;
  if (away && numerator % denominator !== 0n) quotient++;
  const result = Math.sign(value) * Number(`${quotient * denominator}e${exponent}`);
  return Number.isFinite(result) ? result || 0 : fail('#NUM!');
}

export function nearestMultiple(value: number, significance: number): number {
  if (!value || !significance) return 0;
  if (Math.sign(value) !== Math.sign(significance)) fail('#NUM!');
  const { numerator, denominator, exponent } = commonDecimals(
    Math.abs(value),
    Math.abs(significance),
  );
  let quotient = numerator / denominator;
  if ((numerator % denominator) * 2n >= denominator) quotient++;
  const result = Math.sign(value) * Number(`${quotient * denominator}e${exponent}`);
  return Number.isFinite(result) ? result || 0 : fail('#NUM!');
}

export function roundToParity(value: number, odd: boolean): number {
  const integer = Math.ceil(Math.abs(value));
  // Beyond the safe integer range, binary64 cannot represent an odd integer.
  if (odd && integer > Number.MAX_SAFE_INTEGER) fail('#NUM!');
  const rounded = integer + Number((integer % 2 === 1) !== odd);
  return value < 0 ? -rounded : rounded;
}

/** Discard the remainder before conversion back to binary64. */
export function integerQuotient(value: number, divisor: number): number {
  if (!divisor) return fail('#DIV/0!');
  const { numerator, denominator } = commonDecimals(value, divisor);
  const result = Number(numerator / denominator);
  return Number.isFinite(result) ? result : fail('#NUM!');
}

const binary64IntegerLimit = 1n << 1024n;

export function factorial(value: number, step: 1n | 2n): number {
  if (value < 0) fail('#NUM!');
  let product = 1n;
  for (let factor = BigInt(Math.trunc(value)); factor > 1n; factor -= step) {
    product *= factor;
    if (product >= binary64IntegerLimit) fail('#NUM!');
  }
  const result = Number(product);
  return Number.isFinite(result) ? result : fail('#NUM!');
}

export function combinations(items: number, chosen: number, repeated: boolean): number {
  if (items < 0 || chosen < 0) fail('#NUM!');
  let total = BigInt(Math.trunc(items));
  const count = BigInt(Math.trunc(chosen));
  if (count === 0n) return 1;
  if (repeated) total += count - 1n;
  if (count > total) fail('#NUM!');
  const complement = total - count;
  const smaller = count < complement ? count : complement;
  // Each step is an exact binomial coefficient. With the smaller side, each
  // factor is at least two, so 1024 steps would exceed binary64.
  if (smaller >= 1024n) fail('#NUM!');
  let ways = 1n;
  for (let index = 1n; index <= smaller; index++) {
    ways = (ways * (total - smaller + index)) / index;
    if (ways >= binary64IntegerLimit) fail('#NUM!');
  }
  const result = Number(ways);
  return Number.isFinite(result) ? result : fail('#NUM!');
}

export function modulo(value: number, divisor: number): number {
  if (!divisor) return fail('#DIV/0!');
  const { numerator, denominator, exponent } = commonDecimals(value, divisor);
  let remainder = numerator % denominator;
  if (remainder !== 0n && remainder < 0n !== denominator < 0n) remainder += denominator;
  return Number(`${remainder}e${exponent}`) || 0;
}
