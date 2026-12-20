import { truth } from './coercion.js';
import { dispersionFor } from './dispersion.js';
import { FormulaError } from './errors.js';
import { functionDefinition } from './functions.js';
import type { FormulaValue } from './types.js';

function directNumber(value: string | boolean): number | undefined {
  if (typeof value === 'boolean') return Number(value);
  const text = value.trim();
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return undefined;
  const parsed = Number(text);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function greatestCommonDivisor(a: number, b: number): number {
  while (b !== 0) {
    const remainder = a % b;
    a = b;
    b = remainder;
  }
  return a;
}

/** Constant-space accumulator shared by pure and Worker-backed calculation. */
export class Aggregate {
  private sum = 0;
  private product = 1;
  private productExponent = 0;
  private integerResult?: number;
  private count = 0;
  private present = 0;
  private min = Infinity;
  private max = -Infinity;
  private logicalCount = 0;
  private trueCount = 0;
  private error?: { error: string };
  private controlError?: { error: string };
  private readonly dispersion;
  constructor(private readonly name: string) {
    if (functionDefinition(name)?.evaluation !== 'aggregate') throw new FormulaError('#NAME?');
    this.dispersion = dispersionFor(name);
  }
  add(value: FormulaValue, referenced: boolean) {
    if (value !== null) this.present++;
    if (value && typeof value === 'object') this.error ??= value;
    if (value && typeof value === 'object' && ['#LIMIT!', '#CYCLE!'].includes(value.error))
      this.controlError ??= value;
    if (typeof value === 'number') {
      this.addNumber(value);
    } else if (!referenced && (typeof value === 'string' || typeof value === 'boolean'))
      this.addDirect(value);
    if (this.name === 'AND' || this.name === 'OR' || this.name === 'XOR') {
      if (referenced && (value === null || typeof value === 'string')) return;
      try {
        const logical = truth(value);
        this.logicalCount++;
        if (logical) this.trueCount++;
      } catch (error) {
        if (!(error instanceof FormulaError)) throw error;
        this.error ??= { error: error.code };
      }
    }
  }
  private addNumber(value: number) {
    if (this.dispersion) {
      this.dispersion.add(value);
      return;
    }
    this.count++;
    if (this.name === 'PRODUCT') {
      if (value === 0 || this.product === 0) {
        this.product = 0;
        return;
      }
      // Keep a signed significand and a separate binary exponent so a later factor
      // can bring an intermediate result back into the representable range.
      const exponent = Math.min(1023, Math.floor(Math.log2(Math.abs(value))));
      this.product *= value / 2 ** exponent;
      this.productExponent += exponent;
      const magnitude = Math.abs(this.product);
      if (magnitude >= 2) {
        this.product /= 2;
        this.productExponent++;
      } else if (magnitude < 1) {
        this.product *= 2;
        this.productExponent--;
      }
    } else if (this.name === 'SUMSQ') {
      this.sum += value * value;
    } else if (this.name === 'GCD' || this.name === 'LCM') {
      this.addInteger(value);
    } else {
      this.sum += value;
      this.min = Math.min(this.min, value);
      this.max = Math.max(this.max, value);
    }
  }

  private addInteger(value: number) {
    const integer = Math.trunc(value);
    if (value < 0 || !Number.isSafeInteger(integer)) {
      this.error ??= { error: '#NUM!' };
      return;
    }
    if (this.name === 'GCD') {
      this.integerResult = greatestCommonDivisor(this.integerResult ?? 0, integer);
    } else {
      const multiple = this.integerResult ?? 1;
      // A later zero resets an overflowing multiple. Still validate each input above.
      if (integer === 0 || multiple === 0) this.integerResult = 0;
      else if (Number.isFinite(multiple)) {
        const next = (multiple / greatestCommonDivisor(multiple, integer)) * integer;
        this.integerResult = Number.isSafeInteger(next) ? next : Infinity;
      }
    }
  }

  private addDirect(value: string | boolean) {
    if (
      this.name === 'SUM' ||
      this.name === 'MIN' ||
      this.name === 'MAX' ||
      this.name === 'PRODUCT' ||
      this.name === 'SUMSQ' ||
      this.name === 'GCD' ||
      this.name === 'LCM' ||
      this.dispersion
    ) {
      const numeric = directNumber(value);
      if (numeric === undefined) this.error ??= { error: '#VALUE!' };
      else this.addNumber(numeric);
    } else if (
      this.name === 'AVERAGE' &&
      typeof value === 'string' &&
      directNumber(value) === undefined
    )
      this.error ??= { error: '#VALUE!' };
    else if (this.name === 'COUNT' && directNumber(value) !== undefined) this.count++;
  }
  result(): FormulaValue {
    if (this.controlError) return this.controlError;
    if (this.name === 'COUNT') return this.count;
    if (this.name === 'COUNTA') return this.present;
    if (this.error) return this.error;
    if (this.dispersion) return this.dispersion.result();
    if (this.name === 'AND' || this.name === 'OR' || this.name === 'XOR') {
      if (!this.logicalCount) return { error: '#VALUE!' };
      if (this.name === 'AND') return this.trueCount === this.logicalCount;
      if (this.name === 'OR') return this.trueCount > 0;
      return this.trueCount % 2 === 1;
    }
    if (this.name === 'MIN') return this.count ? this.min : 0;
    if (this.name === 'MAX') return this.count ? this.max : 0;
    if (this.name === 'PRODUCT') {
      if (!this.count || this.product === 0 || this.productExponent < -1075) return 0;
      if (this.productExponent > 1023) return { error: '#NUM!' };
      // Preserve the final rounding at half the smallest subnormal value.
      const value =
        this.productExponent === -1075
          ? (this.product / 2) * Number.MIN_VALUE
          : this.product * 2 ** this.productExponent;
      return Number.isFinite(value) ? value || 0 : { error: '#NUM!' };
    }
    if (this.name === 'GCD' || this.name === 'LCM')
      return this.integerResult === Infinity ? { error: '#NUM!' } : (this.integerResult ?? 0);
    if (this.name === 'AVERAGE' && !this.count) return { error: '#DIV/0!' };
    const result = this.name === 'AVERAGE' ? this.sum / this.count : this.sum;
    return Number.isFinite(result) ? result : { error: '#NUM!' };
  }
}
