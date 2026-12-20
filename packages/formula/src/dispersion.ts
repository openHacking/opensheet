import type { FormulaValue } from './types.js';

export function dispersionFor(name: string) {
  switch (name) {
    case 'VAR.P':
    case 'VARP':
      return new Dispersion(false, false);
    case 'VAR.S':
    case 'VAR':
      return new Dispersion(true, false);
    case 'STDEV.P':
    case 'STDEVP':
      return new Dispersion(false, true);
    case 'STDEV.S':
    case 'STDEV':
      return new Dispersion(true, true);
  }
}

class Dispersion {
  private scale = Number.MIN_VALUE;
  private origin = 0;
  private meanOffset = 0;
  private squares = 0;
  private count = 0;

  constructor(
    private readonly sample: boolean,
    private readonly deviation: boolean,
  ) {}

  add(value: number) {
    const magnitude = Math.abs(value);
    if (magnitude >= 2 * this.scale) {
      // Keep all moments in units of a common power of two to avoid overflow.
      const scale = 2 ** Math.min(1023, Math.floor(Math.log2(magnitude)));
      const ratio = this.scale / scale;
      this.meanOffset *= ratio;
      this.squares *= ratio * ratio;
      this.scale = scale;
    }
    if (!this.count) this.origin = value;
    // Center on the first value before updating the running mean. This retains
    // small differences when all observations have a large common offset.
    const delta = value / this.scale - this.origin / this.scale - this.meanOffset;
    const previousCount = this.count++;
    this.meanOffset += delta / this.count;
    this.squares += delta * delta * (previousCount / this.count);
  }

  result(): FormulaValue {
    const divisor = this.count - Number(this.sample);
    if (divisor < 1) return { error: '#DIV/0!' };
    const normalized = this.squares / divisor;
    // Take the root at the working scale: the variance may overflow or
    // underflow even when the standard deviation fits in a binary64 number.
    const result = this.deviation
      ? Math.sqrt(normalized) * this.scale
      : normalized * this.scale * this.scale;
    return Number.isFinite(result) ? result || 0 : { error: '#NUM!' };
  }
}
