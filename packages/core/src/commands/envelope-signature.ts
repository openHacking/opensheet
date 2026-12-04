import type { CommandEnvelope } from '../types.js';

// JSON normally conflates -0 with 0 and non-finite numbers with null.
// Escape matching user strings so they cannot alias the numeric markers.
export function commandEnvelopeSignature(envelope: CommandEnvelope): string {
  const marker = '\0';
  return JSON.stringify(envelope, (_key, value: unknown) => {
    if (typeof value === 'number') {
      if (Object.is(value, -0)) return marker + '-0';
      if (!Number.isFinite(value)) return marker + String(value);
    }
    if (typeof value === 'string' && value.startsWith(marker)) return marker + value;
    return value;
  });
}
