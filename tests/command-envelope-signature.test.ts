import { expect, it } from 'vitest';
import { commandEnvelopeSignature } from '../packages/core/src/commands/envelope-signature.js';
import type { CommandEnvelope } from '@opensheetjs/core';

const signature = (value: unknown) =>
  commandEnvelopeSignature({
    protocolVersion: 1,
    commandId: 'signature-probe',
    workbookId: 'workbook',
    baseRevision: 0,
    type: 'core.cells.set',
    payload: { sheetId: 'sheet', cells: [{ row: 0, column: 0, input: { type: 'number', value } }] },
  } satisfies CommandEnvelope);

it('gives distinct signatures to signed zero, non-finite numbers, null and marker strings', () => {
  const inputs = [
    -0,
    0,
    NaN,
    Infinity,
    -Infinity,
    null,
    '\0-0',
    '\0NaN',
    '\0Infinity',
    '\0-Infinity',
  ];
  const signatures = inputs.map(signature);
  expect(new Set(signatures).size).toBe(inputs.length);
  expect(structuredClone(inputs).map(signature)).toEqual(signatures);
});
