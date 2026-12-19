import { z } from 'zod';
import { isSafeLinkTarget } from './links.js';
import { filterSchema } from './filter-schema.js';
import { rectSchema } from './rect-schema.js';
import { printSettingsSchema } from './print-settings-schema.js';
export { rectSchema } from './rect-schema.js';
export const LIMITS = {
  rows: 100000,
  columns: 1000,
  sheets: 20,
  rangeCells: 200000,
  text: 32768,
};
export const MAX_SHEET_MERGES = 10_000;
const id = z
  .string()
  .min(1)
  .max(100)
  .regex(/^[\w-]+$/)
  .refine((value) => !['__proto__', 'constructor', 'prototype'].includes(value));
export const scalarSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('blank') }),
  z.object({ type: z.literal('string'), value: z.string().max(LIMITS.text) }),
  z.object({ type: z.literal('number'), value: z.number().finite() }),
  z.object({ type: z.literal('boolean'), value: z.boolean() }),
  z.object({ type: z.literal('error'), code: z.string().max(50) }),
]);
export const inputSchema = z.union([
  scalarSchema,
  z.object({ type: z.literal('formula'), expression: z.string().min(1).max(LIMITS.text) }),
]);
export const styleSchema = z.object({
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  strike: z.boolean().optional(),
  color: z
    .string()
    .regex(/^#[\da-fA-F]{6}$/)
    .optional(),
  background: z
    .string()
    .regex(/^#[\da-fA-F]{6}$/)
    .optional(),
  fontSize: z.number().min(8).max(72).optional(),
  align: z.enum(['left', 'center', 'right']).optional(),
  verticalAlign: z.enum(['top', 'middle', 'bottom']).optional(),
  wrap: z.boolean().optional(),
  border: z.boolean().optional(),
  borderColor: z
    .string()
    .length(7)
    .regex(/^#[\da-fA-F]{6}$/)
    .optional(),
  numberFormat: z.string().max(200).optional(),
});
export const linkSchema = z
  .object({
    target: z
      .string()
      .min(1)
      .max(4096)
      .refine(isSafeLinkTarget, 'Use an absolute HTTP, HTTPS or mailto URL without whitespace'),
    tooltip: z.string().max(1000).optional(),
  })
  .strict();
export type CellLink = z.infer<typeof linkSchema>;
export const cellSchema = z.object({
  rowId: z.number().int().min(0).max(0xffffffff),
  columnId: z.number().int().min(0).max(0xffffffff),
  input: inputSchema,
  styleId: id.optional(),
  numberFormat: z.string().max(200).optional(),
  link: linkSchema.optional(),
  note: z.string().max(LIMITS.text).optional(),
  cached: scalarSchema.optional(),
});
export const sheetSchema = z.object({
  id,
  name: z
    .string()
    .min(1)
    .max(31)
    .regex(/^[^\\/?*\[\]:]+$/),
  rowOrder: z.array(z.number().int().min(0).max(0xffffffff)).min(1).max(LIMITS.rows),
  columnOrder: z.array(z.number().int().min(0).max(0xffffffff)).min(1).max(LIMITS.columns),
  nextRowId: z.number().int().min(1).max(0x100000000),
  nextColumnId: z.number().int().min(1).max(0x100000000),
  cells: z.record(z.string(), cellSchema),
  rows: z.record(
    z.string(),
    z.object({ size: z.number().min(0).max(2000).optional(), hidden: z.boolean().optional() }),
  ),
  columns: z.record(
    z.string(),
    z.object({ size: z.number().min(0).max(2000).optional(), hidden: z.boolean().optional() }),
  ),
  merges: z.array(rectSchema).max(MAX_SHEET_MERGES),
  freeze: z.object({ rows: z.number().int().min(0), columns: z.number().int().min(0) }),
  filter: filterSchema,
  printSettings: printSettingsSchema.optional(),
  showGridLines: z.boolean().optional(),
  showFormulas: z.boolean().optional(),
  showZeros: z.boolean().optional(),
  showRowColHeaders: z.boolean().optional(),
  zoomScale: z.number().int().min(50).max(200).optional(),
  tabColor: z
    .string()
    .length(7)
    .regex(/^#[\da-fA-F]{6}$/)
    .optional(),
  hidden: z.boolean(),
  veryHidden: z.literal(true).optional(),
});
export const snapshotSchema = z.object({
  schemaVersion: z.literal(3),
  workbookId: id,
  revision: z.number().int().nonnegative().max(Number.MAX_SAFE_INTEGER),
  dateSystem: z.enum(['1900', '1904']),
  sheetOrder: z.array(id).min(1).max(LIMITS.sheets),
  sheets: z.array(sheetSchema).min(1).max(LIMITS.sheets),
  styles: z.record(id, styleSchema),
  extensions: z.record(z.string(), z.json()),
});
export type Scalar = z.infer<typeof scalarSchema>;
export type CellInput = z.infer<typeof inputSchema>;
export type CellStyle = z.infer<typeof styleSchema>;
export type CellRecord = z.infer<typeof cellSchema>;
export type SheetSnapshot = z.infer<typeof sheetSchema>;
export type WorkbookSnapshot = z.infer<typeof snapshotSchema>;
export type Rect = z.infer<typeof rectSchema>;
export type Primitive = string | number | boolean | null;
export type CellValue = Primitive | { error: string };
export type Selection = Rect & { sheetId: string };
export type Command = { type: string; payload: Record<string, unknown> };
export type CommandEnvelope = Command & {
  protocolVersion: 1;
  commandId: string;
  workbookId: string;
  baseRevision: number;
};
export type Commit = {
  commandId: string;
  previousRevision: number;
  revision: number;
  source: string;
  commands: Command[];
  changedRanges: Selection[];
};
export type ValidationWarningDetails = {
  revision: number;
  warnings: number;
  details: Array<{
    sheetId: string;
    row: number;
    column: number;
    ruleId: string;
  }>;
  truncated: boolean;
  approval?: string;
};
export class OpenSheetError extends Error {
  constructor(
    public code: string,
    message: string,
    public details?: unknown,
  ) {
    super(message);
    this.name = 'OpenSheetError';
  }
}
export function assert(condition: unknown, code: string, message: string): asserts condition {
  if (!condition) throw new OpenSheetError(code, message);
}
export const key = (rowId: number, columnId: number) => `${rowId}:${columnId}`;
export const uid = (prefix = 'id') =>
  `${prefix}_${globalThis.crypto.randomUUID().replaceAll('-', '')}`;
export function toInput(v: Primitive): Scalar {
  if (v === null) return { type: 'blank' };
  if (typeof v === 'string') return { type: 'string', value: v };
  if (typeof v === 'number') {
    assert(Number.isFinite(v), 'INVALID_ARGUMENT', 'Numbers must be finite');
    return { type: 'number', value: v };
  }
  assert(typeof v === 'boolean', 'INVALID_ARGUMENT', 'Expected a scalar value');
  return { type: 'boolean', value: v };
}
export function scalarValue(input: Scalar): CellValue {
  return input.type === 'blank'
    ? null
    : input.type === 'error'
      ? { error: input.code }
      : input.value;
}
