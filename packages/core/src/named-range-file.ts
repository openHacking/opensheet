import { z } from 'zod';
import { isFormulaName, parseFormula, parseNamedFormula } from '@opensheetjs/formula';
import { decodeFileMetadata, type FileBlock, type WorkbookFile } from './file-codec.js';
import type { ConditionalRule } from './conditional-format.js';
import {
  MAX_NAMED_RANGES,
  NAMED_RANGE_ID_PATTERN,
  validateNamedRanges,
  type NamedRange,
} from './named-range-model.js';
import { assert, rectSchema, type WorkbookSnapshot } from './types.js';
import { verificationYield } from './verification-yield.js';
import {
  conditionalWorkbookFileSchema,
  decodeNativeRuleMetadata,
  stageConditionalFile,
  stageConditionalUpgrade,
  stageValidationUpgrade,
  withNativeRuleMetadata,
  type RuleWorkbookFile,
} from './validation-file-migration.js';

export const namedRangeIdSchema = z.string().min(1).max(100).regex(NAMED_RANGE_ID_PATTERN);
export const namedRangeNameSchema = z
  .string()
  .min(1)
  .max(255)
  .regex(/^[A-Za-z_][A-Za-z_0-9.]*$/)
  .refine(isFormulaName);
export const namedRangesSchema = z
  .array(
    z
      .object({
        id: namedRangeIdSchema,
        name: namedRangeNameSchema,
        scopeSheetId: namedRangeIdSchema.nullable(),
        target: z
          .object({ sheetId: namedRangeIdSchema, range: rectSchema.strict() })
          .strict()
          .nullable(),
      })
      .strict(),
  )
  .max(MAX_NAMED_RANGES);

/** Preview format for an explicit, mandatory named-range collection. */
export const namedRangeWorkbookFileSchema = conditionalWorkbookFileSchema.extend({
  schemaVersion: z.literal(6),
  namedRanges: namedRangesSchema,
});
export type NamedRangeWorkbookFile = z.infer<typeof namedRangeWorkbookFileSchema>;
export type NativeWorkbookFile = RuleWorkbookFile | NamedRangeWorkbookFile;
export type ReadableWorkbookFile = NativeWorkbookFile;

export function withNativeMetadata(
  file: WorkbookFile,
  validation: Parameters<typeof withNativeRuleMetadata>[1],
  conditionalFormats: Parameters<typeof withNativeRuleMetadata>[2],
  namedRanges?: NamedRange[],
): NativeWorkbookFile {
  if (!namedRanges) return withNativeRuleMetadata(file, validation, conditionalFormats);
  return {
    ...withNativeRuleMetadata(file, validation, conditionalFormats ?? {}),
    schemaVersion: 6,
    namedRanges,
  };
}

type StagePage = (sheetIndex: number, block: FileBlock, signal?: AbortSignal) => Promise<void>;

function version(input: unknown) {
  return input && typeof input === 'object' && Object.hasOwn(input, 'schemaVersion')
    ? (input as { schemaVersion: unknown }).schemaVersion
    : undefined;
}

function split(input: unknown) {
  assert(
    input && typeof input === 'object' && !Array.isArray(input),
    'INVALID_ARGUMENT',
    'Invalid named-range workbook',
  );
  assert(version(input) === 6, 'UNSUPPORTED_VERSION', 'Named-range workbook schema 6 required');
  assert(Object.hasOwn(input, 'namedRanges'), 'INVALID_ARGUMENT', 'Missing named ranges');
  const { namedRanges, ...file } = input as Record<string, unknown>;
  return { legacy: { ...file, schemaVersion: 5 }, namedRanges };
}

export function validateNamedRangeFileGeometry(
  names: unknown,
  sheets: WorkbookFile['sheets'],
): NamedRange[] {
  return validateNamedRanges(
    names,
    sheets.map(({ id, rows, columns }) => ({
      id,
      rows: rows.order.reduce((length, [, count]) => length + count, 0),
      columns: columns.order.reduce((length, [, count]) => length + count, 0),
    })),
  );
}

/** Stage only after validating both worksheet rule collections and named-range targets. */
export async function stageNamedRangeFile(input: unknown, stage: StagePage, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const { legacy, namedRanges } = split(input);
  let names: NamedRange[] | undefined;
  const metadata = await stageConditionalFile(
    legacy,
    stage,
    signal,
    (file) => {
      names = validateNamedRangeFileGeometry(namedRanges, file.sheets);
    },
    true,
  );
  assert(names, 'INVALID_ARGUMENT', 'Missing named-range metadata');
  return { ...metadata, schemaVersion: 6 as const, namedRanges: names };
}

/** Stage a lossless upgrade from a currently supported native JSON version. */
export async function stageNamedRangeUpgrade(
  input: unknown,
  stage: StagePage,
  signal?: AbortSignal,
) {
  signal?.throwIfAborted();
  const inputVersion = version(input);
  assert(
    inputVersion === 3 || inputVersion === 4 || inputVersion === 5,
    'UNSUPPORTED_VERSION',
    'Named-range upgrade requires workbook schema 3, 4 or 5',
  );
  if (inputVersion === 3) {
    const metadata = await stageValidationUpgrade(input, stage, signal);
    return {
      ...metadata,
      schemaVersion: 6 as const,
      namedRanges: [],
      sheets: metadata.sheets.map((sheet) => ({ ...sheet, conditionalFormats: [] })),
    };
  }
  const metadata =
    inputVersion === 4
      ? await stageConditionalUpgrade(input, stage, signal)
      : await stageConditionalFile(input, stage, signal);
  return { ...metadata, schemaVersion: 6 as const, namedRanges: [] };
}

/** Refuse a lossy downgrade, including definitions whose targets were deleted. */
export async function stageNamedRangeDowngrade(
  input: unknown,
  stage: StagePage,
  signal?: AbortSignal,
) {
  signal?.throwIfAborted();
  const { legacy, namedRanges } = split(input);
  const requireEmptyNames = (file: WorkbookFile) => {
    assert(
      validateNamedRangeFileGeometry(namedRanges, file.sheets).length === 0,
      'UNSUPPORTED_FEATURE',
      'Named ranges cannot be represented in schema 5',
    );
  };
  // The name grammar can change a formula's result even when every name is unresolved.
  const metadata = await stageConditionalFile(
    legacy,
    async (_sheet, block) => {
      for (const expression of block.data.formulas?.values ?? []) requireLegacyFormula(expression);
    },
    signal,
    requireEmptyNames,
    true,
  );
  const checkpoint = verificationYield(signal);
  for (const sheet of metadata.sheets) {
    for (const { rule } of sheet.validation) {
      await checkpoint();
      if (rule.kind === 'formula') requireLegacyFormula(rule.expression);
    }
    for (const { condition } of sheet.conditionalFormats) {
      await checkpoint();
      if (condition.kind === 'formula') requireLegacyFormula(condition.expression);
    }
  }
  return stageConditionalFile(legacy, stage, signal);
}

function changesNamedParse(expression: string, compareErrors = false) {
  try {
    parseFormula(expression);
    return false;
  } catch (legacyError) {
    try {
      parseNamedFormula(expression);
      return true;
    } catch (namedError) {
      const message = (error: unknown) => (error instanceof Error ? error.message : '#VALUE!');
      return compareErrors && message(legacyError) !== message(namedError);
    }
  }
}

function requireLegacyFormula(expression: string) {
  assert(
    !changesNamedParse(expression),
    'UNSUPPORTED_FEATURE',
    'Named formulas cannot be represented in schema 5',
  );
}

export function requireUnchangedFormulaOnNamedUpgrade(expression: string, location: () => string) {
  if (!changesNamedParse(expression, true)) return;
  assert(
    false,
    'UNSUPPORTED_FEATURE',
    `The formula at ${location()} would change meaning with named ranges enabled. Update it in the source and save a new backup.`,
  );
}

/** Decode a native JSON header for read-only access. */
export function decodeReadableJSONMetadata(input: unknown): {
  snapshot: WorkbookSnapshot;
  namedRanges?: NamedRange[];
  conditionalFormats?: Record<string, ConditionalRule[]>;
} {
  if (version(input) !== 6) {
    const { file, conditionalFormats } = decodeNativeRuleMetadata(input);
    return { snapshot: decodeFileMetadata(file), conditionalFormats };
  }
  return decodeNamedRangeMetadata(input);
}

export function decodeNamedRangeMetadata(input: unknown) {
  const { legacy, namedRanges } = split(input);
  const { file, validation, conditionalFormats } = decodeNativeRuleMetadata(legacy, true);
  const snapshot = decodeFileMetadata(file);
  const sheets = namedRangeSheets(snapshot);
  return {
    snapshot,
    validation,
    conditionalFormats,
    namedRanges: validateNamedRanges(namedRanges, sheets),
  };
}

export function namedRangeSheets(snapshot: ReturnType<typeof decodeFileMetadata>) {
  return snapshot.sheets.map(({ id, name, rowOrder, columnOrder }) => ({
    id,
    name,
    rows: rowOrder.length,
    columns: columnOrder.length,
  }));
}
