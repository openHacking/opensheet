import { createRequire } from 'node:module';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import {
  workbookFileSchema,
  validationWorkbookFileSchema,
  conditionalWorkbookFileSchema,
  namedRangeWorkbookFileSchema,
  commandSchemas,
} from '../packages/core/dist/index.js';
const { z } = createRequire(new URL('../packages/core/package.json', import.meta.url))('zod');
mkdirSync('schemas', { recursive: true });
writeFileSync(
  'schemas/workbook-named-ranges.schema.json',
  JSON.stringify(z.toJSONSchema(namedRangeWorkbookFileSchema), null, 2) + '\n',
);
writeFileSync(
  'schemas/workbook-conditional.schema.json',
  JSON.stringify(z.toJSONSchema(conditionalWorkbookFileSchema), null, 2) + '\n',
);
writeFileSync(
  'schemas/workbook-validation.schema.json',
  JSON.stringify(z.toJSONSchema(validationWorkbookFileSchema), null, 2) + '\n',
);
writeFileSync(
  'schemas/workbook.schema.json',
  JSON.stringify(z.toJSONSchema(workbookFileSchema), null, 2) + '\n',
);
writeFileSync(
  'schemas/commands.schema.json',
  JSON.stringify(
    {
      $schema: 'https://json-schema.org/draft/2020-12/schema',
      oneOf: Object.entries(commandSchemas).map(([type, payload]) => ({
        type: 'object',
        required: ['type', 'payload'],
        properties: { type: { const: type }, payload: z.toJSONSchema(payload) },
        additionalProperties: false,
      })),
    },
    null,
    2,
  ) + '\n',
);

writeFileSync(
  'api-manifest.json',
  JSON.stringify(
    {
      version: JSON.parse(readFileSync('package.json', 'utf8')).version,
      schemaVersion: 3,
      nativeJSONSchemaVersions: [3, 4, 5, 6],
      readableJSONSchemaVersions: [3, 4, 5, 6],
      nativeBinaryVersions: [3, 4, 5, 6],
      readableBinaryVersions: [3, 4, 5, 6],
      pluginApiVersion: '0.1.0',
      entrypoints: {
        opensheet: ['createOpenSheet', 'OpenSheet'],
        '@opensheetjs/core': [
          'createWorkbook',
          'openWorkbook',
          'Workbook',
          'workbookFileSchema',
          'validationWorkbookFileSchema',
          'conditionalWorkbookFileSchema',
          'namedRangeWorkbookFileSchema',
          'createWorkbookFile',
          'validateWorkbookFile',
          'FileReader',
          'BinaryReader',
          'streamNamedRangeBinary',
          'verifyBinary',
          'verifyJSON',
          'compareBinaryBackup',
          'commandSchemas',
        ],
        '@opensheetjs/adapter-sheetjs': [
          'fromSheetJS',
          'fromSheetJSWithRules',
          'fromSheetJSWithValidation',
          'toSheetJS',
          'writeXlsx',
          'unsupportedXlsxSheetName',
          'XLSX_SHEET_NAME_MESSAGE',
        ],
        '@opensheetjs/formats': [
          'exportRange',
          'streamExport',
          'parseDelimited',
          'stringifyDelimited',
        ],
        '@opensheetjs/plugin-sdk': ['definePlugin', 'PluginRegistry'],
      },
      workbookMethods: [
        'getMetadata',
        'getAxes',
        'readCells',
        'readConditionalStyles',
        'scanCells',
        'execute',
        'confirmValidationWarning',
        'transaction',
        'moveSheet',
        'importJSON',
        'importBinary',
        'toJSON',
        'toNativeJSON',
        'getNamedRanges',
        'setNamedRanges',
        'renameNamedRange',
        'removeNamedRange',
        'streamJSON',
        'streamBinary',
      ],
      sheetMethods: [
        'getValidationRules',
        'setValidationRules',
        'getConditionalFormats',
        'setConditionalFormats',
        'getConditionalStyles',
      ],
      commands: Object.keys(commandSchemas),
      errors: [
        'INVALID_ARGUMENT',
        'INVALID_RANGE',
        'READ_ONLY',
        'LIMIT_EXCEEDED',
        'UNSUPPORTED_FEATURE',
        'REVISION_CONFLICT',
        'VALIDATION_REJECTED',
        'VALIDATION_WARNING',
        'PLUGIN_CONFLICT',
        'DISPOSED',
        'ABORTED',
        'BUSY',
        'STORAGE_BUDGET',
        'STORAGE_UNAVAILABLE',
        'CORRUPT_STORAGE',
        'WORKER_UNAVAILABLE',
        'WORKER_FAILED',
        'WORKER_TIMEOUT',
        'QuotaExceededError',
      ],
      docs: [
        'docs/api.md',
        'docs/plugins.md',
        'docs/implementation-status.md',
        'docs/storage-format.md',
      ],
      schemas: [
        'schemas/workbook.schema.json',
        'schemas/workbook-validation.schema.json',
        'schemas/workbook-conditional.schema.json',
        'schemas/commands.schema.json',
      ],
    },
    null,
    2,
  ) + '\n',
);
