import { createRequire } from 'node:module';
import { readFileSync, writeFileSync, mkdirSync, readdirSync } from 'node:fs';
import ts from 'typescript';
import * as core from '../packages/core/dist/index.js';
import { contractJSON, contractSchemas } from './contract-schemas.mjs';
import { documentedErrorCodes } from './error-contract.mjs';
import { previewDeclarationInventory } from './preview-contract.mjs';
const { z } = createRequire(new URL('../packages/core/package.json', import.meta.url))('zod');
const schemas = contractSchemas(core, z);
mkdirSync('schemas', { recursive: true });
for (const [file, schema] of Object.entries(schemas)) writeFileSync(file, contractJSON(schema));

writeFileSync(
  'api-manifest.json',
  contractJSON({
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
        'printHeaderFooterSchema',
        'printFirstPageNumberSchema',
        'printCellErrorsSchema',
        'printPageLimitsSchema',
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
        'exportPrint',
        'defaultPrintMarginInches',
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
      'resolveNamedRange',
      'setNamedRanges',
      'renameNamedRange',
      'removeNamedRange',
      'streamJSON',
      'streamBinary',
    ],
    sheetMethods: [
      'getValidationRules',
      'setValidationRules',
      'getPrintSettings',
      'setPrintSettings',
      'getConditionalFormats',
      'setConditionalFormats',
      'getConditionalStyles',
      'getTabColor',
      'setTabColor',
      'getVisibility',
      'setHidden',
      'getGridLinesVisible',
      'setGridLinesVisible',
      'getFormulasVisible',
      'setFormulasVisible',
      'getZerosVisible',
      'setZerosVisible',
      'getHeadersVisible',
      'setHeadersVisible',
    ],
    commands: Object.keys(core.commandSchemas),
    errors: documentedErrorCodes(),
    preview: previewDeclarationInventory(
      ts,
      readdirSync('packages', { withFileTypes: true })
        .filter((entry) => entry.isDirectory())
        .map((entry) => `packages/${entry.name}`),
    ),
    docs: [
      'docs/api.md',
      'docs/api-compatibility.md',
      'docs/commands.md',
      'docs/errors.md',
      'docs/plugins.md',
      'docs/implementation-status.md',
      'docs/storage-format.md',
    ],
    schemas: Object.keys(schemas),
  }),
);
