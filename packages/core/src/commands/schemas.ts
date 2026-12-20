import { z } from 'zod';
import { filterSchema } from '../filter-schema.js';
import { printSettingsSchema } from '../print-settings-schema.js';
import { validationEntriesSchema } from '../validation-model.js';
import { conditionalRulesSchema } from '../conditional-format.js';
import {
  namedRangeIdSchema,
  namedRangeNameSchema,
  namedRangesSchema,
} from '../named-range-file.js';
import {
  assert,
  inputSchema,
  linkSchema,
  LIMITS,
  MAX_SHEET_MERGES,
  rectSchema,
  sheetSchema,
  styleSchema,
  type Command,
} from '../types.js';
const base = { sheetId: z.string() };
const textReplacement = z.object({
  ...base,
  query: z.string().min(1).max(LIMITS.text),
  replacement: z.string().max(LIMITS.text),
  wholeCell: z.boolean().optional(),
  caseSensitive: z.boolean().optional(),
  visibleOnly: z.boolean().optional(),
});
const fill = z.object({
  ...base,
  range: rectSchema,
  sourceSize: z.number().int().positive().max(LIMITS.rows).optional(),
});
const annotation = {
  ...base,
  range: rectSchema,
  note: z.string().max(LIMITS.text).nullable(),
  link: linkSchema.nullable(),
};
export const commandSchemas = {
  'core.workbook.namedRanges': z.object({ names: namedRangesSchema }).strict(),
  'core.workbook.renameNamedRange': z
    .object({ id: namedRangeIdSchema, name: namedRangeNameSchema })
    .strict(),
  'core.workbook.removeNamedRange': z.object({ id: namedRangeIdSchema }).strict(),
  'core.cells.pasteTile': z
    .object({
      ...base,
      range: rectSchema,
      rows: z.number().int().positive().max(LIMITS.rows),
      columns: z.number().int().positive().max(LIMITS.columns),
      merges: z.array(rectSchema.strict()).min(1).max(MAX_SHEET_MERGES).optional(),
      cells: z
        .array(
          z
            .object({
              input: inputSchema.optional(),
              style: styleSchema.strict().optional(),
              note: annotation.note.optional(),
              link: annotation.link.optional(),
              source: z
                .object({
                  row: z
                    .number()
                    .int()
                    .nonnegative()
                    .max(LIMITS.rows - 1),
                  column: z
                    .number()
                    .int()
                    .nonnegative()
                    .max(LIMITS.columns - 1),
                })
                .strict()
                .optional(),
            })
            .strict()
            .refine(
              (cell) =>
                (cell.input !== undefined ||
                  cell.style !== undefined ||
                  cell.note !== undefined ||
                  cell.link !== undefined) &&
                (cell.source === undefined || cell.input?.type === 'formula'),
              'Invalid paste tile cell',
            )
            .nullable(),
        )
        .min(1)
        .max(LIMITS.rangeCells),
    })
    .strict(),
  'core.cells.paste': z
    .object({
      ...base,
      cells: z
        .array(
          z
            .object({
              row: z.number().int().nonnegative(),
              column: z.number().int().nonnegative(),
              input: inputSchema.optional(),
              style: styleSchema.strict().optional(),
              note: annotation.note.optional(),
              link: annotation.link.optional(),
            })
            .strict()
            .refine(
              (cell) =>
                cell.input !== undefined ||
                cell.style !== undefined ||
                cell.note !== undefined ||
                cell.link !== undefined,
              'Paste needs input, style, note or link',
            ),
        )
        .min(1)
        .max(LIMITS.rangeCells),
    })
    .strict(),
  'core.cells.annotation': z.union([
    z.object({ ...annotation, link: annotation.link.optional() }).strict(),
    z.object({ ...annotation, note: annotation.note.optional() }).strict(),
  ]),
  'core.cells.replace': z.union([
    textReplacement.extend({ range: rectSchema.optional(), scope: z.never().optional() }),
    textReplacement.extend({ scope: z.literal('visibleWorksheets'), range: z.never().optional() }),
  ]),
  'core.cells.set': z.object({
    ...base,
    cells: z
      .array(
        z.object({
          row: z.number().int().nonnegative(),
          column: z.number().int().nonnegative(),
          input: inputSchema,
          expected: z
            .object({
              rowId: z.number().int().nonnegative().max(0xffffffff),
              columnId: z.number().int().nonnegative().max(0xffffffff),
              input: inputSchema.nullable().optional(),
            })
            .strict()
            .optional(),
        }),
      )
      .max(LIMITS.rangeCells),
  }),
  'core.cells.style': z.object({ ...base, range: rectSchema, style: styleSchema }),
  'core.cells.clearFormats': z
    .object({
      ...base,
      range: rectSchema,
      properties: z
        .array(styleSchema.keyof())
        .min(1)
        .max(Object.keys(styleSchema.shape).length)
        .optional(),
    })
    .strict(),
  'core.cells.clear': z.object({ ...base, range: rectSchema, all: z.boolean().default(false) }),
  'core.cells.merge': z.object({
    ...base,
    range: rectSchema,
    discardCoveredValues: z.boolean().default(false),
  }),
  'core.cells.unmerge': z.object({ ...base, range: rectSchema }),
  'core.cells.copy': z.object({
    ...base,
    range: rectSchema,
    target: rectSchema,
    targetSheetId: z.string().optional(),
  }),
  'core.cells.copySpecial': z
    .object({
      ...base,
      range: rectSchema,
      target: rectSchema,
      targetSheetId: z.string().optional(),
      mode: z.enum(['values', 'formulas', 'formats']),
    })
    .strict(),
  'core.cells.fillSeries': z
    .object({
      ...base,
      range: rectSchema,
      start: z.number().finite(),
      step: z.number().finite().default(1),
      axis: z.enum(['row', 'column']).default('row'),
      calendar: z.enum(['month', 'year']).optional(),
    })
    .strict(),
  'core.cells.fillDown': fill,
  'core.cells.fillRight': fill,
  'core.cells.fillUp': fill,
  'core.cells.fillLeft': fill,
  'core.axis.insert': z.object({
    ...base,
    axis: z.enum(['row', 'column']),
    index: z.number().int().nonnegative(),
    ids: z.array(z.number().int().min(0).max(0xffffffff)).min(1).max(LIMITS.rows),
  }),
  'core.axis.delete': z.object({
    ...base,
    axis: z.enum(['row', 'column']),
    index: z.number().int().nonnegative(),
    count: z.number().int().positive(),
  }),
  'core.axis.resize': z
    .object({
      ...base,
      axis: z.enum(['row', 'column']),
      index: z.number().int().nonnegative(),
      count: z.number().int().positive(),
      size: z.number().min(20).max(2000),
    })
    .strict(),
  'core.axis.visibility': z
    .object({
      ...base,
      axis: z.enum(['row', 'column']),
      index: z.number().int().nonnegative(),
      count: z.number().int().positive(),
      hidden: z.boolean(),
    })
    .strict(),
  'core.axis.visibilityAll': z
    .object({
      ...base,
      axis: z.enum(['row', 'column']),
      hidden: z.boolean(),
    })
    .strict(),
  'core.axis.meta': z.object({
    ...base,
    axis: z.enum(['row', 'column']),
    index: z.number().int().nonnegative(),
    size: z.number().min(20).max(2000).optional(),
    hidden: z.boolean().optional(),
  }),
  'core.sheet.add': z.object({ sheet: sheetSchema }),
  'core.sheet.remove': z.object(base),
  'core.sheet.move': z.object({ ...base, index: z.number().int().nonnegative() }).strict(),
  'core.sheet.visibility': z
    .object({ ...base, hidden: z.union([z.boolean(), z.literal('veryHidden')]) })
    .strict(),
  'core.sheet.gridLines': z.object({ ...base, visible: z.boolean() }).strict(),
  'core.sheet.formulaView': z.object({ ...base, visible: z.boolean() }).strict(),
  'core.sheet.zeroView': z.object({ ...base, visible: z.boolean() }).strict(),
  'core.sheet.headers': z.object({ ...base, visible: z.boolean() }).strict(),
  'core.sheet.viewZoom': z
    .object({ ...base, percent: sheetSchema.shape.zoomScale.unwrap().nullable() })
    .strict(),
  'core.sheet.tabColor': z
    .object({ ...base, color: sheetSchema.shape.tabColor.unwrap().nullable() })
    .strict(),
  'core.sheet.rename': z.object({ ...base, name: sheetSchema.shape.name }),
  'core.sheet.freeze': z.object({
    ...base,
    rows: z.number().int().nonnegative(),
    columns: z.number().int().nonnegative(),
  }),
  'core.sheet.filter': z.object({
    ...base,
    filter: filterSchema,
  }),
  'core.sheet.printSettings': z
    .object({ ...base, settings: printSettingsSchema.nullable() })
    .strict(),
  'core.sheet.validation': z
    .object({
      ...base,
      rules: validationEntriesSchema,
    })
    .strict(),
  'core.sheet.conditionalFormats': z.object({ ...base, rules: conditionalRulesSchema }).strict(),
  'core.sheet.sort': z.union([
    z
      .object({
        ...base,
        range: rectSchema,
        column: z.number().int().nonnegative(),
        direction: z.enum(['asc', 'desc']),
      })
      .strict(),
    z
      .object({
        ...base,
        range: rectSchema,
        keys: z
          .array(
            z
              .object({
                column: z.number().int().nonnegative(),
                direction: z.enum(['asc', 'desc']),
              })
              .strict(),
          )
          .min(1)
          .max(64),
      })
      .strict(),
  ]),
} as const;
export function validateCommand(command: Command): Command {
  assert(Object.hasOwn(commandSchemas, command.type), 'UNSUPPORTED_FEATURE', 'Unknown command');
  const schema = commandSchemas[command.type as keyof typeof commandSchemas];
  assert(schema, 'UNSUPPORTED_FEATURE', `Unknown command: ${command.type}`);
  const result = schema.safeParse(command.payload);
  assert(result.success, 'INVALID_ARGUMENT', `Invalid ${command.type} payload`);
  return { type: command.type, payload: result.data };
}
