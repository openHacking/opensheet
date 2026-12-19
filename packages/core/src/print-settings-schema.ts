import { z } from 'zod';
import { rectSchema } from './rect-schema.js';

const position = z.number().int().nonnegative();
const span = z.tuple([position, position]);
const breaks = z.array(position).max(200);
const margin = z.number().nonnegative();

export const printLayoutSchema = z
  .object({
    paper: z.enum(['A4', 'A5', 'letter']).optional(),
    orientation: z.enum(['portrait', 'landscape']).optional(),
    pageOrder: z.enum(['overThenDown', 'downThenOver']).optional(),
    scale: z.union([z.number().min(60).max(150), z.literal('fit-width')]).optional(),
    appearance: z
      .object({
        gridLines: z.boolean(),
        headings: z.boolean(),
        horizontalCentered: z.boolean(),
        verticalCentered: z.boolean(),
      })
      .strict()
      .optional(),
    margins: z
      .object({
        top: margin,
        right: margin,
        bottom: margin,
        left: margin,
        header: margin.optional(),
        footer: margin.optional(),
      })
      .strict()
      .optional(),
    repeatRows: span.optional(),
    repeatColumns: span.optional(),
    rowBreaks: breaks.optional(),
    columnBreaks: breaks.optional(),
  })
  .strict();

export const printSettingsSchema = printLayoutSchema
  .extend({ range: rectSchema.strict().optional() })
  .strict();

export type PrintSettings = z.infer<typeof printSettingsSchema>;
export type PrintLayout = Omit<
  z.infer<typeof printLayoutSchema>,
  'repeatRows' | 'repeatColumns' | 'rowBreaks' | 'columnBreaks'
> & {
  repeatRows?: readonly [start: number, end: number];
  repeatColumns?: readonly [start: number, end: number];
  rowBreaks?: readonly number[];
  columnBreaks?: readonly number[];
};
