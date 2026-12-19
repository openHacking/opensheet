import { z } from 'zod';
import { rectSchema } from './rect-schema.js';

const position = z.number().int().nonnegative();
const span = z.tuple([position, position]);
const breaks = z.array(position).max(200);
const margin = z.number().nonnegative();
export const printFirstPageNumberSchema = z.number().int().min(0).max(0xffffffff);
export const printCellErrorsSchema = z.enum(['displayed', 'blank', 'dash', 'NA']);
const printPageCount = z.number().int().min(0).max(200);
const multiplePages = printPageCount.min(2);
export const printPageLimitsSchema = z.union([
  z.strictObject({ pagesWide: multiplePages, pagesTall: printPageCount }),
  z.strictObject({ pagesWide: printPageCount, pagesTall: multiplePages }),
]);

const printSection = z
  .string()
  .max(255)
  .regex(/^(?:&&|&[PN](?![+-]\d)|&A|[^&\p{Cc}\p{Cs}\uFFFE\uFFFF\u2028\u2029])*(?![\s\S])/u, {
    message: 'Use a single line with &P, &N, &A or && for an ampersand',
  })
  .refine((text) => !/_x[\da-f]{4}_/i.test(text), 'Spreadsheet escape sequences are unsupported');
const printBand = z
  .object({
    left: printSection.optional(),
    center: printSection.optional(),
    right: printSection.optional(),
  })
  .strict()
  .refine(
    ({ left, center, right }) =>
      [left, center, right].reduce((length, text) => length + (text ? text.length + 2 : 0), 0) <=
      255,
    'The combined header or footer exceeds 255 characters including alignment codes',
  );

const printPageText = z
  .object({
    header: printBand.optional(),
    footer: printBand.optional(),
  })
  .strict();
const printPageVariant = printPageText.extend({ enabled: z.boolean() });

export const printHeaderFooterSchema = printPageText
  .extend({
    first: printPageVariant.optional(),
    even: printPageVariant.optional(),
    alignWithMargins: z.boolean().optional(),
    scaleWithDoc: z.boolean().optional(),
  })
  .strict();

export const printLayoutSchema = z
  .object({
    paper: z.enum(['A4', 'A5', 'letter']).optional(),
    orientation: z.enum(['portrait', 'landscape']).optional(),
    pageOrder: z.enum(['overThenDown', 'downThenOver']).optional(),
    firstPageNumber: printFirstPageNumberSchema.optional(),
    cellErrors: printCellErrorsSchema.optional(),
    blackAndWhite: z.boolean().optional(),
    scale: z
      .union([
        z.number().min(60).max(150),
        z.enum(['fit-width', 'fit-height', 'fit-page']),
        printPageLimitsSchema,
      ])
      .optional(),
    headerFooter: printHeaderFooterSchema.optional(),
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
