import { z } from 'zod';

export const rectSchema = z.object({
  startRow: z.number().int().min(0),
  startColumn: z.number().int().min(0),
  endRow: z.number().int().positive(),
  endColumn: z.number().int().positive(),
});
