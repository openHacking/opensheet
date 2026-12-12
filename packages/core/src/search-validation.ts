import { validateRect } from './address.js';
import { assert, rectSchema } from './types.js';

const searchRangeSchema = rectSchema.strict();

export function validateSearchRange(range: unknown) {
  if (range === undefined) return;
  const parsed = searchRangeSchema.safeParse(range);
  assert(parsed.success, 'INVALID_RANGE', 'Invalid search range');
  validateRect(parsed.data);
  return parsed.data;
}

/** Validate before sending to a Worker and again at the Worker boundary. */
export function validateSearchArguments(
  sheet: unknown,
  query: unknown,
  after: unknown,
  direction: unknown,
  caseSensitive?: unknown,
  wholeCell?: unknown,
  visibleOnly?: unknown,
  formulasOnly?: unknown,
) {
  assert(typeof sheet === 'string' && sheet.length > 0, 'INVALID_ARGUMENT', 'Invalid search sheet');
  assert(typeof query === 'string', 'INVALID_ARGUMENT', 'Search query must be text');
  assert(query.length <= 65_536, 'LIMIT_EXCEEDED', 'Search query exceeds 65,536 UTF-16 units');
  assert(
    Number.isSafeInteger(after) && (after as number) >= -1,
    'INVALID_ARGUMENT',
    'Invalid search position',
  );
  assert(
    direction === undefined || direction === 'next' || direction === 'previous',
    'INVALID_ARGUMENT',
    'Invalid search direction',
  );
  assert(
    (caseSensitive === undefined || typeof caseSensitive === 'boolean') &&
      (wholeCell === undefined || typeof wholeCell === 'boolean') &&
      (visibleOnly === undefined || typeof visibleOnly === 'boolean') &&
      (formulasOnly === undefined || typeof formulasOnly === 'boolean'),
    'INVALID_ARGUMENT',
    'Invalid search matching options',
  );
}
