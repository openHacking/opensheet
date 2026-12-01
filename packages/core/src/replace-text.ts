import { assert, LIMITS, type CellRecord } from './types.js';

/** The caller selects matching text records from its current worksheet or page. */
export function replaceTextInputs(
  cells: readonly CellRecord[],
  query: string,
  replacement: string,
) {
  const growth = replacement.length - query.length;
  if (growth > 0) {
    for (const cell of cells) {
      if (cell.input.type !== 'string') continue;
      let length = cell.input.value.length;
      let position = 0;
      while ((position = cell.input.value.indexOf(query, position)) !== -1) {
        length += growth;
        assert(length <= LIMITS.text, 'LIMIT_EXCEEDED', 'Replacement exceeds the text limit');
        position += query.length;
      }
    }
  }
  for (const cell of cells) {
    if (cell.input.type !== 'string') continue;
    cell.input = { type: 'string', value: cell.input.value.replaceAll(query, () => replacement) };
  }
}
