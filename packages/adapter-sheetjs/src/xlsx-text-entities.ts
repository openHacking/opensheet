// SheetJS 0.20.3's matcher also accepts some sequences outside the XML grammar.
const entityBody = '(?:quot|apos|gt|lt|amp|#x?[\\da-f]+)';
const entityText = new RegExp(`&${entityBody};`, 'i');
const allEntities = new RegExp(entityText.source, 'gi');
const encodedEntityText = new RegExp(`&(?:amp|#0*38|#x0*26);${entityBody};`, 'i');
const named: Record<string, string> = {
  '&amp;': '&',
  '&quot;': '"',
  '&apos;': "'",
  '&lt;': '<',
  '&gt;': '>',
};

export const hasSheetJsEntityText = (value: string) => entityText.test(value);
export const hasEncodedSheetJsEntityText = (xml: string) => encodedEntityText.test(xml);

/** Reproduce only the pinned reader's second entity pass, for corroboration. */
export function decodeSheetJsEntities(value: string) {
  return value.replace(allEntities, (match) => {
    const hex = match.startsWith('&#x');
    return (
      named[match] ?? String.fromCharCode(Number.parseInt(match.slice(hex ? 3 : 2), hex ? 16 : 10))
    );
  });
}
