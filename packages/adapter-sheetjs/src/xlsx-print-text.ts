import { printHeaderFooterSchema, type PrintSettings } from '@opensheetjs/core';

const sections = { L: 'left', C: 'center', R: 'right' } as const;
type HeaderFooter = NonNullable<PrintSettings['headerFooter']>;
export const printBandNames = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
] as const;
export type PrintBandName = (typeof printBandNames)[number];

function readBand(text: string) {
  let section: keyof typeof sections = 'C';
  let end = 0;
  let formatted = false;
  const band: NonNullable<HeaderFooter['header']> = {};
  const append = (value: string) => {
    if (value) {
      const key = sections[section];
      band[key] = (band[key] ?? '') + value;
    }
  };
  for (const match of text.matchAll(/&([LCRPNA&]|"[^"\r\n]{1,80}")/g)) {
    const [token, code] = match;
    append(text.slice(end, match.index));
    end = match.index + token.length;
    if (code === 'L' || code === 'C' || code === 'R') section = code;
    else if (code.startsWith('"')) formatted = true;
    else append(token);
  }
  append(text.slice(end));
  return { band: Object.keys(band).length ? band : undefined, formatted };
}

export function importPrintText(
  source:
    | { fields: ReadonlyMap<string, string>; bands: Partial<Record<PrintBandName, string>> }
    | undefined,
) {
  if (!source) return;
  for (const [name, value] of source.fields) {
    if (
      !['differentFirst', 'differentOddEven', 'alignWithMargins', 'scaleWithDoc'].includes(name) ||
      !['0', '1', 'false', 'true'].includes(value)
    )
      return;
  }
  let formatted = false;
  const readPage = (prefix: 'odd' | 'even' | 'first') => {
    const header = readBand(source.bands[`${prefix}Header`] ?? '');
    const footer = readBand(source.bands[`${prefix}Footer`] ?? '');
    formatted ||= header.formatted || footer.formatted;
    return {
      ...(header.band && { header: header.band }),
      ...(footer.band && { footer: footer.band }),
    };
  };
  const readVariant = (prefix: 'even' | 'first', flag: string) => {
    const text = readPage(prefix);
    const value = source.fields.get(flag);
    const enabled = value === '1' || value === 'true';
    if (enabled || text.header || text.footer) return { ...text, enabled };
  };
  const standard = readPage('odd');
  const first = readVariant('first', 'differentFirst');
  const even = readVariant('even', 'differentOddEven');
  const off = (key: string) => {
    const value = source.fields.get(key);
    return value === '0' || value === 'false';
  };
  const parsed = printHeaderFooterSchema.safeParse({
    ...standard,
    ...(first && { first }),
    ...(even && { even }),
    ...(off('alignWithMargins') && { alignWithMargins: false }),
    ...(off('scaleWithDoc') && { scaleWithDoc: false }),
  });
  if (parsed.success)
    return {
      settings: parsed.data,
      formatted,
      unspecifiedEven: Boolean(
        even?.enabled &&
          ((standard.header && source.bands.evenHeader === undefined) ||
            (standard.footer && source.bands.evenFooter === undefined)),
      ),
    };
}

export function writePrintText(settings: HeaderFooter) {
  const writeBand = (name: PrintBandName, band: HeaderFooter['header'], writeEmpty = false) => {
    const value = Object.entries(sections)
      .map(([code, key]) => {
        const text = band?.[key];
        return text ? `&${code}${text}` : '';
      })
      .join('')
      .replace(/[&<>]/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[character]!);
    return value ? `<${name}>${value}</${name}>` : writeEmpty ? `<${name}/>` : '';
  };
  const variants =
    (settings.first ? ` differentFirst="${Number(settings.first.enabled)}"` : '') +
    (settings.even ? ` differentOddEven="${Number(settings.even.enabled)}"` : '');
  return (
    `<headerFooter alignWithMargins="${Number(settings.alignWithMargins !== false)}" scaleWithDoc="${Number(settings.scaleWithDoc !== false)}"${variants}>` +
    writeBand('oddHeader', settings.header) +
    writeBand('oddFooter', settings.footer) +
    writeBand('evenHeader', settings.even?.header, settings.even?.enabled) +
    writeBand('evenFooter', settings.even?.footer, settings.even?.enabled) +
    writeBand('firstHeader', settings.first?.header, settings.first?.enabled) +
    writeBand('firstFooter', settings.first?.footer, settings.first?.enabled) +
    '</headerFooter>'
  );
}
