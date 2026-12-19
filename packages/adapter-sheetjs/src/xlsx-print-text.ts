import { printHeaderFooterSchema, type PrintSettings } from '@opensheetjs/core';

const sections = { L: 'left', C: 'center', R: 'right' } as const;
type HeaderFooter = NonNullable<PrintSettings['headerFooter']>;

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
  source: { fields: ReadonlyMap<string, string>; header: string; footer: string } | undefined,
) {
  if (!source) return;
  for (const [name, value] of source.fields) {
    if (name === 'differentFirst' || name === 'differentOddEven') {
      if (value !== '0' && value !== 'false') return;
    } else if (name === 'alignWithMargins' || name === 'scaleWithDoc') {
      if (!['0', '1', 'false', 'true'].includes(value)) return;
    } else return;
  }
  const header = readBand(source.header);
  const footer = readBand(source.footer);
  const off = (key: string) => {
    const value = source.fields.get(key);
    return value === '0' || value === 'false';
  };
  const parsed = printHeaderFooterSchema.safeParse({
    ...(header.band && { header: header.band }),
    ...(footer.band && { footer: footer.band }),
    ...(off('alignWithMargins') && { alignWithMargins: false }),
    ...(off('scaleWithDoc') && { scaleWithDoc: false }),
  });
  if (parsed.success)
    return { settings: parsed.data, formatted: header.formatted || footer.formatted };
}

export function writePrintText(settings: HeaderFooter) {
  const writeBand = (name: string, band: HeaderFooter['header']) => {
    const value = Object.entries(sections)
      .map(([code, key]) => {
        const text = band?.[key];
        return text ? `&${code}${text}` : '';
      })
      .join('')
      .replace(/[&<>]/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[character]!);
    return value ? `<${name}>${value}</${name}>` : '';
  };
  return (
    `<headerFooter alignWithMargins="${Number(settings.alignWithMargins !== false)}" scaleWithDoc="${Number(settings.scaleWithDoc !== false)}">` +
    writeBand('oddHeader', settings.header) +
    writeBand('oddFooter', settings.footer) +
    '</headerFooter>'
  );
}
