import { LIMITS, parseAddress } from '@opensheetjs/core';
import {
  directXmlChildren,
  hasAstralCharacterReference,
  xmlAttribute,
  type AstralTextParts,
} from './worksheet-losses.js';
import { hasXlsxEscapeText } from './cells.js';

type Repair = { value: string; truncated: string };
const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const entity = /&(?:#(?:x[\da-fA-F]+|\d+)|amp|quot|apos|lt|gt);/g;

function plainText(element: ReturnType<typeof directXmlChildren>) {
  if (!element || element.fields.size || element.children.length !== 1) return;
  const [child] = element.children;
  if (
    child.name !== 't' ||
    !child.fields ||
    child.body.includes('<') ||
    child.fields.size > 1 ||
    (child.fields.size === 1 &&
      !['default', 'preserve'].includes(child.fields.get('xml:space') ?? ''))
  )
    return;
  return child.body;
}

function repair(raw: string): Repair | undefined {
  if (!hasAstralCharacterReference(raw)) return;
  if (raw.replace(entity, '').includes('&')) return;
  const value = xmlAttribute(raw);
  if (hasXlsxEscapeText(value) || value.length > LIMITS.text) return;
  let invalid = false;
  const truncated = raw.replace(entity, (reference) => {
    if (!reference.startsWith('&#')) return xmlAttribute(reference);
    const hexadecimal = reference[2] === 'x';
    const code = Number.parseInt(reference.slice(hexadecimal ? 3 : 2, -1), hexadecimal ? 16 : 10);
    if (code <= 0 || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) invalid = true;
    // SheetJS 0.20.3 decodes numeric entities with fromCharCode.
    return String.fromCharCode(code) || reference;
  });
  if (!invalid && value !== truncated) return { value, truncated };
}

function sharedRepairs(xml?: string) {
  const repairs = new Map<number, Repair>();
  if (!xml) return { repairs, incomplete: false };
  const table = directXmlChildren(xml, 'sst', 200_000);
  if (table?.fields.get('xmlns') !== main || table.children.some(({ name }) => name !== 'si'))
    return { repairs, incomplete: true };
  let incomplete = false;
  for (const [index, item] of table.children.entries()) {
    if (!hasAstralCharacterReference(item.body)) continue;
    const raw = plainText(directXmlChildren(item.xml, 'si', 1));
    const restored = raw === undefined ? undefined : repair(raw);
    if (restored) repairs.set(index, restored);
    else incomplete = true;
  }
  return { repairs, incomplete };
}

function sheetRepairs(xml: string, shared: Map<number, Repair>) {
  const worksheet = directXmlChildren(xml, 'worksheet', 1, (name) => name === 'sheetData');
  if (worksheet?.fields.get('xmlns') !== main || worksheet.children.length !== 1) return;
  const rows = directXmlChildren(worksheet.children[0].xml, 'sheetData', LIMITS.rows);
  if (!rows || rows.fields.size) return;
  const repairs = new Map<string, Repair>();
  let incomplete = false;
  let previous = -1;
  for (const row of rows.children) {
    const cells = directXmlChildren(row.xml, 'row', LIMITS.columns);
    if (!cells || cells.fields.has('xmlns')) return;
    for (const cell of cells.children) {
      const { fields } = cell;
      const ref = fields?.get('r');
      if (
        cell.name !== 'c' ||
        !fields ||
        fields.has('xmlns') ||
        !ref ||
        !/^[A-Z]{1,3}[1-9]\d{0,5}$/.test(ref)
      )
        return;
      const position = parseAddress(ref);
      const key = position.row * LIMITS.columns + position.column;
      if (key <= previous || position.row >= LIMITS.rows || position.column >= LIMITS.columns)
        return;
      previous = key;
      if (hasAstralCharacterReference(cell.body)) {
        const content =
          fields.get('t') === 'inlineStr' ? directXmlChildren(cell.xml, 'c', 1) : undefined;
        const raw =
          content?.children.length === 1
            ? plainText(directXmlChildren(content.children[0].xml, 'is', 1))
            : undefined;
        const restored = raw === undefined ? undefined : repair(raw);
        if (restored) repairs.set(ref, restored);
        else incomplete = true;
      } else if (fields.get('t') === 's' && shared.size) {
        const content = directXmlChildren(cell.xml, 'c', 1);
        const index = content?.children[0];
        if (index?.name !== 'v' || index.fields?.size !== 0 || !/^\d{1,9}$/.test(index.body))
          continue;
        const restored = shared.get(Number(index.body));
        if (restored) repairs.set(ref, restored);
      }
    }
  }
  return { repairs, incomplete };
}

/** Repair only corroborated simple text cells in verified workbook parts. */
export function astralTextRepairs(parts: AstralTextParts) {
  const shared = sharedRepairs(parts.shared);
  let incomplete = parts.incomplete || shared.incomplete;
  const sheets = new Map<string, Map<string, Repair>>();
  for (const [name, xml] of parts.sheets) {
    const sheet = sheetRepairs(xml, shared.repairs);
    if (sheet) sheets.set(name, sheet.repairs);
    if (!sheet || sheet.incomplete) incomplete = true;
  }
  return { sheets, incomplete };
}
