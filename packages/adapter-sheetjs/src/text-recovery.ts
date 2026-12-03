import { LIMITS, parseAddress } from '@opensheetjs/core';
import {
  directXmlChildren,
  hasAstralCharacterReference,
  hasRunProperties,
  xmlAttribute,
  type XlsxTextParts,
} from './worksheet-losses.js';
import { hasXlsxEscapeText } from './cells.js';
import { decodeSheetJsEntities, hasEncodedSheetJsEntityText } from './xlsx-text-entities.js';

type Repair = { value: string; observed: string; kind: 'astral' | 'entities' };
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
  if (!invalid && value !== truncated) return { value, observed: truncated, kind: 'astral' };
}

function encodedEntityRepair(raw: string): Repair | undefined {
  if (raw.includes('<') || raw.replace(entity, '').includes('&')) return;
  for (const [reference] of raw.matchAll(entity)) {
    if (!reference.startsWith('&#')) continue;
    const hex = reference.startsWith('&#x');
    const code = Number.parseInt(reference.slice(hex ? 3 : 2, -1), hex ? 16 : 10);
    if (
      code > 0x10ffff ||
      (code >= 0xd800 && code <= 0xdfff) ||
      code === 0xfffe ||
      code === 0xffff ||
      (code < 0x20 && code !== 9 && code !== 10 && code !== 13)
    )
      return;
  }
  const decoded = xmlAttribute(raw);
  const value = decoded.replace(/\r\n/g, '\n');
  if (hasXlsxEscapeText(value) || value.length > LIMITS.text) return;
  const observed = decodeSheetJsEntities(decoded).replace(/\r\n/g, '\n');
  if (value !== observed) return { value, observed, kind: 'entities' };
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

function inlineRunProperties(xml: string): boolean | undefined {
  const cell = directXmlChildren(xml, 'c', 1);
  const inline = cell?.children[0];
  if (!inline || inline.name !== 'is') return;
  const content = directXmlChildren(inline.xml, 'is', LIMITS.text);
  if (!content || content.fields.size) return;
  let formatted = false;
  for (const item of content.children) {
    if (item.name !== 'r' || !hasRunProperties(item.body)) continue;
    const run = directXmlChildren(item.xml, 'r', 2);
    if (!run || run.fields.size) return;
    const [properties, text] = run.children;
    if (
      properties?.name !== 'rPr' ||
      properties.fields?.size !== 0 ||
      text?.name !== 't' ||
      !text.fields ||
      text.fields.has('xmlns')
    )
      return;
    formatted = true;
  }
  return formatted;
}

function inspectTextCells(xml: string, shared: Map<number, Repair>) {
  const worksheet = directXmlChildren(xml, 'worksheet', 1, (name) => name === 'sheetData');
  if (worksheet?.fields.get('xmlns') !== main || worksheet.children.length !== 1) return;
  const rows = directXmlChildren(worksheet.children[0].xml, 'sheetData', LIMITS.rows);
  if (!rows || rows.fields.size) return;
  const repairs = new Map<string, Repair>();
  let incomplete = false;
  let entityIncomplete = false;
  let richTextIncomplete = false;
  const richText = new Set<string>();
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
      if (fields.get('t') === 'inlineStr' && hasRunProperties(cell.body)) {
        const formatted = inlineRunProperties(cell.xml);
        if (formatted) richText.add(ref);
        else if (formatted === undefined) richTextIncomplete = true;
      }
      if (fields.get('t') === 'str' && hasEncodedSheetJsEntityText(cell.body)) {
        const content = directXmlChildren(cell.xml, 'c', 2);
        const value = content?.children.find((child) => child.name === 'v');
        const mayContainCache = !content || content.children.some((child) => child.name !== 'f');
        if (value ? hasEncodedSheetJsEntityText(value.body) : mayContainCache) {
          const restored =
            content?.children.length === 1 && value?.fields?.size === 0
              ? encodedEntityRepair(value.body)
              : undefined;
          if (restored) {
            repairs.set(ref, restored);
            continue;
          }
          entityIncomplete = true;
        }
      }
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
  return { repairs, richText, incomplete, entityIncomplete, richTextIncomplete };
}

/** Locate formatted runs and recover simple text from verified workbook parts. */
export function inspectXlsxText(parts: XlsxTextParts) {
  const shared = sharedRepairs(parts.shared);
  let incomplete = parts.incomplete || shared.incomplete;
  let entityIncomplete = parts.entityIncomplete;
  let richTextIncomplete = parts.richTextIncomplete;
  const sheets = new Map<string, NonNullable<ReturnType<typeof inspectTextCells>>>();
  for (const [name, xml] of parts.sheets) {
    const sheet = inspectTextCells(xml, shared.repairs);
    if (sheet) {
      sheets.set(name, sheet);
      incomplete ||= sheet.incomplete;
      entityIncomplete ||= sheet.entityIncomplete;
      richTextIncomplete ||= sheet.richTextIncomplete;
    } else {
      incomplete ||= Boolean(parts.shared) || hasAstralCharacterReference(xml);
      entityIncomplete ||= hasEncodedSheetJsEntityText(xml);
      richTextIncomplete ||= hasRunProperties(xml);
    }
  }
  return { sheets, incomplete, entityIncomplete, richTextIncomplete };
}
