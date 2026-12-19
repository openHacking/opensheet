import type { WorksheetPrintSource } from './xlsx-print.js';
import { printBandNames, type PrintBandName } from './xlsx-print-text.js';
import {
  LIMITS,
  OpenSheetError,
  address,
  parseAddress,
  parseRange,
  sheetSchema,
  type CellStyle,
  type FilterCriterion,
  type Rect,
  type WorkbookFile,
  type WorksheetFilter,
} from '@opensheetjs/core';
import { add } from './report.js';
import type { CompatibilityReport, SheetJSWorkbook } from './types.js';
import type { XlsxValidationSheet, XlsxValidationSource } from './validation-import.js';
import { constantBooleanCall } from './validation-formula.js';
import { isXlsxFilterText, parseXlsxCustomFilter } from './xlsx-filter-values.js';
import { parseXlsxTargets } from './xlsx-targets.js';
import { hasEncodedSheetJsEntityText } from './xlsx-text-entities.js';
import {
  DEFAULT_INDEXED_COLORS,
  resolveStyleColor,
  type ColorPalette,
  type StyleColors,
} from './xlsx-style-colors.js';

const worksheetContentType =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
// SheetJS resolves ZIP paths case-insensitively and accepts a leading slash.
const partName = (name: string) => name.replace(/^\//, '').toLowerCase();

function xmlEncoding(content: Uint8Array): 'utf-8' | 'utf-16le' | 'utf-16be' {
  if (content[0] === 0xff && content[1] === 0xfe) return 'utf-16le';
  if (content[0] === 0xfe && content[1] === 0xff) return 'utf-16be';
  if (content[1] === 0 && content[3] === 0 && content[0] !== 0 && content[2] !== 0)
    return 'utf-16le';
  if (content[0] === 0 && content[2] === 0 && content[1] !== 0 && content[3] !== 0)
    return 'utf-16be';
  return 'utf-8';
}

// SheetJS resolves OOXML escape-shaped strings while parsing XML. The raw text is
// ambiguous: an escape may be intentional or a literal that the parser changes.
function containsEscapeSequence(
  content: Uint8Array,
  budget: { remaining: number },
): boolean | undefined {
  const bomLittle = content[0] === 0xff && content[1] === 0xfe;
  const bomBig = content[0] === 0xfe && content[1] === 0xff;
  const little = xmlEncoding(content) === 'utf-16le';
  const big = xmlEncoding(content) === 'utf-16be';
  const width = little || big ? 2 : 1;
  const unit = (offset: number) =>
    width === 1
      ? content[offset]
      : little
        ? content[offset] | (content[offset + 1] << 8)
        : (content[offset] << 8) | content[offset + 1];
  const hex = (n: number) => (n >= 48 && n <= 57) || (n >= 65 && n <= 70) || (n >= 97 && n <= 102);
  // Numeric XML character references are decoded before SheetJS recognizes
  // _xHHHH_. Limit each reference as well as the total number of candidates.
  let tooLong = false;
  const read = (start: number): { value: number; next: number } | undefined => {
    if (start < 0 || start + width > content.length) return;
    const first = unit(start);
    if (first !== 38 || start + 2 * width > content.length || unit(start + width) !== 35)
      return { value: first, next: start + width };
    let position = start + 2 * width;
    const isHex = unit(position) === 120 || unit(position) === 88;
    if (isHex) position += width;
    let text = '';
    while (position + width <= content.length && unit(position) !== 59) {
      const char = unit(position);
      if (!(isHex ? hex(char) : char >= 48 && char <= 57))
        return { value: first, next: start + width };
      if (text.length >= 20) {
        tooLong = true;
        return;
      }
      text += String.fromCharCode(char);
      position += width;
    }
    if (!text || position + width > content.length) return { value: first, next: start + width };
    return { value: Number.parseInt(text, isHex ? 16 : 10) & 0xffff, next: position + width };
  };
  const startOffset = bomLittle || bomBig ? 2 : 0;
  let underscore = content.indexOf(95, startOffset);
  let ampersand = content.indexOf(38, startOffset);
  while (underscore >= 0 || ampersand >= 0) {
    const offset =
      underscore < 0 ? ampersand : ampersand < 0 ? underscore : Math.min(underscore, ampersand);
    if (offset === underscore) underscore = content.indexOf(95, offset + 1);
    if (offset === ampersand) ampersand = content.indexOf(38, offset + 1);
    if (budget.remaining-- <= 0) return undefined;
    const start = big ? offset - 1 : offset;
    if (start < 0 || (width !== 1 && start % 2 !== 0)) continue;
    let position = start;
    let matches = true;
    for (let i = 0; i < 7; i++) {
      const next = read(position);
      if (tooLong) return undefined;
      if (
        !next ||
        (i === 0 || i === 6
          ? next.value !== 95
          : i === 1
            ? next.value !== 120 && next.value !== 88
            : !hex(next.value))
      ) {
        matches = false;
        break;
      }
      position = next.next;
    }
    if (matches) return true;
  }
  return false;
}

function decodeXml(content: Uint8Array) {
  return new TextDecoder(xmlEncoding(content)).decode(content);
}

export function xmlAttribute(value: string) {
  return value.replace(/&(#x[\da-f]+|#\d+|amp|quot|apos|lt|gt);/gi, (entity, code: string) => {
    if (code[0] === '#') {
      const point = /^#x/i.test(code) ? Number.parseInt(code.slice(2), 16) : Number(code.slice(1));
      return point > 0 && point <= 0x10ffff ? String.fromCodePoint(point) : entity;
    }
    return (
      ({ amp: '&', quot: '"', apos: "'", lt: '<', gt: '>' } as Record<string, string>)[code] ??
      entity
    );
  });
}

export function hasRunProperties(xml: string) {
  return xml.includes('rPr') && /<(?:[\w.-]+:)?rPr(?=[\s/>])/.test(xml);
}

export function hasAstralCharacterReference(xml: string) {
  for (const match of xml.matchAll(/&#(x[\da-fA-F]{5,6}|\d{5,7});/g)) {
    const code = match[1].startsWith('x')
      ? Number.parseInt(match[1].slice(1), 16)
      : Number(match[1]);
    if (code > 0xffff && code <= 0x10ffff) return true;
  }
  return false;
}

function partHasAstralCharacterReference(content: Uint8Array) {
  const decoder = new TextDecoder(xmlEncoding(content));
  const size = 64 * 1024;
  let tail = '';
  for (let start = 0; start < content.byteLength; start += size) {
    const chunk = tail + decoder.decode(content.subarray(start, start + size), { stream: true });
    if (hasAstralCharacterReference(chunk)) return true;
    tail = chunk.slice(-12);
  }
  return hasAstralCharacterReference(tail + decoder.decode());
}

/** Scan markup once, skipping non-element constructs and respecting quoted attributes. */
export function* elementTags(
  xml: string,
  location?: { start: number; end: number },
): Generator<string> {
  let position = 0;
  while (position < xml.length) {
    const start = xml.indexOf('<', position);
    if (start < 0) return;
    let terminator: string | undefined;
    let offset = 0;
    if (xml.startsWith('<!--', start)) {
      terminator = '-->';
      offset = 4;
    } else if (xml.startsWith('<![CDATA[', start)) {
      terminator = ']]>';
      offset = 9;
    } else if (xml.startsWith('<?', start)) {
      terminator = '?>';
      offset = 2;
    }
    if (terminator) {
      const end = xml.indexOf(terminator, start + offset);
      if (end < 0) throw new OpenSheetError('INVALID_ARGUMENT', 'Unterminated XLSX XML markup');
      position = end + terminator.length;
      continue;
    }
    let quote = '';
    let end = start + 1;
    for (; end < xml.length; end++) {
      const char = xml[end];
      if (quote) {
        if (char === quote) quote = '';
      } else if (char === '"' || char === "'") quote = char;
      else if (char === '>') break;
    }
    if (end === xml.length)
      throw new OpenSheetError('INVALID_ARGUMENT', 'Unterminated XLSX XML markup');
    if (location) {
      location.start = start;
      location.end = end + 1;
    }
    yield xml.slice(start, end + 1);
    position = end + 1;
  }
}

function worksheetValidationSources(xml: string, count: number): XlsxValidationSheet | undefined {
  if (count > 1024) return;
  const stack: string[] = [];
  const location = { start: 0, end: 0 };
  const rules: XlsxValidationSource[] = [];
  const formulaCells: XlsxValidationSheet['formulaCells'] = [];
  const formulaRanges: string[] = [];
  let cellTag = '';
  let sheetDataNamespace = false;
  let rowNamespace = false;
  let groups = 0;
  let rootSeen = false;
  let ruleStart = 0;
  for (const tag of elementTags(xml, location)) {
    const match = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
    if (!match) return;
    const [, closing, name] = match;
    if (closing) {
      if (stack.pop() !== name) return;
      if (name === 'dataValidation' && stack.length === 2 && stack[1] === 'dataValidations') {
        const last = rules.at(-1)!;
        // A 255-character inline list can expand when OOXML escapes its text.
        if (location.start - ruleStart <= 2048) last.body = xml.slice(ruleStart, location.start);
      }
      continue;
    }
    const selfClosed = /\/>$/.test(tag);
    if (!rootSeen) {
      rootSeen = true;
      if (
        name !== 'worksheet' ||
        attributes(tag)?.get('xmlns') !==
          'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
      )
        return;
    } else if (!stack.length) return;
    if (name === 'dataValidations' && stack.length === 1) {
      const fields = attributes(tag);
      if (++groups !== 1 || !fields || fields.has('xmlns')) return;
      const declared = fields.get('count');
      if (declared !== undefined && (!/^\d+$/.test(declared) || Number(declared) !== count)) return;
    }
    if (name === 'dataValidation' && stack.length === 2 && stack[1] === 'dataValidations') {
      const fields = attributes(tag);
      if (!fields || fields.has('xmlns')) return;
      rules.push({ fields });
      ruleStart = location.end;
    }
    if (stack.length === 1 && name === 'sheetData') sheetDataNamespace = /\sxmlns\s*=/.test(tag);
    if (stack.length === 2 && stack[1] === 'sheetData' && name === 'row')
      rowNamespace = /\sxmlns\s*=/.test(tag);
    if (stack.length === 3 && stack[1] === 'sheetData' && stack[2] === 'row' && name === 'c')
      cellTag = tag;
    if (name === 'f' || name.endsWith(':f')) {
      // An unverified formula location may be hidden when cellFormula is disabled.
      if (
        name !== 'f' ||
        stack.length !== 4 ||
        stack[1] !== 'sheetData' ||
        stack[2] !== 'row' ||
        stack[3] !== 'c'
      )
        return;
      const cellFields = attributes(cellTag);
      const cell = cellFields?.get('r');
      const formula = attributes(tag);
      if (
        !cell ||
        !/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/i.test(cell) ||
        !formula ||
        formulaCells.length >= 65536
      )
        return;
      // Calc saves Boolean literals as scalar calls. Our writer may leave those calls uncached.
      const scalar =
        !sheetDataNamespace &&
        !rowNamespace &&
        !cellFields?.has('xmlns') &&
        (formula.size === 0 || (formula.size === 1 && formula.get('aca') === 'false'));
      const body =
        scalar && !selfClosed
          ? /^([^<>]{1,32})<\/f\s*>(\s*<\/c\s*>)?/.exec(xml.slice(location.end, location.end + 64))
          : undefined;
      const verified = body && (cellFields?.get('t') === 'b' || body[2] !== undefined);
      formulaCells.push({
        address: cell,
        constant: verified ? constantBooleanCall(body[1]) : undefined,
      });
      const ref = formula.get('ref');
      if (ref !== undefined) {
        if (formulaRanges.length >= 1024 || /\s/.test(ref)) return;
        formulaRanges.push(ref);
      }
    }
    if (!selfClosed) {
      if (stack.length >= 128) return;
      stack.push(name);
    }
  }
  return rootSeen && stack.length === 0 && (groups === 1 || count === 0) && rules.length === count
    ? { rules, formulaCells, formulaRanges }
    : undefined;
}

function declaredWorksheets(xml: string) {
  const paths = new Set<string>();
  for (const tag of elementTags(xml)) {
    const attributes = /^<(?:[\w.-]+:)?Override(?=[\s/>])([^]*)>$/.exec(tag)?.[1];
    if (!attributes) continue;
    const fields = new Map<string, string>();
    const name = /[\w.-]+/y;
    for (let i = 0; i < attributes.length; ) {
      name.lastIndex = i;
      const match = name.exec(attributes);
      if (!match) {
        i++;
        continue;
      }
      i = name.lastIndex;
      while (i < attributes.length && /\s/.test(attributes[i])) i++;
      if (attributes[i] !== '=') continue;
      i++;
      while (i < attributes.length && /\s/.test(attributes[i])) i++;
      const quote = attributes[i];
      if (quote !== '"' && quote !== "'") continue;
      const end = attributes.indexOf(quote, i + 1);
      if (end < 0) throw new OpenSheetError('INVALID_ARGUMENT', 'Unterminated XLSX XML markup');
      fields.set(match[0], xmlAttribute(attributes.slice(i + 1, end)));
      i = end + 1;
    }
    const path = fields.get('PartName');
    if (fields.get('ContentType') === worksheetContentType && path?.startsWith('/')) {
      paths.add(partName(path));
      try {
        paths.add(partName(decodeURI(path)));
      } catch {
        /* Keep the literal path. */
      }
    }
  }
  return paths;
}

type Freeze = { rows: number; columns: number };

// Return no mapping on ambiguity: importing a pane onto the wrong sheet is worse than a warning.
function attributes(tag: string): Map<string, string> | undefined {
  if (tag.length > 16 * 1024) return;
  const head = /^<[\w.:-]+(?=[\s/>])/.exec(tag);
  if (!head) return;
  const fields = new Map<string, string>();
  let position = head[0].length;
  const name = /[\w.:-]+/y;
  while (position < tag.length) {
    while (/\s/.test(tag[position] ?? '')) position++;
    if (tag[position] === '>' || (tag[position] === '/' && tag[position + 1] === '>'))
      return fields;
    name.lastIndex = position;
    const match = name.exec(tag);
    if (!match || fields.has(match[0])) return;
    position += match[0].length;
    while (/\s/.test(tag[position] ?? '')) position++;
    if (tag[position++] !== '=') return;
    while (/\s/.test(tag[position] ?? '')) position++;
    const quote = tag[position++];
    if (quote !== '"' && quote !== "'") return;
    const end = tag.indexOf(quote, position);
    if (end < 0) return;
    fields.set(match[0], xmlAttribute(tag.slice(position, end)));
    position = end + 1;
  }
}

/** Capture only the requested direct children while checking XML nesting. */
export function directXmlChildren(
  xml: string,
  root: string,
  limit: number,
  select: (name: string) => boolean = () => true,
  characterLimit = Infinity,
) {
  const location = { start: 0, end: 0 };
  const stack: string[] = [];
  const children: Array<{
    name: string;
    xml: string;
    fields: Map<string, string> | undefined;
    body: string;
  }> = [];
  let fields: Map<string, string> | undefined;
  let captured = 0;
  let child: { name: string; tag: string; start: number; bodyStart: number } | undefined;
  for (const tag of elementTags(xml, location)) {
    const match = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
    if (!match) return;
    const [, closing, name] = match;
    if (closing) {
      if (stack.pop() !== name) return;
      if (stack.length === 1 && child) {
        captured += location.end - child.start;
        if (captured > characterLimit) return;
        children.push({
          name,
          fields: attributes(child.tag),
          xml: xml.slice(child.start, location.end),
          body: xml.slice(child.bodyStart, location.start),
        });
        child = undefined;
      }
      continue;
    }
    const empty = /\/\s*>$/.test(tag);
    if (!stack.length) {
      if (fields || name !== root) return;
      fields = attributes(tag);
      if (!fields) return;
    }
    if (stack.length === 1 && select(name)) {
      if (children.length >= limit) return;
      if (empty) {
        captured += tag.length;
        if (captured > characterLimit) return;
        children.push({ name, fields: attributes(tag), xml: tag, body: '' });
      } else child = { name, tag, start: location.start, bodyStart: location.end };
    }
    if (!empty) {
      if (stack.length >= 128) return;
      stack.push(name);
    }
  }
  if (fields && !stack.length) return { fields, children };
}

export type ConditionalSources = {
  sheets: Map<string, string[]>;
  styles?: string[];
  colors?: StyleColors;
};

function relationshipTarget(target: string): string | undefined {
  // Match only canonical local paths; encoded or dot-segment paths are left as reported loss.
  if (/[\\:?#%\u0000-\u001f\u007f]/.test(target)) return;
  const path = target.startsWith('/') ? target.slice(1) : `xl/${target}`;
  const parts = path.split('/');
  if (parts.some((component) => !component || component === '.' || component === '..')) return;
  return partName(path);
}

const mainNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

export function rawWorkbookListNames(content: unknown, sheetCount: number) {
  if (!(content instanceof Uint8Array) || content.byteLength > 4 * 1024 * 1024) return;
  const workbook = directXmlChildren(
    decodeXml(content),
    'workbook',
    1,
    (name) => name === 'definedNames',
    1_000_000,
  );
  if (workbook?.fields.get('xmlns') !== mainNamespace || !workbook.children.length) return;
  const names = directXmlChildren(workbook.children[0].xml, 'definedNames', 8192);
  if (!names || names.fields.has('xmlns')) return;
  const result: Array<{ name: string; scope: number | null; ref: string; callable: boolean }> = [];
  for (const { name, fields, body } of names.children) {
    const label = fields?.get('name');
    const local = fields?.get('localSheetId');
    if (
      name !== 'definedName' ||
      !fields ||
      !label ||
      fields.has('xmlns') ||
      body.includes('<') ||
      (local !== undefined && (!/^\d+$/.test(local) || Number(local) >= sheetCount))
    )
      return;
    result.push({
      name: label,
      scope: local === undefined ? null : Number(local),
      ref: xmlAttribute(body),
      callable: ['function', 'vbProcedure', 'xlm'].some((key) => {
        const value = fields.get(key);
        return value !== undefined && value !== '0' && value !== 'false';
      }),
    });
  }
  return result;
}
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';

function rawWorkbookDateSystem(content: unknown): WorkbookFile['dateSystem'] | undefined {
  if (!(content instanceof Uint8Array) || content.byteLength > 4 * 1024 * 1024) return;
  const document = directXmlChildren(
    decodeXml(content),
    'workbook',
    1,
    (name) => name === 'workbookPr',
  );
  if (document?.fields.get('xmlns') !== mainNamespace) return;
  const properties = document.children[0];
  if (
    properties &&
    (!properties.fields || properties.fields.has('xmlns') || properties.body.trim())
  )
    return;
  const mode = properties?.fields?.get('date1904');
  if (mode === '1' || mode === 'true') return '1904';
  if (mode === undefined || mode === '0' || mode === 'false') return '1900';
}

function rawWorkbookSheets(content: Uint8Array): Array<{ name: string; id: string }> | undefined {
  const stack: string[] = [];
  const sheets: Array<{ name: string; id: string }> = [];
  let rootSeen = false;
  let relNamespace: string | undefined;
  for (const tag of elementTags(decodeXml(content))) {
    const node = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
    if (!node) {
      if (tag.startsWith('<!')) return;
      continue;
    }
    const [closing, name] = [node[1] === '/', node[2]];
    if (closing) {
      if (stack.pop() !== name) return;
      continue;
    }
    if (!rootSeen) {
      rootSeen = true;
      const root = attributes(tag);
      if (name !== 'workbook' || root?.get('xmlns') !== mainNamespace) return;
      relNamespace = root.get('xmlns:r');
    } else if (!stack.length) return;
    if (name === 'sheets' && stack.length === 1 && stack[0] === 'workbook') {
      const fields = attributes(tag);
      if (!fields || (fields.has('xmlns') && fields.get('xmlns') !== mainNamespace)) return;
    }
    if (
      name === 'sheet' &&
      stack.length === 2 &&
      stack[0] === 'workbook' &&
      stack[1] === 'sheets'
    ) {
      const fields = attributes(tag);
      if (
        !fields ||
        (fields.has('xmlns') && fields.get('xmlns') !== mainNamespace) ||
        (fields.get('xmlns:r') ?? relNamespace) !== relationshipNamespace
      )
        return;
      const sheetName = fields.get('name'),
        id = fields.get('r:id');
      if (!sheetName || !id) return;
      sheets.push({ name: sheetName, id });
      if (sheets.length > LIMITS.sheets) return;
    }
    if (!/\/\s*>$/.test(tag)) {
      if (stack.length >= 128) return;
      stack.push(name);
    }
  }
  if (!rootSeen || stack.length) return;
  return sheets;
}

function worksheetMappings(
  parts: Map<string, { content?: Uint8Array } | undefined>,
  names: string[],
  sheets: any,
): Map<string, string> {
  const output = new Map<string, string>();
  if (!Array.isArray(sheets) || sheets.length !== names.length) return output;
  const workbook = parts.get('xl/workbook.xml')?.content;
  if (!(workbook instanceof Uint8Array) || workbook.byteLength > 4 * 1024 * 1024) return output;
  const rawSheets = rawWorkbookSheets(workbook);
  if (
    !rawSheets ||
    rawSheets.length !== names.length ||
    rawSheets.some(
      (sheet, i) =>
        sheet.name !== names[i] || sheets[i]?.name !== sheet.name || sheets[i]?.id !== sheet.id,
    )
  )
    return output;
  const rels = parts.get('xl/_rels/workbook.xml.rels')?.content;
  if (!(rels instanceof Uint8Array) || rels.byteLength > 4 * 1024 * 1024) return output;
  const links = new Map<string, string>();
  const duplicates = new Set<string>();
  const seenIds = new Set<string>();
  let rootSeen = false;
  const stack: string[] = [];
  for (const tag of elementTags(decodeXml(rels))) {
    const node = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
    if (!node) {
      if (tag.startsWith('<!')) return output;
      continue;
    }
    if (node[1]) {
      if (stack.pop() !== node[2]) return output;
      continue;
    }
    if (!rootSeen) {
      rootSeen = true;
      if (
        node[2] !== 'Relationships' ||
        attributes(tag)?.get('xmlns') !== packageRelationshipNamespace
      )
        return output;
    } else if (!stack.length) return output;
    const isRelationship =
      node[2] === 'Relationship' && stack.length === 1 && stack[0] === 'Relationships';
    if (!/\/\s*>$/.test(tag)) {
      if (stack.length >= 128) return output;
      stack.push(node[2]);
    }
    if (!isRelationship) continue;
    const fields = attributes(tag);
    if (!fields) return output;
    if (fields.has('xmlns') && fields.get('xmlns') !== packageRelationshipNamespace) return output;
    const id = fields?.get('Id'),
      target = fields?.get('Target');
    if (id && seenIds.has(id)) duplicates.add(id);
    else if (id) seenIds.add(id);
    if (
      !id ||
      !target ||
      (fields?.has('TargetMode') && fields.get('TargetMode') !== 'Internal') ||
      fields?.get('Type') !==
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
    )
      continue;
    const path = relationshipTarget(target);
    if (!path) continue;
    if (links.has(id)) duplicates.add(id);
    else links.set(id, path);
  }
  if (!rootSeen || stack.length) return output;
  const pathOwners = new Map<string, string[]>();
  for (let i = 0; i < names.length; i++) {
    const sheet = sheets[i];
    if (
      !sheet ||
      sheet.name !== names[i] ||
      typeof sheet.id !== 'string' ||
      duplicates.has(sheet.id)
    )
      continue;
    const path = links.get(sheet.id);
    if (!path) continue;
    const owners = pathOwners.get(path) ?? [];
    owners.push(names[i]);
    pathOwners.set(path, owners);
  }
  for (const [path, owners] of pathOwners) if (owners.length === 1) output.set(path, owners[0]);
  return output;
}

/** Return only unambiguous raw external hyperlink relationships within a bounded scan. */
export function rawHyperlinkTargets(
  files: SheetJSWorkbook['files'],
  names: string[],
  sheets: unknown,
  includeAscii = false,
): Map<
  string,
  {
    links: Map<string, { target: string; byteDecoded: string }>;
    cells: Map<string, { id: string; ref: string; location?: string }>;
  }
> {
  const output = new Map<
    string,
    {
      links: Map<string, { target: string; byteDecoded: string }>;
      cells: Map<string, { id: string; ref: string; location?: string }>;
    }
  >();
  if (!files) return output;
  const parts = new Map<string, { content?: Uint8Array }>();
  for (const [name, part] of Object.entries(files)) {
    const path = partName(name);
    if (parts.has(path)) return new Map();
    parts.set(path, part);
  }
  const mappings = worksheetMappings(parts, names, sheets);
  let totalBytes = 0;
  let totalRelations = 0;
  let totalCells = 0;
  for (const [path, name] of mappings) {
    const slash = path.lastIndexOf('/');
    const relationshipPath = `${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`;
    const content = parts.get(relationshipPath)?.content;
    if (!(content instanceof Uint8Array)) continue;
    totalBytes += content.byteLength;
    if (content.byteLength > 4 * 1024 * 1024 || totalBytes > 16 * 1024 * 1024) return new Map();
    const links = new Map<string, { target: string; byteDecoded: string }>();
    const seen = new Set<string>();
    const duplicate = new Set<string>();
    const stack: string[] = [];
    let rootSeen = false;
    try {
      const xml = new TextDecoder(xmlEncoding(content), { fatal: true }).decode(content);
      for (const tag of elementTags(xml)) {
        const node = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
        if (!node) {
          if (tag.startsWith('<!')) return new Map();
          continue;
        }
        if (node[1]) {
          if (stack.pop() !== node[2]) return new Map();
          continue;
        }
        if (!rootSeen) {
          rootSeen = true;
          if (
            node[2] !== 'Relationships' ||
            attributes(tag)?.get('xmlns') !== packageRelationshipNamespace
          )
            return new Map();
        } else if (!stack.length) return new Map();
        const relationship =
          node[2] === 'Relationship' && stack.length === 1 && stack[0] === 'Relationships';
        if (rootSeen && stack.length && !relationship) return new Map();
        if (!/\/\s*>$/.test(tag)) {
          if (stack.length >= 128) return new Map();
          stack.push(node[2]);
        }
        if (!relationship) continue;
        if (++totalRelations > 20000) return new Map();
        const fields = attributes(tag);
        if (
          !fields ||
          (fields.has('xmlns') && fields.get('xmlns') !== packageRelationshipNamespace)
        )
          return new Map();
        const id = fields.get('Id');
        if (!id) return new Map();
        if (seen.has(id)) duplicate.add(id);
        else seen.add(id);
        const target = fields.get('Target');
        if (
          target &&
          target.length <= 4096 &&
          (includeAscii || /[^\x00-\x7f]/.test(target)) &&
          !/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(target) &&
          fields.get('Type') === `${relationshipNamespace}/hyperlink` &&
          fields.get('TargetMode') === 'External'
        ) {
          const bytes = new TextEncoder().encode(target);
          let byteDecoded = '';
          for (let offset = 0; offset < bytes.length; offset += 8192)
            byteDecoded += String.fromCharCode(...bytes.subarray(offset, offset + 8192));
          links.set(id, { target, byteDecoded });
        }
      }
      if (!rootSeen || stack.length) return new Map();
    } catch {
      return new Map();
    }
    for (const id of duplicate) links.delete(id);
    if (!links.size) continue;
    const worksheet = parts.get(path)?.content;
    if (!(worksheet instanceof Uint8Array)) continue;
    totalBytes += worksheet.byteLength;
    if (worksheet.byteLength > 4 * 1024 * 1024 || totalBytes > 16 * 1024 * 1024) return new Map();
    const cells = new Map<string, { id: string; ref: string; location?: string }>();
    const duplicateCells = new Set<string>();
    const tree: string[] = [];
    let worksheetRoot = false;
    let hyperlinkContainer = false;
    let rootRelationshipNamespace: string | undefined;
    let containerRelationshipNamespace: string | undefined;
    try {
      const xml = new TextDecoder(xmlEncoding(worksheet), { fatal: true }).decode(worksheet);
      for (const tag of elementTags(xml)) {
        const node = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
        if (!node) {
          if (tag.startsWith('<!')) return new Map();
          continue;
        }
        if (node[1]) {
          if (tree.pop() !== node[2]) return new Map();
          continue;
        }
        if (!worksheetRoot) {
          worksheetRoot = true;
          const fields = attributes(tag);
          if (
            node[2] !== 'worksheet' ||
            fields?.get('xmlns') !== mainNamespace ||
            (fields.has('xmlns:r') && fields.get('xmlns:r') !== relationshipNamespace)
          )
            return new Map();
          rootRelationshipNamespace = fields.get('xmlns:r');
        } else if (!tree.length) return new Map();
        if (node[2] === 'hyperlinks') {
          const fields = attributes(tag);
          if (
            tree.length !== 1 ||
            tree[0] !== 'worksheet' ||
            hyperlinkContainer ||
            !fields ||
            (fields.has('xmlns') && fields.get('xmlns') !== mainNamespace) ||
            (fields.has('xmlns:r') && fields.get('xmlns:r') !== relationshipNamespace)
          )
            return new Map();
          hyperlinkContainer = true;
          containerRelationshipNamespace = fields.get('xmlns:r') ?? rootRelationshipNamespace;
        }
        if (node[2] === 'hyperlink') {
          const fields = attributes(tag);
          if (
            tree.length !== 2 ||
            tree[0] !== 'worksheet' ||
            tree[1] !== 'hyperlinks' ||
            !fields ||
            (fields.has('xmlns') && fields.get('xmlns') !== mainNamespace) ||
            (fields.has('xmlns:r') && fields.get('xmlns:r') !== relationshipNamespace) ||
            (fields.has('r:id') &&
              (fields.get('xmlns:r') ?? containerRelationshipNamespace) !== relationshipNamespace)
          )
            return new Map();
          if (++totalRelations > 20000) return new Map();
          const ref = fields.get('ref');
          if (!ref || !/^[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?$/.test(ref)) return new Map();
          const range = parseRange(ref);
          const endpoints = ref.split(':');
          if (
            endpoints[0] !== address(range.startRow, range.startColumn) ||
            (endpoints[1] !== undefined &&
              endpoints[1] !== address(range.endRow - 1, range.endColumn - 1))
          )
            return new Map();
          const size = (range.endRow - range.startRow) * (range.endColumn - range.startColumn);
          // Bound total expansion, including overlapping and non-external hyperlinks.
          totalCells += size;
          if (totalCells > 16384) return new Map();
          for (let row = range.startRow; row < range.endRow; row++) {
            for (let column = range.startColumn; column < range.endColumn; column++) {
              const cell = address(row, column);
              if (cells.has(cell)) duplicateCells.add(cell);
              else
                cells.set(cell, {
                  id: fields.get('r:id') ?? '',
                  ref,
                  ...(fields.has('location') ? { location: fields.get('location')! } : {}),
                });
            }
          }
        }
        if (!/\/\s*>$/.test(tag)) {
          if (tree.length >= 128) return new Map();
          tree.push(node[2]);
        }
      }
      if (!worksheetRoot || tree.length) return new Map();
    } catch {
      return new Map();
    }
    for (const ref of duplicateCells) cells.delete(ref);
    output.set(name, { links, cells });
  }
  return output;
}

/** Verify generated workbook relationships before patching a worksheet part. */
export function generatedWorksheetPaths(
  files: SheetJSWorkbook['files'],
  names: string[],
): Map<string, string> {
  const parts = new Map<string, { content?: Uint8Array }>();
  for (const [name, part] of Object.entries(files ?? {})) {
    const path = partName(name);
    if (parts.has(path)) throw new OpenSheetError('INVALID_ARGUMENT', 'Ambiguous XLSX part names');
    parts.set(path, part);
  }
  const workbook = parts.get('xl/workbook.xml')?.content;
  if (!(workbook instanceof Uint8Array) || workbook.byteLength > 4 * 1024 * 1024)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid generated XLSX workbook');
  const sheets = rawWorkbookSheets(workbook);
  if (!sheets) throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid generated XLSX worksheets');
  const mapping = worksheetMappings(parts, names, sheets);
  if (mapping.size !== names.length)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Ambiguous generated XLSX worksheet mapping');
  return mapping;
}

function workbookPartRelationship(content: unknown, type: 'styles' | 'sharedStrings' | 'theme') {
  if (!(content instanceof Uint8Array) || content.byteLength > 4 * 1024 * 1024) return;
  const document = directXmlChildren(decodeXml(content), 'Relationships', 4096);
  if (document?.fields.get('xmlns') !== packageRelationshipNamespace) return;
  const relationships = document.children;
  if (
    relationships.some(
      ({ name, fields }) => name !== 'Relationship' || !fields || fields.has('xmlns'),
    )
  )
    return;
  const candidates = relationships.filter(
    ({ fields }) => fields?.get('Type') === `${relationshipNamespace}/${type}`,
  );
  if (candidates.length !== 1) return;
  const fields = candidates[0].fields!;
  const id = fields.get('Id');
  const target = fields.get('Target');
  const mode = fields.get('TargetMode');
  if (
    id &&
    target &&
    (!mode || mode === 'Internal') &&
    relationships.filter(({ fields }) => fields?.get('Id') === id).length === 1
  )
    return relationshipTarget(target);
}

/** Resolve the generated workbook's local styles relationship before adding DXFs. */
export function generatedStylesPath(files: NonNullable<SheetJSWorkbook['files']>) {
  const path = workbookPartRelationship(files['xl/_rels/workbook.xml.rels']?.content, 'styles');
  if (path && Object.hasOwn(files, path)) return path;
  throw new OpenSheetError('INVALID_ARGUMENT', 'Ambiguous generated XLSX styles relationship');
}

function hasPartContentType(manifest: string, path: string, type: string) {
  const contentTypes = directXmlChildren(manifest, 'Types', 4096, (name) => name === 'Override');
  if (
    contentTypes?.fields.get('xmlns') !==
    'http://schemas.openxmlformats.org/package/2006/content-types'
  )
    return;
  const types = contentTypes.children
    .map(({ fields }) => fields)
    .filter((fields) => partName(fields?.get('PartName') ?? '') === path);
  return types.length === 1 && types[0]?.get('ContentType') === type;
}

function rawStylesXml(parts: Map<string, { content?: Uint8Array } | undefined>, manifest: string) {
  const path = workbookPartRelationship(parts.get('xl/_rels/workbook.xml.rels')?.content, 'styles');
  if (
    !path ||
    !hasPartContentType(
      manifest,
      path,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
    )
  )
    return;
  const content = parts.get(path)?.content;
  if (!(content instanceof Uint8Array) || content.byteLength > 4 * 1024 * 1024) return;
  return decodeXml(content);
}

function rawIndexedColors(xml: string): ColorPalette | undefined {
  const sheet = directXmlChildren(
    xml,
    'styleSheet',
    1,
    (name) => name === 'colors' || name.endsWith(':colors'),
  );
  if (sheet?.fields.get('xmlns') !== mainNamespace) return;
  const colors = sheet.children[0];
  if (!colors) return DEFAULT_INDEXED_COLORS;
  if (colors.name !== 'colors') return;
  const container = directXmlChildren(colors.xml, 'colors', 2);
  if (
    !container ||
    container.fields.size ||
    container.children.some(
      ({ name, fields }) =>
        !['indexedColors', 'mruColors'].includes(name) || !fields || fields.has('xmlns'),
    ) ||
    new Set(container.children.map(({ name }) => name)).size !== container.children.length
  )
    return;
  const indexed = container.children.find(({ name }) => name === 'indexedColors');
  if (!indexed) return DEFAULT_INDEXED_COLORS;
  const palette = directXmlChildren(indexed.xml, 'indexedColors', DEFAULT_INDEXED_COLORS.length);
  if (!palette || palette.fields.size) return;
  let offset = 0;
  for (const child of palette.children) {
    const start = indexed.body.indexOf(child.xml, offset);
    if (child.name !== 'rgbColor' || start < 0 || indexed.body.slice(offset, start).trim()) return;
    offset = start + child.xml.length;
  }
  if (indexed.body.slice(offset).trim()) return;
  // A partial custom table supplies only its own entries. The implied palette
  // applies only in the absence of an indexedColors element.
  // The standard legacy palette uses a zero high byte. Other alpha
  // encodings of custom entries lack consistent reader behavior.
  return palette.children.map(({ fields, body }) => {
    const argb = fields?.get('rgb');
    if (fields?.size === 1 && argb && /^00[\da-f]{6}$/i.test(argb) && !body.trim())
      return `#${argb.slice(2).toLowerCase()}`;
  });
}

function rawThemeColors(
  parts: Map<string, { content?: Uint8Array } | undefined>,
  manifest: string,
): ColorPalette | undefined {
  const path = workbookPartRelationship(parts.get('xl/_rels/workbook.xml.rels')?.content, 'theme');
  if (
    !path ||
    !hasPartContentType(manifest, path, 'application/vnd.openxmlformats-officedocument.theme+xml')
  )
    return;
  const content = parts.get(path)?.content;
  if (!(content instanceof Uint8Array) || content.byteLength > 1024 * 1024) return;
  const xml = decodeXml(content);
  const tag = elementTags(xml).next().value;
  if (!tag) return;
  const match = /^<([\w.-]+:)?theme(?=[\s/>])/.exec(tag);
  if (!match) return;
  const prefix = match[1] ?? '';
  const binding = prefix ? `xmlns:${prefix.slice(0, -1)}` : 'xmlns';
  const name = (local: string) => prefix + local;
  const root = directXmlChildren(xml, name('theme'), 1, (tag) => tag === name('themeElements'));
  if (root?.fields.get(binding) !== 'http://schemas.openxmlformats.org/drawingml/2006/main') return;
  const elements = root.children[0];
  if (!elements?.fields || elements.fields.has(binding)) return;
  const contents = directXmlChildren(
    elements.xml,
    name('themeElements'),
    1,
    (tag) => tag === name('clrScheme'),
  );
  const scheme = contents?.children[0];
  if (!scheme?.fields || scheme.fields.has(binding)) return;
  const palette = directXmlChildren(scheme.xml, name('clrScheme'), 13);
  if (
    !palette ||
    new Set(palette.children.map(({ name }) => name)).size !== palette.children.length
  )
    return;
  // Spreadsheet color indices are semantic slots, not the order of the XML children.
  return [
    'lt1',
    'dk1',
    'lt2',
    'dk2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
  ].map((slot) => {
    const element = palette.children.find((child) => child.name === name(slot));
    if (!element || element.fields?.size !== 0) return;
    const color = directXmlChildren(element.xml, name(slot), 1)?.children[0];
    if (!color?.fields || color.body.trim() || element.body.trim() !== color.xml) return;
    const value =
      color.name === name('srgbClr') && color.fields.size === 1
        ? color.fields.get('val')
        : color.name === name('sysClr') && color.fields.size === 2 && color.fields.has('val')
          ? color.fields.get('lastClr')
          : undefined;
    if (value && /^[a-f0-9]{6}$/i.test(value)) return `#${value.toLowerCase()}`;
  });
}

function rawDifferentialFormats(xml: string) {
  const styleSheet = directXmlChildren(xml, 'styleSheet', 1, (name) => name === 'dxfs');
  if (styleSheet?.fields.get('xmlns') !== mainNamespace || styleSheet.children.length !== 1) return;
  const table = directXmlChildren(styleSheet.children[0].xml, 'dxfs', 1024 * LIMITS.sheets);
  if (
    !table ||
    [...table.fields.keys()].some((key) => key !== 'count') ||
    (table.fields.has('count') && table.fields.get('count') !== String(table.children.length)) ||
    table.children.some((entry) => entry.name !== 'dxf')
  )
    return;
  return table.children.map(({ xml }) => xml);
}

const nonVisual = new Set(['numFmtId', 'applyNumberFormat']);
const zeroDefaults = new Set(['fontId', 'fillId', 'borderId', 'xfId']);
const applyFlags = new Set([
  'applyFont',
  'applyFill',
  'applyBorder',
  'applyAlignment',
  'applyProtection',
]);
const neutralAlignment: Record<string, string[]> = {
  horizontal: ['general'],
  vertical: ['bottom'],
  textRotation: ['0'],
  wrapText: ['false', '0'],
  shrinkToFit: ['false', '0'],
  indent: ['0'],
  relativeIndent: ['0'],
  justifyLastLine: ['false', '0'],
  readingOrder: ['0'],
};

// The native border is the renderer's uniform one-pixel outline.
export const XLSX_DIRECT_BORDER_RGB = 'FF8CA098';
export const XLSX_BORDER_EDGES = ['left', 'right', 'top', 'bottom'] as const;
type StyleFlags = {
  visual: boolean;
  number: boolean;
  style?: CellStyle;
  borderApproximation: boolean;
  fixedColors: boolean;
  namedStyle?: boolean;
};

type CellFormat = NonNullable<ReturnType<typeof directXmlChildren>>;

const namedVisualGroups = [
  ['fontId', 'applyFont'],
  ['fillId', 'applyFill'],
  ['borderId', 'applyBorder'],
] as const;

function namedCellFormats(styles: CellFormat['children'], bases: CellFormat['children']) {
  const formats = new Map<string, CellFormat>();
  const names = new Set<string>();
  for (const { name, fields, body } of styles) {
    const label = fields?.get('name')?.toLowerCase();
    const id = fields?.get('xfId');
    if (
      name !== 'cellStyle' ||
      !fields ||
      !label ||
      !id ||
      !/^(?:0|[1-9]\d{0,9})$/.test(id) ||
      names.has(label) ||
      formats.has(id) ||
      fields.has('xmlns') ||
      body.trim()
    )
      return;
    const base = bases[Number(id)];
    const format = base && directXmlChildren(base.xml, 'xf', 2);
    if (
      !format ||
      format.fields.has('xmlns') ||
      format.fields.has('xfId') ||
      format.children.some(
        ({ name, fields, body }) =>
          !['alignment', 'protection'].includes(name) ||
          !fields ||
          fields.has('xmlns') ||
          !!body.trim(),
      ) ||
      new Set(format.children.map(({ name }) => name)).size !== format.children.length
    )
      return;
    names.add(label);
    formats.set(id, format);
  }
  return formats;
}

function namedFormatFields(xf: CellFormat, base: CellFormat) {
  const fields = new Map(xf.fields);
  let partial = false;
  const disabled = (value?: string) => value === '0' || value === 'false';
  for (const [key, apply] of namedVisualGroups) {
    const direct = fields.get(key);
    const master = base.fields.get(key) ?? '0';
    const baseFlag = base.fields.get(apply);
    const directFlag = fields.get(apply);
    if (direct === undefined || disabled(directFlag)) {
      if (
        (baseFlag !== undefined && !['0', '1', 'false', 'true'].includes(baseFlag)) ||
        (direct !== undefined && direct !== master) ||
        (direct === undefined && directFlag !== undefined && !disabled(directFlag))
      ) {
        fields.delete(key);
        partial = true;
      } else {
        fields.set(key, disabled(baseFlag) ? '0' : master);
        fields.delete(apply);
      }
    }
  }
  // The existing parser supplies number formats from the cell record. Sparse
  // or contradictory entries can also affect dates and cannot be flattened here.
  const number = fields.get('numFmtId');
  const masterNumber = base.fields.get('numFmtId') ?? '0';
  const numberFlag = fields.get('applyNumberFormat');
  partial ||=
    (number === undefined && masterNumber !== '0') ||
    (disabled(numberFlag) && number !== undefined && number !== masterNumber) ||
    (numberFlag !== undefined && !['0', '1', 'false', 'true'].includes(numberFlag));
  const masterAlignment = base.children.find(({ name }) => name === 'alignment');
  const alignment = xf.children.find(({ name }) => name === 'alignment');
  const formatMatches = alignment?.xml === masterAlignment?.xml;
  if (!formatMatches && (!alignment || disabled(fields.get('applyAlignment')))) partial = true;
  if (formatMatches && alignment && disabled(fields.get('applyAlignment'))) {
    if ([undefined, '1', 'true'].includes(base.fields.get('applyAlignment')))
      fields.delete('applyAlignment');
    else partial = true;
  }
  const protection = base.children.find(({ name }) => name === 'protection');
  if (protection && !['1', 'true'].includes(fields.get('applyProtection') ?? ''))
    partial ||= [...(protection.fields ?? [])].some(
      ([key, value]) =>
        !(key === 'locked' && ['1', 'true'].includes(value)) &&
        !(key === 'hidden' && disabled(value)),
    );
  return { fields, partial };
}

function simpleBorder(xml: string, palette: StyleColors) {
  const border = directXmlChildren(xml, 'border', 7);
  if (
    !border ||
    [...border.fields].some(
      ([key, value]) =>
        !(
          (key === 'outline' && ['1', 'true'].includes(value)) ||
          (['diagonalUp', 'diagonalDown'].includes(key) && ['0', 'false'].includes(value))
        ),
    ) ||
    new Set(border.children.map(({ name }) => name)).size !== border.children.length
  )
    return;
  const colors: string[] = [];
  let fixed = false;
  for (const child of border.children) {
    if (!XLSX_BORDER_EDGES.some((edge) => edge === child.name)) {
      if (
        !['diagonal', 'horizontal', 'vertical'].includes(child.name) ||
        !child.fields ||
        child.fields.size ||
        child.body.trim()
      )
        return;
      continue;
    }
    const side = directXmlChildren(child.xml, child.name, 1);
    if (side?.fields.size !== 1 || side.fields.get('style') !== 'thin') return;
    const color = side.children[0];
    if (child.body.trim() !== (color?.xml ?? '')) return;
    if (!color) {
      colors.push('automatic');
      continue;
    }
    if (color.name !== 'color' || color.body.trim() || !color.fields) return;
    const resolved = resolveStyleColor(color.fields, palette);
    const rgb = color.fields.get('rgb');
    if (resolved) {
      colors.push(`FF${resolved.rgb.slice(1).toUpperCase()}`);
      fixed ||= resolved.fixed;
    } else if (color.fields.size === 1 && rgb && /^[\da-f]{8}$/i.test(rgb))
      colors.push(rgb.toUpperCase());
    else if (
      color.fields.size === 1 &&
      (['1', 'true'].includes(color.fields.get('auto') ?? '') ||
        color.fields.get('indexed') === '64')
    )
      colors.push('automatic');
    else return;
  }
  if (colors.length !== XLSX_BORDER_EDGES.length || colors.some((color) => color !== colors[0]))
    return;
  const [color] = colors;
  const approximate = !color.startsWith('FF');
  return {
    rgb:
      !approximate && color !== XLSX_DIRECT_BORDER_RGB
        ? `#${color.slice(2).toLowerCase()}`
        : undefined,
    approximate,
    fixed,
  };
}

function baseFont(
  xml: string,
  baseline: Map<string, string>,
  style: CellStyle,
  colors: StyleColors,
) {
  const font = directXmlChildren(xml, 'font', 32);
  if (
    !font ||
    font.fields.size ||
    new Set(font.children.map(({ name }) => name)).size !== font.children.length
  )
    return { complete: false, fixedColors: false };
  let complete = true;
  let fixedColors = false;
  for (const { name, fields, body, xml } of font.children) {
    if (baseline.get(name) === xml) continue;
    const value = fields?.get('val');
    if (!fields || body.trim()) complete = false;
    else if (name === 'color') {
      const color = resolveStyleColor(fields, colors);
      if (color) {
        style.color = color.rgb;
        fixedColors ||= color.fixed;
      } else complete = false;
    } else if (fields.size !== Number(fields.has('val'))) complete = false;
    else if (name === 'b' || name === 'i' || name === 'strike') {
      if (value === undefined || ['0', '1', 'false', 'true'].includes(value))
        style[name === 'b' ? 'bold' : name === 'i' ? 'italic' : 'strike'] =
          value !== '0' && value !== 'false';
      else complete = false;
    } else if (name === 'u' && (value === undefined || value === 'single' || value === 'none'))
      style.underline = value !== 'none';
    else if (name === 'sz' && value && /^\d+(?:\.\d+)?$/.test(value)) {
      const pixels = (Number(value) * 96) / 72;
      if (pixels >= 8 && pixels <= 72) style.fontSize = pixels;
      else complete = false;
    } else complete = false;
  }
  return { complete: complete && font.children.length > 0, fixedColors };
}

function baseSolidFill(xml: string, palette: StyleColors) {
  const fill = directXmlChildren(xml, 'fill', 1);
  if (!fill || fill.fields.size || fill.children.length !== 1) return;
  const pattern = directXmlChildren(fill.children[0].xml, 'patternFill', 2);
  if (pattern?.fields.size !== 1 || pattern.fields.get('patternType') !== 'solid') return;
  const colors = pattern.children;
  if (
    new Set(colors.map(({ name }) => name)).size !== colors.length ||
    colors.some(
      ({ name, fields, body }) =>
        (name !== 'fgColor' && name !== 'bgColor') || !fields || fields.has('xmlns') || body.trim(),
    )
  )
    return;
  return resolveStyleColor(colors.find(({ name }) => name === 'fgColor')?.fields, palette);
}

function rawCellFormats(xml: string, colors: StyleColors): StyleFlags[] | undefined {
  const root = directXmlChildren(xml, 'styleSheet', 7, (name) =>
    ['cellXfs', 'cellStyleXfs', 'cellStyles', 'numFmts', 'fonts', 'fills', 'borders'].includes(
      name,
    ),
  );
  if (
    root?.fields.get('xmlns') !== mainNamespace ||
    new Set(root.children.map(({ name }) => name)).size !== root.children.length
  )
    return;
  const children = (name: string) => {
    const group = root.children.find((entry) => entry.name === name);
    if (!group) return [];
    const table = directXmlChildren(group.xml, name, 65536);
    if (
      !table ||
      [...table.fields.keys()].some((key) => key !== 'count') ||
      (table.fields.has('count') && table.fields.get('count') !== String(table.children.length))
    )
      return;
    return table.children;
  };
  const entries = children('cellXfs');
  const bases = children('cellStyleXfs');
  const names = children('cellStyles');
  const named = names && bases && namedCellFormats(names, bases);
  const formats = children('numFmts');
  const fonts = children('fonts');
  const fills = children('fills');
  const borders = children('borders');
  const baselineFont =
    fonts?.[0]?.name === 'font' ? directXmlChildren(fonts[0].xml, 'font', 32) : undefined;
  const defaultFontFields = new Map(
    baselineFont?.fields.size === 0
      ? baselineFont.children.map(({ name, xml }) => [name, xml])
      : [],
  );
  if (baselineFont && defaultFontFields.size !== baselineFont.children.length)
    defaultFontFields.clear();
  const fontStyles = new Map<
    number,
    { style: CellStyle; complete: boolean; fixedColors: boolean }
  >();
  const fillColors = new Map<number, ReturnType<typeof baseSolidFill>>();
  const borderProfiles = new Map<number, ReturnType<typeof simpleBorder>>();
  if (!entries?.length || !bases || !formats) return;
  const general = new Set(['0']);
  for (const { name, fields } of formats) {
    if (name !== 'numFmt' || !fields || fields.has('xmlns')) return;
    const id = fields.get('numFmtId');
    if (id && fields.get('formatCode') === 'General') general.add(id);
  }
  const classify = (entry: (typeof entries)[number], restore = false): StyleFlags | undefined => {
    const xf = directXmlChildren(entry.xml, 'xf', 4);
    if (!xf || xf.fields.has('xmlns')) return;
    const style: CellStyle = {};
    let borderApproximation = false;
    let fixedColors = false;
    const unique = new Set(xf.children.map(({ name }) => name)).size === xf.children.length;
    const validFlags = [...applyFlags].every(
      (flag) => !xf.fields.has(flag) || ['0', '1', 'false', 'true'].includes(xf.fields.get(flag)!),
    );
    const styleId = xf.fields.get('xfId') ?? '0';
    const master = styleId !== '0' && restore && unique && validFlags && named?.get(styleId);
    const resolved = master ? namedFormatFields(xf, master) : undefined;
    const formatFields = resolved?.fields ?? xf.fields;
    const active = (flag: string) => !['0', 'false'].includes(formatFields.get(flag) ?? '');
    const canRestore = restore && unique && validFlags && (styleId === '0' || !!master);
    const visual = [...formatFields]
      .map(([key, value]) => {
        if (nonVisual.has(key) || applyFlags.has(key)) return false;
        if (['quotePrefix', 'pivotButton'].includes(key)) return value !== '0' && value !== 'false';
        if (!zeroDefaults.has(key)) return true;
        const apply = {
          fontId: 'applyFont',
          fillId: 'applyFill',
          borderId: 'applyBorder',
        } as Record<string, string>;
        if (value === '0' || (key === 'xfId' && master) || !active(apply[key])) return false;
        if (canRestore && /^[1-9][0-9]{0,9}$/.test(value)) {
          const index = Number(value);
          if (key === 'fontId') {
            let result = fontStyles.get(index);
            if (!result) {
              const font = fonts?.[index];
              const fields: CellStyle = {};
              result = {
                style: fields,
                ...(font?.name === 'font'
                  ? baseFont(font.xml, defaultFontFields, fields, colors)
                  : { complete: false, fixedColors: false }),
              };
              fontStyles.set(index, result);
            }
            Object.assign(style, result.style);
            fixedColors ||= result.fixedColors;
            return !result.complete;
          } else if (key === 'fillId') {
            if (!fillColors.has(index)) {
              const fill = fills?.[index];
              fillColors.set(
                index,
                fill?.name === 'fill' ? baseSolidFill(fill.xml, colors) : undefined,
              );
            }
            const color = fillColors.get(index);
            if (color) {
              style.background = color.rgb;
              fixedColors ||= color.fixed;
              return false;
            }
          } else if (key === 'borderId') {
            if (!borderProfiles.has(index)) {
              const border = borders?.[index];
              borderProfiles.set(
                index,
                border?.name === 'border' ? simpleBorder(border.xml, colors) : undefined,
              );
            }
            const profile = borderProfiles.get(index);
            if (profile) {
              style.border = true;
              if (profile.rgb) style.borderColor = profile.rgb;
              borderApproximation = profile.approximate;
              fixedColors ||= profile.fixed;
              return false;
            }
          }
        }
        return true;
      })
      .some(Boolean);
    let other = false;
    for (const { name, fields, body } of xf.children) {
      if (name === 'alignment' && fields && !fields.has('xmlns') && !body.trim()) {
        for (const [key, value] of fields) {
          if (
            canRestore &&
            active('applyAlignment') &&
            key === 'horizontal' &&
            (value === 'left' || value === 'center' || value === 'right')
          )
            style.align = value;
          else if (
            canRestore &&
            active('applyAlignment') &&
            key === 'vertical' &&
            (value === 'top' || value === 'center' || value === 'bottom')
          )
            style.verticalAlign = value === 'center' ? 'middle' : value;
          else if (
            canRestore &&
            active('applyAlignment') &&
            key === 'wrapText' &&
            ['1', 'true', '0', 'false'].includes(value)
          ) {
            if (value === '1' || value === 'true') style.wrap = true;
          } else if (
            !Object.hasOwn(neutralAlignment, key) ||
            !neutralAlignment[key].includes(value)
          )
            other = true;
        }
        continue;
      }
      if (!fields || body.trim()) other = true;
      else if (name === 'protection')
        other ||= [...fields].some(
          ([key, value]) =>
            !(
              (key === 'locked' && ['1', 'true'].includes(value)) ||
              (key === 'hidden' && ['0', 'false'].includes(value))
            ),
        );
      else other = true;
    }
    return {
      visual: visual || other || !unique || !validFlags || resolved?.partial === true,
      number: !general.has(xf.fields.get('numFmtId') ?? '0'),
      borderApproximation,
      fixedColors,
      namedStyle: !!master,
      ...(Object.keys(style).length ? { style } : {}),
    };
  };
  const base = bases.length ? classify(bases[0]) : undefined;
  if (bases.length && !base) return;
  const defaultCell = classify(entries[0]);
  if (!defaultCell) return;
  const result: StyleFlags[] = [];
  for (const [index, entry] of entries.entries()) {
    const flags = classify(entry, index !== 0 && !base?.visual && !defaultCell.visual);
    if (!flags) return;
    result.push({
      ...flags,
      visual: flags.visual || base?.visual === true,
      number: flags.number || base?.number === true,
    });
  }
  return result;
}

export type BaseStyleAudit = {
  covered: boolean;
  cells: number;
  firstCell?: string;
  axes: number;
  protection: number;
  defaultStyle: boolean;
  unknown: number;
  styles: Map<
    number,
    {
      style: CellStyle;
      partial: boolean;
      borderApproximation: boolean;
      fixedColors: boolean;
      namedStyle?: boolean;
    }
  >;
  lastCell: number;
  sourceRow: number;
  looksUpStyles: boolean;
  styleLimit: number;
};

function auditWorksheetStyleTag(
  name: string,
  tag: string,
  stack: string[],
  cellFormats: StyleFlags[] | undefined,
  audit: BaseStyleAudit,
): boolean {
  const cell = name === 'c' && stack.length === 3 && stack[1] === 'sheetData' && stack[2] === 'row';
  const row = name === 'row' && stack.length === 2 && stack[1] === 'sheetData';
  const column = name === 'col' && stack.length === 2 && stack[1] === 'cols';
  const protection = name === 'sheetProtection' && stack.length === 1;
  const scoped = cell || row || column || protection || name === 'sheetData' || name === 'cols';
  if (
    (scoped && /\sxmlns\s*=/.test(tag)) ||
    /:(?:c|row|col|sheetData|cols|sheetProtection)$/.test(name)
  )
    return false;
  if (protection) {
    const fields = attributes(tag);
    if (!fields) return false;
    if (
      ['sheet', 'objects', 'scenarios'].some((key) => ['1', 'true'].includes(fields.get(key) ?? ''))
    )
      audit.protection++;
  } else if (
    cell ||
    (row && audit.looksUpStyles) ||
    ((row || column) && /\s(?:s|style)\s*=/.test(tag))
  ) {
    const fields = attributes(tag);
    if (row && audit.looksUpStyles) {
      const raw = fields?.get('r');
      if (!raw || !/^[1-9][0-9]{0,6}$/.test(raw)) return false;
      audit.sourceRow = Number(raw) - 1;
    }
    const index = fields?.get(column ? 'style' : 's');
    let location: number | undefined;
    const ref = fields?.get('r');
    if (cell && audit.looksUpStyles) {
      if (ref && /^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(ref)) {
        const { row, column } = parseAddress(ref);
        if (row === audit.sourceRow && row < LIMITS.rows && column < LIMITS.columns)
          location = row * LIMITS.columns + column;
      }
      if (location === undefined || location <= audit.lastCell) return false;
      audit.lastCell = location;
    }
    if (index === undefined && fields) return true;
    const flags = index && /^[0-9]{1,10}$/.test(index) ? cellFormats?.[Number(index)] : undefined;
    if (!flags) audit.unknown++;
    else if (cell) {
      if (flags.style && location !== undefined && audit.styles.size < audit.styleLimit) {
        audit.styles.set(location, {
          style: flags.style,
          partial: flags.visual,
          borderApproximation: flags.borderApproximation,
          fixedColors: flags.fixedColors,
          namedStyle: flags.namedStyle,
        });
        if (!flags.visual) return true;
      }
      if (flags.visual || flags.style || flags.namedStyle) {
        audit.cells++;
        if (!audit.firstCell && ref && /^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(ref))
          audit.firstCell = ref;
      }
    } else if (flags.visual || flags.number || flags.style || flags.namedStyle) audit.axes++;
  }
  return true;
}

export type XlsxTextParts = {
  sheets: Map<string, string>;
  shared?: string;
  incomplete: boolean;
  entityIncomplete: boolean;
  richTextIncomplete: boolean;
};

function importableFreeze(tag: string): { freeze: Freeze; scrolled: boolean } | undefined {
  const fields = attributes(tag);
  if (!fields || fields.get('state') !== 'frozen') return;
  if (
    [...fields.keys()].some(
      (key) =>
        !['state', 'xSplit', 'ySplit', 'topLeftCell', 'activePane', 'xmlns'].includes(key) &&
        !key.startsWith('xmlns:'),
    )
  )
    return;
  const number = (key: string) => {
    const value = fields.get(key);
    if (value === undefined) return 0;
    if (!/^\d+(?:\.0+)?$/.test(value)) return NaN;
    return Number(value);
  };
  const columns = number('xSplit'),
    rows = number('ySplit');
  if (
    !Number.isSafeInteger(rows) ||
    !Number.isSafeInteger(columns) ||
    (!rows && !columns) ||
    rows >= LIMITS.rows ||
    columns >= LIMITS.columns
  )
    return;
  const pane = fields.get('activePane');
  const expectedPane = rows && columns ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight';
  if (pane !== undefined && pane !== expectedPane) return;
  const topLeft = fields.get('topLeftCell')?.trim() ?? '';
  if (!/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/i.test(topLeft)) return;
  const position = parseXlsxTargets(topLeft)?.[0];
  if (!position || position.startRow < rows || position.startColumn < columns) return;
  return {
    freeze: { rows, columns },
    scrolled: position.startRow > rows || position.startColumn > columns,
  };
}

function worksheetZoom(value: string | undefined) {
  if (value === undefined || !/^\+?\d{1,10}$/.test(value)) return;
  return Number(value);
}

/** Neutral view settings seen in independently saved files do not change pane geometry. */
function neutralSheetView(view: Map<string, string>): boolean {
  const neutral: Record<string, readonly string[]> = {
    workbookViewId: ['0'],
    showFormulas: ['true', '1', 'false', '0'],
    showGridLines: ['true', '1', 'false', '0'],
    showRowColHeaders: ['true', '1', 'false', '0'],
    showZeros: ['true', '1', 'false', '0'],
    rightToLeft: ['false', '0'],
    showOutlineSymbols: ['true', '1'],
    defaultGridColor: ['true', '1'],
    view: ['normal'],
    topLeftCell: ['A1'],
    colorId: ['64'],
    tabSelected: ['true', 'false', '0', '1'],
  };
  return (
    view.get('workbookViewId') === '0' &&
    [...view].every(([key, value]) => {
      if (
        key === 'zoomScale' ||
        key === 'zoomScaleNormal' ||
        key === 'zoomScalePageLayoutView' ||
        key === 'zoomScaleSheetLayoutView'
      ) {
        const zoom = worksheetZoom(value);
        return zoom === 0 ? key !== 'zoomScale' : zoom !== undefined && zoom >= 10 && zoom <= 400;
      }
      return Object.hasOwn(neutral, key) && neutral[key].includes(value);
    })
  );
}

type ImportedFilter = Extract<NonNullable<WorksheetFilter>, { criteria: unknown }> & {
  range: Rect;
};

export type WorksheetStructure = {
  filter?: { address?: string; native?: ImportedFilter; hiddenRows?: number[] };
  sorts: { address?: string }[];
  incomplete?: boolean;
  print?: { settings: Set<PrintSetting>; incomplete: boolean; source: WorksheetPrintSource };
  tabColor?: ReturnType<typeof resolveStyleColor> | null;
  showGridLines?: boolean | null;
  showFormulas?: boolean | null;
  showZeros?: boolean | null;
  showRowColHeaders?: boolean | null;
  zoomScale?: number | null;
};

function inspectWorksheetViewFlags(xml: string) {
  const keys = ['showGridLines', 'showFormulas', 'showZeros', 'showRowColHeaders'] as const;
  const flags: Pick<WorksheetStructure, (typeof keys)[number] | 'zoomScale'> = {};
  for (const match of xml.matchAll(/<(?:[\w.-]+:)?sheetView(?=[\s/>])[^<>]*/g)) {
    if (/\szoomScale\s*=/.test(match[0])) flags.zoomScale = null;
    for (const attribute of match[0].matchAll(
      /\s(showGridLines|showFormulas|showZeros|showRowColHeaders)\s*=/g,
    )) {
      flags[attribute[1] as (typeof keys)[number]] = null;
    }
  }
  if (flags.zoomScale === undefined && keys.every((key) => flags[key] === undefined)) return;
  const root = directXmlChildren(
    xml,
    'worksheet',
    1,
    (name) => name === 'sheetViews' || name.endsWith(':sheetViews'),
  );
  const group = root?.children[0];
  if (
    root?.fields.get('xmlns') !== mainNamespace ||
    group?.name !== 'sheetViews' ||
    !group.fields ||
    group.fields.has('xmlns')
  )
    return flags;
  const views = directXmlChildren(group.xml, 'sheetViews', 1);
  const view = views?.children[0];
  const fields = view?.fields;
  if (
    view?.name !== 'sheetView' ||
    !fields ||
    fields.has('xmlns') ||
    fields.get('workbookViewId') !== '0' ||
    (fields.get('view') ?? 'normal') !== 'normal'
  )
    return flags;
  if (flags.zoomScale === null) {
    const parsed = sheetSchema.shape.zoomScale
      .unwrap()
      .safeParse(worksheetZoom(fields.get('zoomScale')));
    if (parsed.success) flags.zoomScale = parsed.data;
  }
  for (const key of keys) {
    if (flags[key] === undefined) continue;
    const value = fields.get(key);
    if (value === '1' || value === 'true') flags[key] = true;
    if (value === '0' || value === 'false') flags[key] = false;
  }
  return flags;
}

function inspectWorksheetTabColor(xml: string, colors: StyleColors) {
  if (!/<(?:[\w.-]+:)?tabColor(?=[\s/>])/.test(xml)) return;
  const root = directXmlChildren(
    xml,
    'worksheet',
    1,
    (name) => name === 'sheetPr' || name.endsWith(':sheetPr'),
  );
  const properties = root?.children[0];
  if (
    root?.fields.get('xmlns') !== mainNamespace ||
    properties?.name !== 'sheetPr' ||
    !properties.fields ||
    properties.fields.has('xmlns')
  )
    return null;
  const group = directXmlChildren(
    properties.xml,
    'sheetPr',
    1,
    (name) => name === 'tabColor' || name.endsWith(':tabColor'),
  );
  const child = group?.children[0];
  if (child?.name !== 'tabColor' || child.body.trim()) return null;
  return resolveStyleColor(child.fields, colors) ?? null;
}

const printMessages = {
  XLSX_PRINT_PAGE_SETUP_DROPPED: 'Some XLSX page setup settings are not imported',
  XLSX_PRINT_MARGINS_DROPPED: 'Worksheet page margins could not be imported',
  XLSX_PRINT_OPTIONS_DROPPED: 'Worksheet print options could not be imported',
  XLSX_PRINT_HEADER_FOOTER_DROPPED: 'Unsupported worksheet print headers or footers were omitted',
  XLSX_PRINT_PAGE_BREAKS_DROPPED: 'Stored print page breaks are not imported',
} as const;
type PrintSetting = keyof typeof printMessages;

function inspectWorksheetPrint(xml: string): WorksheetStructure['print'] {
  if (
    !/<(?:(?:pageSetup|pageMargins|printOptions|headerFooter|drawingHF|legacyDrawingHF|rowBreaks|colBreaks)(?=[\s/>])|pageSetUpPr\s+[\w:])/.test(
      xml,
    )
  )
    return;
  const groups = new Set([
    'pageSetup',
    'pageMargins',
    'printOptions',
    'headerFooter',
    'drawingHF',
    'legacyDrawingHF',
    'rowBreaks',
    'colBreaks',
    'sheetPr',
  ]);
  const root = directXmlChildren(xml, 'worksheet', 16, (name) => groups.has(name), 256 * 1024);
  const settings = new Set<PrintSetting>();
  const source: WorksheetPrintSource = {};
  if (!root) return { settings, incomplete: true, source };
  if (root.fields.get('xmlns') !== mainNamespace) return;
  let incomplete = false;
  const seen = new Set<string>();
  for (const child of root.children) {
    if (!child.fields) {
      incomplete = true;
      continue;
    }
    if (child.fields.has('xmlns')) continue;
    if (seen.has(child.name)) incomplete = true;
    seen.add(child.name);
    switch (child.name) {
      case 'pageMargins':
        settings.add('XLSX_PRINT_MARGINS_DROPPED');
        if (child.body.trim()) incomplete = true;
        else source.pageMargins = child.fields;
        break;
      case 'pageSetup':
        if (child.fields.size) settings.add('XLSX_PRINT_PAGE_SETUP_DROPPED');
        if (child.body.trim()) incomplete = true;
        else source.pageSetup = child.fields;
        break;
      case 'sheetPr': {
        const outer = directXmlChildren(child.xml, 'sheetPr', 1, (name) => name === 'pageSetUpPr');
        if (!outer) incomplete = true;
        const setup = outer?.children[0]?.fields;
        if (setup?.size && !setup.has('xmlns')) {
          settings.add('XLSX_PRINT_PAGE_SETUP_DROPPED');
          if (outer?.children[0].body.trim()) incomplete = true;
          else source.pageSetupProperties = setup;
        }
        break;
      }
      case 'printOptions':
        settings.add('XLSX_PRINT_OPTIONS_DROPPED');
        if (child.body.trim()) incomplete = true;
        else source.printOptions = child.fields;
        break;
      case 'headerFooter': {
        const content = directXmlChildren(child.xml, 'headerFooter', 6);
        if (!content) {
          settings.add('XLSX_PRINT_HEADER_FOOTER_DROPPED');
          incomplete = true;
          break;
        }
        const variants = ['differentFirst', 'differentOddEven'].some((name) => {
          const flag = child.fields?.get(name);
          return flag !== undefined && flag !== '0' && flag !== 'false';
        });
        if (!variants && !content.children.some(({ body }) => body !== '')) break;
        settings.add('XLSX_PRINT_HEADER_FOOTER_DROPPED');
        if (
          new Set(content.children.map(({ name }) => name)).size === content.children.length &&
          content.children.every(
            ({ body, fields, name }) =>
              printBandNames.includes(name as PrintBandName) &&
              fields?.size === 0 &&
              !/[<]|&(?!amp;|lt;|gt;|quot;|apos;|#\d{1,7};|#x[\da-fA-F]{1,6};)/.test(body),
          )
        ) {
          source.headerFooter = {
            fields: child.fields,
            bands: Object.fromEntries(
              content.children.map(({ name, body }) => [name, xmlAttribute(body)]),
            ),
          };
        }
        break;
      }
      case 'drawingHF':
      case 'legacyDrawingHF':
        settings.add('XLSX_PRINT_HEADER_FOOTER_DROPPED');
        break;
      case 'rowBreaks':
      case 'colBreaks': {
        const breaks = directXmlChildren(child.xml, child.name, 1024);
        if (!breaks) incomplete = true;
        if (breaks?.children.length) {
          settings.add('XLSX_PRINT_PAGE_BREAKS_DROPPED');
          if (
            breaks.children.every(
              ({ name, fields, body }) =>
                name === 'brk' && fields && !fields.has('xmlns') && !body.trim(),
            )
          ) {
            source[child.name] = {
              fields: child.fields,
              entries: breaks.children.map(({ fields }) => fields!),
            };
          } else incomplete = true;
        }
        break;
      }
    }
  }
  if (seen.has('drawingHF') || seen.has('legacyDrawingHF')) delete source.headerFooter;
  if (settings.size || incomplete || source.pageSetup) return { settings, incomplete, source };
}

function readFilterColumn(xml: string, range: Rect) {
  const group = directXmlChildren(xml, 'filterColumn', 1);
  const id = group?.fields.get('colId');
  if (
    !group ||
    id === undefined ||
    !/^\d{1,4}$/.test(id) ||
    Number(id) >= range.endColumn - range.startColumn ||
    [...group.fields.keys()].some((key) => !['colId', 'hiddenButton', 'showButton'].includes(key))
  )
    return;
  const column = range.startColumn + Number(id);
  const child = group.children[0];
  if (!child || !['filters', 'customFilters'].includes(child.name)) return;
  const list = child.name === 'filters';
  const contents = directXmlChildren(child.xml, child.name, list ? 64 : 2);
  if (!contents) return;
  const booleanKey = list ? 'blank' : 'and';
  const flag = contents.fields.get(booleanKey);
  if ([...contents.fields.keys()].some((key) => key !== booleanKey)) return;
  if (flag !== undefined && !['0', '1', 'false', 'true'].includes(flag)) return;
  const enabled = flag === '1' || flag === 'true';
  const criteria: FilterCriterion[] = [];
  for (const item of contents.children) {
    const value = item.fields?.get('val');
    if (value === undefined || item.body.trim()) return;
    if (list) {
      if (item.name !== 'filter' || item.fields?.size !== 1 || !isXlsxFilterText(value)) return;
      criteria.push({ column, operator: 'eq', value });
    } else {
      const comparison = item.fields?.get('operator') ?? 'equal';
      if (
        item.name !== 'customFilter' ||
        !item.fields ||
        [...item.fields.keys()].some((key) => key !== 'operator' && key !== 'val')
      )
        return;
      const predicate = parseXlsxCustomFilter(comparison, value);
      if (!predicate) return;
      criteria.push({ column, ...predicate });
    }
  }
  if (list && enabled) criteria.unshift({ column, operator: 'isBlank' });
  if (!criteria.length) return;
  return { column, criteria, any: criteria.length > 1 && (list || !enabled) };
}

function nativeWorksheetFilter(
  xml: string,
  fields: Map<string, string>,
): ImportedFilter | undefined {
  const ref = fields.get('ref');
  if (fields.size !== 1 || !ref || !/^[A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}$/.test(ref))
    return;
  let range: Rect;
  try {
    range = parseRange(ref);
  } catch {
    return;
  }
  const [first, last] = ref.split(':');
  if (
    address(range.startRow, range.startColumn) !== first ||
    address(range.endRow - 1, range.endColumn - 1) !== last ||
    range.endRow - range.startRow < 2
  )
    return;
  const filter = directXmlChildren(xml, 'autoFilter', 65);
  if (!filter) return;
  const criteria: FilterCriterion[] = [];
  const columns = new Set<number>();
  let any = false;
  for (const entry of filter.children) {
    if (entry.name === 'sortState' && entry.fields && !entry.fields.has('xmlns')) continue;
    if (entry.name !== 'filterColumn') return;
    const group = readFilterColumn(entry.xml, range);
    if (!group || columns.has(group.column)) return;
    columns.add(group.column);
    any ||= group.any;
    criteria.push(...group.criteria);
    if (criteria.length > 64) return;
  }
  if (!criteria.length || (any && columns.size > 1)) return;
  return { mode: any ? 'any' : 'all', headerRows: 1, range, criteria };
}

function inspectWorksheetStructure(xml: string): WorksheetStructure | undefined {
  if (!/<(?:[\w.-]+:)?(?:autoFilter|sortState)(?=[\s/>])/.test(xml)) return;
  const sortName = (name: string) => name === 'sortState' || name.endsWith(':sortState');
  const selected = (name: string) =>
    name === 'autoFilter' || name.endsWith(':autoFilter') || sortName(name);
  const root = directXmlChildren(xml, 'worksheet', 4, selected, 1024 * 1024);
  if (root?.fields.get('xmlns') !== mainNamespace) return { sorts: [], incomplete: true };
  const location = (fields: Map<string, string>) => {
    const ref = fields.get('ref');
    const match = /^([A-Z]{1,3}[1-9]\d{0,6})(?::[A-Z]{1,3}[1-9]\d{0,6})?$/.exec(ref ?? '');
    if (!match) return {};
    const { row, column } = parseAddress(match[1]);
    return row < LIMITS.rows && column < LIMITS.columns ? { address: match[1] } : {};
  };
  const result: WorksheetStructure = { sorts: [] };
  for (const { name, fields, xml: child } of root.children) {
    if (name.includes(':') || !fields || fields.has('xmlns')) {
      result.incomplete = true;
      continue;
    }
    if (name === 'sortState') result.sorts.push(location(fields));
    else {
      if (result.filter) result.incomplete = true;
      result.filter ??= { ...location(fields), native: nativeWorksheetFilter(child, fields) };
      const filter = directXmlChildren(child, 'autoFilter', 2, sortName);
      if (!filter) result.incomplete = true;
      for (const sort of filter?.children ?? []) {
        if (sort.name === 'sortState' && sort.fields && !sort.fields.has('xmlns'))
          result.sorts.push(location(sort.fields));
        else result.incomplete = true;
      }
    }
  }
  if (result.incomplete && result.filter) delete result.filter.native;
  return result;
}

export function reportWorksheetStructure(
  report: CompatibilityReport,
  structure: WorksheetStructure,
  sheetId?: string,
) {
  if (structure.showFormulas !== undefined && structure.showFormulas !== false) {
    const mapped = !!sheetId && structure.showFormulas === true;
    add(report, {
      code: mapped ? 'XLSX_FORMULA_VIEW_IMPORTED' : 'XLSX_FORMULA_VIEW_DROPPED',
      feature: 'worksheet-formula-view',
      action: mapped ? 'preserved' : 'dropped',
      severity: mapped ? 'info' : 'warning',
      message: mapped
        ? 'Worksheet formula view imported'
        : 'Worksheet formula view could not be imported',
      sheetId,
    });
  }
  if (structure.showZeros !== undefined && structure.showZeros !== true) {
    const mapped = !!sheetId && structure.showZeros === false;
    add(report, {
      code: mapped ? 'XLSX_ZERO_VIEW_IMPORTED' : 'XLSX_ZERO_VIEW_DROPPED',
      feature: 'worksheet-zero-view',
      action: mapped ? 'preserved' : 'dropped',
      severity: mapped ? 'info' : 'warning',
      message: mapped
        ? 'Worksheet zero-value visibility imported'
        : 'Worksheet zero-value visibility could not be imported',
      sheetId,
    });
  }
  if (structure.showRowColHeaders !== undefined && structure.showRowColHeaders !== true) {
    const mapped = !!sheetId && structure.showRowColHeaders === false;
    add(report, {
      code: mapped ? 'XLSX_SCREEN_HEADERS_IMPORTED' : 'XLSX_SCREEN_HEADERS_DROPPED',
      feature: 'worksheet-screen-headers',
      action: mapped ? 'preserved' : 'dropped',
      severity: mapped ? 'info' : 'warning',
      message: mapped
        ? 'Worksheet row and column headings imported'
        : 'Worksheet row and column headings could not be imported',
      sheetId,
    });
  }
  if (structure.zoomScale !== undefined && structure.zoomScale !== 100) {
    const mapped = !!sheetId && typeof structure.zoomScale === 'number';
    add(report, {
      code: mapped ? 'XLSX_VIEW_ZOOM_IMPORTED' : 'XLSX_VIEW_ZOOM_DROPPED',
      feature: 'worksheet-view-zoom',
      action: mapped ? 'preserved' : 'dropped',
      severity: mapped ? 'info' : 'warning',
      message: mapped
        ? 'Worksheet zoom imported'
        : 'Worksheet zoom requires a verified normal view and a percentage from 50 to 200',
      sheetId,
    });
  }
  if (structure.showGridLines !== undefined) {
    const mapped = !!sheetId && structure.showGridLines !== null;
    add(report, {
      code: mapped ? 'XLSX_GRIDLINES_IMPORTED' : 'XLSX_GRIDLINES_DROPPED',
      feature: 'worksheet-gridlines',
      action: mapped ? 'preserved' : 'dropped',
      severity: mapped ? 'info' : 'warning',
      message: mapped
        ? 'Worksheet gridline visibility imported'
        : 'Worksheet gridline visibility could not be imported',
      sheetId,
    });
  }
  if (structure.tabColor !== undefined) {
    const color = sheetId ? structure.tabColor : null;
    add(report, {
      code: !color
        ? 'XLSX_TAB_COLOR_DROPPED'
        : color.fixed
          ? 'XLSX_TAB_COLOR_RESOLVED'
          : 'XLSX_TAB_COLOR_IMPORTED',
      feature: 'worksheet-tab-color',
      action: !color ? 'dropped' : color.fixed ? 'approximated' : 'preserved',
      severity: color && !color.fixed ? 'info' : 'warning',
      message: !color
        ? 'Worksheet tab color could not be imported'
        : color.fixed
          ? 'Worksheet tab color imported as a fixed RGB color'
          : 'Worksheet tab color imported',
      sheetId,
    });
  }
  for (const code of structure.print?.settings ?? [])
    add(report, {
      code,
      feature: 'worksheet-print',
      action: 'dropped',
      severity: 'warning',
      message: printMessages[code],
      sheetId,
    });
  if (structure.print?.incomplete)
    add(report, {
      code: 'XLSX_PRINT_INSPECTION_INCOMPLETE',
      feature: 'worksheet-print',
      action: 'approximated',
      severity: 'warning',
      message: 'Some print settings could not be inspected',
      sheetId,
    });
  if (structure.filter)
    add(report, {
      code:
        sheetId && structure.filter.native
          ? 'XLSX_WORKSHEET_FILTER_IMPORTED'
          : 'XLSX_WORKSHEET_FILTER_DROPPED',
      feature: 'worksheet-filter',
      action: sheetId && structure.filter.native ? 'approximated' : 'dropped',
      severity: 'warning',
      message:
        sheetId && structure.filter.native
          ? 'Worksheet filter imported. Matching uses typed cell values, and hidden rows stay hidden when the filter is cleared'
          : 'Worksheet filter range and criteria are not imported',
      sheetId,
      address: sheetId ? structure.filter.address : undefined,
    });
  if (structure.sorts.length)
    add(report, {
      code: 'XLSX_WORKSHEET_SORT_STATE_DROPPED',
      feature: 'worksheet-sort',
      action: 'dropped',
      severity: 'warning',
      message: 'Worksheet sort settings are not imported',
      sheetId,
      address: sheetId ? structure.sorts[0].address : undefined,
      count: structure.sorts.length,
    });
  if (structure.incomplete)
    add(report, {
      code: 'XLSX_WORKSHEET_FILTER_INSPECTION_INCOMPLETE',
      feature: 'worksheet-filter',
      action: 'approximated',
      severity: 'warning',
      message: 'Some worksheet filter or sort settings could not be inspected',
      sheetId,
    });
}

/** Inspect raw worksheet parts because the parsed SheetJS cell model omits these rules. */
export function reportWorksheetLosses(
  files: SheetJSWorkbook['files'],
  report: CompatibilityReport,
  sheetNames: string[] = [],
  workbookSheets?: unknown,
  validationSources?: Map<string, XlsxValidationSheet>,
  conditionalSources?: ConditionalSources,
  textParts?: XlsxTextParts,
  baseStyleAudits?: Map<string, BaseStyleAudit>,
  worksheetStructures?: Map<string, WorksheetStructure>,
  validationParts?: Map<string, Uint8Array>,
): Map<string, Freeze> {
  const freezes = new Map<string, Freeze>();
  if (!files) return freezes;
  let bytes = 0;
  let validation = 0;
  let formatting = 0;
  let panes = 0;
  let scrolledPanes = 0;
  let selections = 0;
  let selectedTabs = 0;
  const parts = new Map<string, (typeof files)[string]>();
  for (const [name, part] of Object.entries(files)) {
    const path = partName(name);
    if (parts.has(path)) throw new OpenSheetError('INVALID_ARGUMENT', 'Ambiguous XLSX part names');
    parts.set(path, part);
  }
  const manifest = parts.get('[content_types].xml')?.content;
  if (manifest instanceof Uint8Array && manifest.byteLength > 4 * 1024 * 1024)
    throw new OpenSheetError(
      'LIMIT_EXCEEDED',
      'XLSX content type manifest exceeds inspection budget',
    );
  const manifestXml = manifest instanceof Uint8Array ? decodeXml(manifest) : undefined;
  const declared = manifestXml ? declaredWorksheets(manifestXml) : new Set<string>();
  const overrides = new Map<string, number>();
  const defaults = new Map<string, number>();
  if (manifestXml)
    for (const tag of elementTags(manifestXml)) {
      const kind = /^<(?:[\w.-]+:)?(Override|Default)(?=[\s/>])/.exec(tag)?.[1];
      if (!kind) continue;
      const fields = attributes(tag);
      const type = fields?.get('ContentType')?.toLowerCase();
      const name = fields?.get(kind === 'Override' ? 'PartName' : 'Extension');
      if (!type || !name || (kind === 'Override' && !name.startsWith('/'))) continue;
      const keys = [kind === 'Override' ? partName(name) : name.toLowerCase()];
      if (kind === 'Override') {
        try {
          keys.push(partName(decodeURI(name)));
        } catch {
          // Keep the literal path when the URI is malformed.
        }
      }
      const map = kind === 'Override' ? overrides : defaults;
      const flags =
        (type === 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml' ? 1 : 0) |
        (/^(?:image|audio|video)\//.test(type) ? 2 : 0) |
        (type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml' ? 4 : 0) |
        (type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.externallink+xml'
          ? 8
          : 0);
      for (const key of keys) map.set(key, (map.get(key) ?? 0) | flags);
    }
  // Parts can be orphaned; these counts describe package parts, not visible objects.
  let charts = 0;
  let media = 0;
  let tables = 0;
  let externalLinks = 0;
  for (const [name, part] of parts) {
    if (!(part?.content instanceof Uint8Array)) continue;
    const extension = /\.([^./]+)$/.exec(name)?.[1];
    const flags = overrides.get(name) ?? (extension ? defaults.get(extension) : undefined) ?? 0;
    if (/^xl\/charts\/chart[0-9]+\.xml$/.test(name) || flags & 1) charts++;
    if (/^xl\/media\/[^/]+$/.test(name) || flags & 2) media++;
    if (/^xl\/tables\/table[0-9]+\.xml$/.test(name) || flags & 4) tables++;
    if (/^xl\/externallinks\/externallink[0-9]+\.xml$/.test(name) || flags & 8) externalLinks++;
  }
  if (charts)
    add(report, {
      code: 'CHART_PARTS_DROPPED',
      feature: 'chart-parts',
      message: 'Chart parts in the XLSX package are not imported',
      action: 'dropped',
      severity: 'warning',
      count: charts,
    });
  if (media)
    add(report, {
      code: 'MEDIA_PARTS_DROPPED',
      feature: 'media-parts',
      message: 'Embedded media files in the XLSX package are not imported',
      action: 'dropped',
      severity: 'warning',
      count: media,
    });
  if (tables)
    add(report, {
      code: 'XLSX_TABLE_PARTS_DROPPED',
      feature: 'table-parts',
      message: 'Structured table definitions in the XLSX package are not imported',
      action: 'dropped',
      severity: 'warning',
      count: tables,
    });
  if (externalLinks)
    add(report, {
      code: 'XLSX_EXTERNAL_LINK_PARTS_DROPPED',
      feature: 'external-link-parts',
      message: 'External workbook and data link parts are not imported',
      action: 'dropped',
      severity: 'warning',
      count: externalLinks,
    });
  let inspectedBytes = 0;
  let ambiguousParts = 0;
  let incompleteParts = 0;
  const escapeBudget = { remaining: 1_000_000 };
  for (const [name, part] of parts) {
    if (
      !(
        declared.has(name) ||
        /^xl\/(?:workbook|sharedstrings|styles|comments\d*)\.xml$/.test(name) ||
        /^xl\/worksheets\/[^/]+\.xml$/.test(name) ||
        /^xl\/(?:_rels|worksheets\/_rels)\/[^/]+\.rels$/.test(name)
      )
    )
      continue;
    const content = part?.content;
    if (!(content instanceof Uint8Array)) continue;
    inspectedBytes += content.byteLength;
    if (inspectedBytes > 200 * 1024 * 1024)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'XLSX text inspection exceeds budget');
    const found = containsEscapeSequence(content, escapeBudget);
    if (found === undefined) incompleteParts++;
    else if (found) ambiguousParts++;
  }
  if (ambiguousParts)
    add(report, {
      code: 'XLSX_ESCAPE_IMPORT_AMBIGUOUS',
      feature: 'text',
      action: 'approximated',
      severity: 'warning',
      message:
        'XLSX escape-shaped text may have changed during parsing; verify text, formulas, sheet names, notes and links',
      count: ambiguousParts,
    });
  if (incompleteParts)
    add(report, {
      code: 'XLSX_ESCAPE_INSPECTION_INCOMPLETE',
      feature: 'text',
      action: 'approximated',
      severity: 'warning',
      message: 'XLSX escape inspection reached its work limit; verify imported text and links',
      count: incompleteParts,
    });
  const mappings = worksheetMappings(parts, sheetNames, workbookSheets);
  let stylesheet: string | undefined;
  let checkedStyles = false;
  const readStyles = () => {
    if (!checkedStyles) {
      checkedStyles = true;
      if (manifestXml) stylesheet = rawStylesXml(parts, manifestXml);
    }
    return stylesheet;
  };
  const styleXml = (baseStyleAudits || conditionalSources) && readStyles();
  const colors: StyleColors = {
    theme: styleXml && manifestXml ? rawThemeColors(parts, manifestXml) : undefined,
    indexed: styleXml ? rawIndexedColors(styleXml) : undefined,
  };
  if (conditionalSources) conditionalSources.colors = colors;
  const cellFormats = styleXml && baseStyleAudits ? rawCellFormats(styleXml, colors) : undefined;
  const defaultStyle = cellFormats?.[0]?.visual === true || cellFormats?.[0]?.number === true;
  const hasMappedStyles = cellFormats?.some(({ style }) => style !== undefined) ?? false;
  let availableStyleCells = 65536;
  let unboundStyles = 0;
  let textBudget = 16 * 1024 * 1024;
  const partBudget = 4 * 1024 * 1024;
  if (textParts) {
    const path = workbookPartRelationship(
      parts.get('xl/_rels/workbook.xml.rels')?.content,
      'sharedStrings',
    );
    const content = parts.get(path ?? 'xl/sharedstrings.xml')?.content;
    if (content instanceof Uint8Array) {
      if (content.byteLength > partBudget)
        textParts.incomplete =
          content.byteLength > 200 * 1024 * 1024 || partHasAstralCharacterReference(content);
      else {
        const xml = decodeXml(content);
        if (hasAstralCharacterReference(xml)) {
          if (
            path &&
            manifestXml &&
            hasPartContentType(
              manifestXml,
              path,
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
            )
          ) {
            textParts.shared = xml;
            textBudget -= content.byteLength;
          } else textParts.incomplete = true;
        }
      }
    }
  }
  const dateSystem =
    validationSources && mappings.size
      ? rawWorkbookDateSystem(parts.get('xl/workbook.xml')?.content)
      : undefined;
  let checkedDifferentialFormats = false;
  for (const [name, part] of parts) {
    if (declared.size ? !declared.has(name) : !/^xl\/worksheets\/[^/]+\.xml$/.test(name)) continue;
    const content = part?.content;
    if (!(content instanceof Uint8Array)) continue;
    bytes += content.byteLength;
    if (bytes > 200 * 1024 * 1024)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Worksheet XML exceeds inspection budget');
    const xml = decodeXml(content);
    const sheetName = mappings.get(name);
    if (validationParts && sheetName) validationParts.set(sheetName, content);
    const print = inspectWorksheetPrint(xml);
    const tabColor = inspectWorksheetTabColor(xml, colors);
    const viewFlags = inspectWorksheetViewFlags(xml);
    const structure =
      inspectWorksheetStructure(xml) ??
      (print || tabColor !== undefined || viewFlags ? { sorts: [] } : undefined);
    if (structure) {
      structure.print = print;
      structure.tabColor = tabColor;
      Object.assign(structure, viewFlags);
    }
    if (structure) {
      if (sheetName && worksheetStructures) worksheetStructures.set(sheetName, structure);
      else reportWorksheetStructure(report, structure);
    }
    if (textParts) {
      const astral = Boolean(textParts.shared) || hasAstralCharacterReference(xml);
      const entities =
        /<(?:[\w.-]+:)?c\b[^<>]*\st\s*=\s*(?:"str"|'str')/.test(xml) &&
        hasEncodedSheetJsEntityText(xml);
      const richText =
        hasRunProperties(xml) &&
        /<(?:[\w.-]+:)?c\b[^<>]*\st\s*=\s*(?:"inlineStr"|'inlineStr')/.test(xml);
      if (
        (astral || entities || richText) &&
        sheetName &&
        content.byteLength <= partBudget &&
        content.byteLength <= textBudget
      ) {
        textParts.sheets.set(sheetName, xml);
        textBudget -= content.byteLength;
      } else {
        textParts.incomplete ||= astral;
        textParts.entityIncomplete ||= entities;
        textParts.richTextIncomplete ||= richText;
      }
    }
    // Unfrozen sheets can still carry an active tab or selection that the
    // native model does not preserve. Do not limit inspection to pane tags.
    const inspectViews =
      xml.includes('pane') || xml.includes('tabSelected') || xml.includes('<selection');
    const inspectStyles = Boolean(
      baseStyleAudits &&
        (defaultStyle ||
          /<(?:[\w.-]+:)?(?:(?:c|row|col)\b[^<>]*\s(?:s|style)\s*=|sheetProtection\b)/.test(xml)),
    );
    const restoredFilter = sheetName ? structure?.filter?.native : undefined;
    const hiddenRows: number[] = [];
    let filterRowsVerified = !!restoredFilter;
    let sawSheetData = false;
    let lastFilterRow = -1;
    const inspectTree =
      inspectViews || (inspectStyles && sheetName !== undefined) || !!restoredFilter;
    const audit: BaseStyleAudit = {
      covered: false,
      cells: 0,
      axes: 0,
      protection: 0,
      defaultStyle,
      unknown: 0,
      styles: new Map(),
      lastCell: -1,
      sourceRow: -1,
      looksUpStyles: hasMappedStyles && availableStyleCells > 0,
      styleLimit: availableStyleCells,
    };
    let safeStyleTree = inspectStyles && sheetName !== undefined;
    let viewCount = 0;
    let safeTree = inspectViews;
    let candidateInView = false;
    let rootSeen = false;
    const stack: string[] = [];
    let paneCount = 0;
    let validationCount = 0;
    let formattingCount = 0;
    let firstPane: string | undefined;
    for (const tag of elementTags(xml)) {
      // Avoid a regular-expression match allocation for every cell element in
      // large worksheets while retaining the same accepted ASCII name grammar.
      const closing = inspectTree && tag[1] === '/';
      const nameStart = closing ? 2 : 1;
      let nameEnd = nameStart;
      if (inspectTree)
        while (nameEnd < tag.length) {
          const code = tag.charCodeAt(nameEnd);
          if (
            (code >= 65 && code <= 90) ||
            (code >= 97 && code <= 122) ||
            (code >= 48 && code <= 57) ||
            code === 95 ||
            code === 46 ||
            code === 58 ||
            code === 45
          )
            nameEnd++;
          else break;
        }
      const delimiter = tag[nameEnd];
      const validName =
        inspectTree &&
        nameEnd > nameStart &&
        (delimiter === '/' || delimiter === '>' || /\s/.test(delimiter));
      if (validName) {
        const nodeName = tag.slice(nameStart, nameEnd);
        if (closing) {
          if (stack.pop() !== nodeName) safeTree = safeStyleTree = false;
        } else {
          if (!rootSeen) {
            rootSeen = true;
            const root = attributes(tag);
            if (
              nodeName !== 'worksheet' ||
              root?.get('xmlns') !== 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
            )
              safeTree = safeStyleTree = false;
          } else if (!stack.length) safeTree = safeStyleTree = false;
          else if (
            /\sxmlns(?::[\w.-]+)?\s*=/.test(tag) &&
            (nodeName === 'sheetViews' || nodeName === 'sheetView' || nodeName === 'pane')
          )
            safeTree = false;
          if (safeStyleTree)
            safeStyleTree = auditWorksheetStyleTag(nodeName, tag, stack, cellFormats, audit);
          if (restoredFilter && filterRowsVerified) {
            if (
              stack.length === 1 &&
              (nodeName === 'sheetData' || nodeName.endsWith(':sheetData'))
            ) {
              filterRowsVerified =
                !sawSheetData && nodeName === 'sheetData' && attributes(tag)?.size === 0;
              sawSheetData = true;
            }
            if (
              stack.length === 2 &&
              stack[1] === 'sheetData' &&
              (nodeName === 'row' || nodeName.endsWith(':row'))
            ) {
              const fields = attributes(tag);
              const index = fields?.get('r') ?? '';
              const hidden = fields?.get('hidden') ?? '0';
              const row = Number(index) - 1;
              if (
                nodeName !== 'row' ||
                !fields ||
                fields.has('xmlns') ||
                !/^[1-9]\d{0,6}$/.test(index) ||
                row <= lastFilterRow ||
                !['0', '1', 'false', 'true'].includes(hidden)
              )
                filterRowsVerified = false;
              else {
                lastFilterRow = row;
                if (
                  (hidden === '1' || hidden === 'true') &&
                  row >= restoredFilter.range.startRow &&
                  row < restoredFilter.range.endRow
                )
                  hiddenRows.push(row);
              }
            }
          }
          if (
            nodeName === 'selection' &&
            stack.length === 3 &&
            stack[0] === 'worksheet' &&
            stack[1] === 'sheetViews' &&
            stack[2] === 'sheetView'
          ) {
            const selection = attributes(tag);
            if (
              !selection ||
              (selection.get('activeCell') !== undefined && selection.get('activeCell') !== 'A1') ||
              (selection.get('sqref') !== undefined && selection.get('sqref') !== 'A1') ||
              [...selection.keys()].some((key) => !['pane', 'activeCell', 'sqref'].includes(key))
            )
              selections++;
          }
          if (nodeName === 'sheetView') {
            viewCount++;
            const view = attributes(tag);
            if (!view || !neutralSheetView(view)) safeTree = false;
            if (
              view &&
              stack.length === 2 &&
              stack[0] === 'worksheet' &&
              stack[1] === 'sheetViews' &&
              ['true', '1'].includes(view.get('tabSelected') ?? '')
            )
              selectedTabs++;
          }
          if (
            nodeName === 'pane' &&
            stack.length === 3 &&
            stack[0] === 'worksheet' &&
            stack[1] === 'sheetViews' &&
            stack[2] === 'sheetView'
          )
            candidateInView = true;
          if (!/\/\s*>$/.test(tag)) {
            if (stack.length >= 128) safeTree = safeStyleTree = false;
            else stack.push(nodeName);
          }
        }
      } else if (tag.startsWith('<!')) safeTree = safeStyleTree = false;
      const match = /^<(?:[\w.-]+:)?(dataValidation|conditionalFormatting|pane)(?=[\s/>])/.exec(
        tag,
      );
      if (!match) continue;
      if (match[1] === 'dataValidation') validationCount++;
      else if (match[1] === 'conditionalFormatting') formattingCount++;
      else {
        paneCount++;
        if (paneCount === 1) firstPane = tag;
      }
    }
    if (stack.length) safeTree = safeStyleTree = false;
    if (restoredFilter && structure?.filter) {
      if (filterRowsVerified && sawSheetData) structure.filter.hiddenRows = hiddenRows;
      else {
        delete structure.filter.native;
        structure.incomplete = true;
      }
    }
    if (inspectStyles) {
      if (sheetName && safeStyleTree && rootSeen) {
        availableStyleCells -= audit.styles.size;
        audit.covered = cellFormats !== undefined && audit.unknown === 0;
        baseStyleAudits!.set(sheetName, audit);
      } else unboundStyles++;
    }
    if (formattingCount) {
      const groups =
        conditionalSources && sheetName && formattingCount <= 1024
          ? directXmlChildren(
              xml,
              'worksheet',
              1024,
              (tag) => tag === 'conditionalFormatting',
              4 * 1024 * 1024,
            )
          : undefined;
      if (
        groups?.fields.get('xmlns') === mainNamespace &&
        groups.children.length === formattingCount
      ) {
        conditionalSources!.sheets.set(
          sheetName!,
          groups.children.map(({ xml }) => xml),
        );
        if (!checkedDifferentialFormats) {
          checkedDifferentialFormats = true;
          const styleXml = readStyles();
          if (styleXml) conditionalSources!.styles = rawDifferentialFormats(styleXml);
        }
      } else formatting += formattingCount;
    }
    if (validationCount) {
      const sources =
        validationSources && sheetName && worksheetValidationSources(xml, validationCount);
      if (sources && sheetName) validationSources!.set(sheetName, { ...sources, dateSystem });
      else validation += validationCount;
    }
    const pane =
      safeTree && candidateInView && paneCount === 1 && viewCount === 1 && sheetName && firstPane
        ? importableFreeze(firstPane)
        : undefined;
    if (pane && sheetName) {
      freezes.set(sheetName, pane.freeze);
      if (pane.scrolled) scrolledPanes++;
    } else panes += paneCount;
  }
  if (unboundStyles)
    add(report, {
      code: 'XLSX_STYLE_INSPECTION_INCOMPLETE',
      feature: 'style',
      action: 'approximated',
      severity: 'warning',
      message: 'Some worksheet style declarations could not be bound to a verified worksheet',
      count: unboundStyles,
    });
  if (validation)
    add(report, {
      code: 'DATA_VALIDATION_UNSUPPORTED',
      feature: 'data-validation',
      action: 'dropped',
      severity: 'warning',
      message: 'Data validation rules are not imported',
      count: validation,
    });
  if (formatting)
    add(report, {
      code: 'CONDITIONAL_FORMATTING_UNSUPPORTED',
      feature: 'conditional-formatting',
      action: 'dropped',
      severity: 'warning',
      message: 'Conditional formatting is not imported',
      count: formatting,
    });
  if (panes)
    add(report, {
      code: 'WORKSHEET_PANE_UNSUPPORTED',
      feature: 'worksheet-pane',
      action: 'dropped',
      severity: 'warning',
      message: 'Some frozen or split worksheet panes are not imported',
      count: panes,
    });
  if (scrolledPanes)
    add(report, {
      code: 'WORKSHEET_PANE_SCROLL_DROPPED',
      feature: 'worksheet-pane-scroll',
      action: 'dropped',
      severity: 'warning',
      message: 'Saved frozen-pane scroll positions are reset to the freeze boundary',
      count: scrolledPanes,
    });
  if (selections)
    add(report, {
      code: 'WORKSHEET_SELECTION_DROPPED',
      feature: 'worksheet-selection',
      action: 'dropped',
      severity: 'warning',
      message: 'Worksheet selection and active cell are not imported',
      count: selections,
    });
  if (selectedTabs)
    add(report, {
      code: 'WORKSHEET_ACTIVE_TAB_DROPPED',
      feature: 'worksheet-view',
      action: 'dropped',
      severity: 'warning',
      message: 'Worksheet tab selection is not imported',
      count: selectedTabs,
    });
  return freezes;
}

/** Inspect a bound list source without evaluating formulas or trusting cached results. */
export function worksheetListSource(content: Uint8Array): XlsxValidationSheet | undefined {
  const xml = decodeXml(content);
  let count = 0;
  for (const tag of elementTags(xml)) if (/^<dataValidation(?=[\s/>])/.test(tag)) count++;
  return worksheetValidationSources(xml, count);
}
