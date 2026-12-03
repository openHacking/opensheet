import type { CellStyle } from '@opensheetjs/core';
import { add } from './report.js';
import type { CompatibilityReport } from './types.js';
import {
  directXmlChildren,
  elementTags,
  XLSX_BORDER_EDGES,
  XLSX_DIRECT_BORDER_RGB,
} from './worksheet-losses.js';

const namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const cellBudget = 65536;
const stylesheetBudget = 4 * 1024 * 1024;
const fields = [
  'bold',
  'italic',
  'underline',
  'strike',
  'color',
  'fontSize',
  'background',
  'border',
  'borderColor',
  'align',
  'verticalAlign',
  'wrap',
] as const;
const safeFields = new Set<string>([...fields, 'numberFormat']);
const boolean = (tag: string, value?: boolean) =>
  value === undefined ? '' : `<${tag} val="${value ? 1 : 0}"/>`;
const rgb = (color: string) => `FF${color.slice(1).toUpperCase()}`;

type VisualStyle = Pick<CellStyle, (typeof fields)[number]>;
type SheetStyles = {
  id: string;
  targets: Map<string, VisualStyle>;
  omitted: number;
  firstOmitted?: string;
};

export function planBaseStyleExport() {
  const sheets = new Map<string, SheetStyles>();
  const profiles = new WeakMap<CellStyle, { supported: boolean; omitted: boolean }>();
  let count = 0;
  const capture = (name: string, id: string, ref: string, style: CellStyle) => {
    let profile = profiles.get(style);
    if (!profile) {
      profile = {
        supported:
          style.border === true ||
          fields.some(
            (key) => key !== 'border' && key !== 'borderColor' && style[key] !== undefined,
          ),
        omitted:
          (style.borderColor !== undefined && !style.border) ||
          Object.keys(style).some((key) => !safeFields.has(key)),
      };
      profiles.set(style, profile);
    }
    if (!profile.supported && !profile.omitted) return false;
    let sheet = sheets.get(name);
    if (!sheet) {
      sheet = { id, targets: new Map(), omitted: 0 };
      sheets.set(name, sheet);
    }
    const mapped = profile.supported && count < cellBudget;
    if (mapped) {
      sheet.targets.set(ref, style);
      count++;
    }
    if ((profile.supported && !mapped) || profile.omitted) {
      sheet.omitted++;
      sheet.firstOmitted ??= ref;
    }
    return mapped;
  };
  return { sheets, capture, hasTargets: () => count > 0 };
}

export function reportBaseStyleExport(
  report: CompatibilityReport,
  plan: ReturnType<typeof planBaseStyleExport>,
  status: 'preflight' | 'patched' | 'skipped',
) {
  for (const { id, omitted, firstOmitted, targets } of plan.sheets.values()) {
    if (omitted)
      add(report, {
        code: 'STYLE_NOT_EXPORTED',
        feature: 'style',
        message: 'Some base style properties or cells exceed the XLSX style profile',
        action: 'dropped',
        severity: 'warning',
        sheetId: id,
        address: firstOmitted,
        count: omitted,
      });
    if (status === 'preflight' || !targets.size) continue;
    add(report, {
      code: status === 'patched' ? 'XLSX_BASE_STYLES_EXPORTED' : 'XLSX_BASE_STYLE_PATCH_SKIPPED',
      feature: 'style',
      message:
        status === 'patched'
          ? 'Supported base cell styles written to XLSX'
          : 'Base cell styles could not be written within the verified XLSX repacking profile',
      action: status === 'patched' ? 'preserved' : 'dropped',
      severity: status === 'patched' ? 'info' : 'warning',
      sheetId: id,
      count: targets.size,
    });
  }
}

function cellFormats(xml: string) {
  const root = directXmlChildren(xml, 'styleSheet', 4, (name) =>
    ['fonts', 'fills', 'borders', 'cellXfs'].includes(name),
  );
  if (root?.fields.get('xmlns') !== namespace || root.children.length !== 4) return;
  const [fonts, fills, borders, xfs] = root.children;
  if (
    fonts.name !== 'fonts' ||
    fonts.fields?.size !== 1 ||
    fonts.fields.get('count') !== '1' ||
    fills.name !== 'fills' ||
    fills.fields?.size !== 1 ||
    fills.fields.get('count') !== '2' ||
    borders.xml !==
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' ||
    xfs.name !== 'cellXfs' ||
    xfs.fields?.size !== 1
  )
    return;
  const sourceFont = directXmlChildren(fonts.xml, 'fonts', 1)?.children[0];
  const sourceFills = directXmlChildren(fills.xml, 'fills', 2)?.children;
  const formats = directXmlChildren(xfs.xml, 'cellXfs', 65536)?.children;
  if (
    sourceFont?.xml !==
      '<font><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' ||
    sourceFills?.map(({ xml }) => xml).join('') !==
      '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' ||
    !formats?.length ||
    xfs.fields.get('count') !== String(formats.length)
  )
    return;
  const keys = new Set(['numFmtId', 'fontId', 'fillId', 'borderId', 'xfId', 'applyNumberFormat']);
  if (
    formats.some(
      ({ name, fields, body, xml }) =>
        name !== 'xf' ||
        !fields ||
        body.trim() ||
        !xml.endsWith('/>') ||
        [...fields.keys()].some((key) => !keys.has(key)) ||
        ['fontId', 'fillId', 'borderId', 'xfId'].some((key) => fields.get(key) !== '0') ||
        !/^\d{1,10}$/.test(fields.get('numFmtId') ?? '') ||
        ![undefined, '1'].includes(fields.get('applyNumberFormat')),
    )
  )
    return;
  return { fonts, fills, borders, xfs, formats };
}

function patchCells(
  xml: string,
  targets: SheetStyles['targets'],
  indexFor: (style: VisualStyle, base: number) => number | undefined,
) {
  const root = directXmlChildren(xml, 'worksheet', 1, (name) => name === 'sheetData');
  const table = root?.children[0];
  if (root?.fields.get('xmlns') !== namespace || table?.fields?.size !== 0) return;
  const start = xml.indexOf(table.xml);
  if (start < 0 || xml.indexOf(table.xml, start + table.xml.length) >= 0) return;
  const output: string[] = [];
  const location = { start: 0, end: 0 };
  let offset = 0;
  const visited = new Set<string>();
  const stack: string[] = [];
  let row: string | undefined;
  for (const tag of elementTags(table.xml, location)) {
    const node = /^<(\/?)([\w.:-]+)(?=[\s/>])/.exec(tag);
    if (!node) return;
    const [, closing, name] = node;
    if (closing) {
      if (stack.pop() !== name) return;
      continue;
    }
    if (name === 'row' && stack.length === 1) {
      row = /^<row r="([1-9][0-9]*)"(?=[\s/>])/.exec(tag)?.[1];
      if (!row) return;
    }
    if (name === 'c' && stack.length === 2 && stack[1] === 'row') {
      // The pinned writer uses a canonical cell address and emits attributes before any content.
      const cell =
        /^<c r="([A-Z]{1,3}[1-9]\d*)"( s="(\d+)")?(?: t="[a-z]+")?(?: cm="1")?(?: xml:space="preserve")?\/?>$/.exec(
          tag,
        );
      if (!cell) return;
      const [, ref, baseAttribute, base] = cell;
      const style = targets.get(ref);
      if (style) {
        if (visited.has(ref) || /[0-9]+$/.exec(ref)?.[0] !== row) return;
        visited.add(ref);
        const index = indexFor(style, Number(base ?? 0));
        if (index === undefined) return;
        const patched = baseAttribute
          ? tag.replace(baseAttribute, ` s="${index}"`)
          : tag.replace(`r="${ref}"`, `r="${ref}" s="${index}"`);
        output.push(table.xml.slice(offset, location.start), patched);
        offset = location.end;
      }
    }
    if (!tag.endsWith('/>')) stack.push(name);
  }
  if (stack.length || visited.size !== targets.size) return;
  output.push(table.xml.slice(offset));
  return xml.slice(0, start) + output.join('') + xml.slice(start + table.xml.length);
}

/** Prepare every changed part before committing any changes to the archive. */
export function patchBaseStyles(
  styles: string,
  mappings: Map<string, string>,
  plan: ReturnType<typeof planBaseStyleExport>,
  readXml: (path: string) => string,
) {
  if (styles.length > stylesheetBudget) return;
  const table = cellFormats(styles);
  if (!table) return;
  const fonts = new Map<string, number>();
  const fills = new Map<string, number>();
  const borders = new Map<string, number>();
  const formats = new Map<string, number>();
  const indices = new WeakMap<VisualStyle, Map<number, number>>();
  const indexFor = (style: VisualStyle, base: number) => {
    let variants = indices.get(style);
    if (!variants) {
      variants = new Map();
      indices.set(style, variants);
    }
    const known = variants.get(base);
    if (known !== undefined) return known;
    const original = table.formats[base];
    if (!original) return;
    const font =
      boolean('b', style.bold) +
      boolean('i', style.italic) +
      boolean('strike', style.strike) +
      (style.underline === undefined ? '' : `<u val="${style.underline ? 'single' : 'none'}"/>`);
    let fontId = 0;
    if (font || style.color || style.fontSize !== undefined) {
      const color = style.color ? `<color rgb="${rgb(style.color)}"/>` : '<color theme="1"/>';
      // Preserve the distinction between an explicit 12 pt size and the writer's default.
      const size = style.fontSize === 16 ? '12.0' : String((style.fontSize ?? 16) * 0.75);
      const record = `<font>${font}<sz val="${size}"/>${color}<name val="Calibri"/><family val="2"/><scheme val="minor"/></font>`;
      fontId = fonts.get(record) ?? fonts.size + 1;
      fonts.set(record, fontId);
    }
    let fillId = 0;
    if (style.background) {
      const record = `<fill><patternFill patternType="solid"><fgColor rgb="${rgb(style.background)}"/><bgColor indexed="64"/></patternFill></fill>`;
      fillId = fills.get(record) ?? fills.size + 2;
      fills.set(record, fillId);
    }
    const alignment =
      (style.align ? ` horizontal="${style.align}"` : '') +
      (style.verticalAlign
        ? ` vertical="${style.verticalAlign === 'middle' ? 'center' : style.verticalAlign}"`
        : '') +
      (style.wrap === undefined ? '' : ` wrapText="${style.wrap ? 1 : 0}"`);
    let borderId = 0;
    if (style.border) {
      const color = style.borderColor ? rgb(style.borderColor) : XLSX_DIRECT_BORDER_RGB;
      const sides = XLSX_BORDER_EDGES.map(
        (edge) => `<${edge} style="thin"><color rgb="${color}"/></${edge}>`,
      );
      const record = `<border>${sides.join('')}<diagonal/></border>`;
      borderId = borders.get(record) ?? borders.size + 1;
      borders.set(record, borderId);
    }
    let entry = original.xml
      .replace('fontId="0"', `fontId="${fontId}"`)
      .replace('fillId="0"', `fillId="${fillId}"`)
      .replace('borderId="0"', `borderId="${borderId}"`);
    const apply =
      (fontId ? ' applyFont="1"' : '') +
      (fillId ? ' applyFill="1"' : '') +
      (borderId ? ' applyBorder="1"' : '') +
      (alignment ? ` applyAlignment="1"><alignment${alignment}/></xf>` : '/>');
    entry = entry.slice(0, -2) + apply;
    const index = formats.get(entry) ?? table.formats.length + formats.size;
    if (index >= 65490) return;
    formats.set(entry, index);
    variants.set(base, index);
    return index;
  };
  const worksheets = new Map<string, string>();
  let remaining = [...plan.sheets.values()].filter(({ targets }) => targets.size).length;
  for (const [path, name] of mappings) {
    const targets = plan.sheets.get(name)?.targets;
    if (!targets?.size) continue;
    const worksheet = patchCells(readXml(path), targets, indexFor);
    if (!worksheet) return;
    worksheets.set(path, worksheet);
    remaining--;
  }
  if (remaining) return;
  const append = (xml: string, name: string, count: number, entries: Map<string, number>) =>
    xml
      .replace(`count="${count}"`, `count="${count + entries.size}"`)
      .replace(`</${name}>`, `${[...entries.keys()].join('')}</${name}>`);
  const stylesheet = styles
    .replace(table.fonts.xml, append(table.fonts.xml, 'fonts', 1, fonts))
    .replace(table.fills.xml, append(table.fills.xml, 'fills', 2, fills))
    .replace(table.borders.xml, append(table.borders.xml, 'borders', 1, borders))
    .replace(table.xfs.xml, append(table.xfs.xml, 'cellXfs', table.formats.length, formats));
  if (stylesheet.length > stylesheetBudget) return;
  return { worksheets, stylesheet };
}
