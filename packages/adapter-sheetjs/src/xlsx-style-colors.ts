export type ColorPalette = ReadonlyArray<string | undefined>;
export type StyleColors = { theme?: ColorPalette; indexed?: ColorPalette };

export const DEFAULT_INDEXED_COLORS = [
  '000000',
  'ffffff',
  'ff0000',
  '00ff00',
  '0000ff',
  'ffff00',
  'ff00ff',
  '00ffff',
  '000000',
  'ffffff',
  'ff0000',
  '00ff00',
  '0000ff',
  'ffff00',
  'ff00ff',
  '00ffff',
  '800000',
  '008000',
  '000080',
  '808000',
  '800080',
  '008080',
  'c0c0c0',
  '808080',
  '9999ff',
  '993366',
  'ffffcc',
  'ccffff',
  '660066',
  'ff8080',
  '0066cc',
  'ccccff',
  '000080',
  'ff00ff',
  'ffff00',
  '00ffff',
  '800080',
  '800000',
  '008080',
  '0000ff',
  '00ccff',
  'ccffff',
  'ccffcc',
  'ffff99',
  '99ccff',
  'ff99cc',
  'cc99ff',
  'ffcc99',
  '3366ff',
  '33cccc',
  '99cc00',
  'ffcc00',
  'ff9900',
  'ff6600',
  '666699',
  '969696',
  '003366',
  '339966',
  '003300',
  '333300',
  '993300',
  '993366',
  '333399',
  '333333',
].map((rgb) => `#${rgb}`);

// Adjust lightness while keeping the original hue and saturation. RGB channel
// distances from the minimum are proportional to HSL chroma at either lightness.
function tintRgb(rgb: string, tint: number): string {
  if (tint === 0) return rgb;
  const channels = [1, 3, 5].map(
    (offset) => Number.parseInt(rgb.slice(offset, offset + 2), 16) / 255,
  );
  const min = Math.min(...channels);
  const max = Math.max(...channels);
  const lightness = (min + max) / 2;
  const next = tint < 0 ? lightness * (1 + tint) : lightness + (1 - lightness) * tint;
  const ratio = max === min ? 0 : (1 - Math.abs(2 * next - 1)) / (1 - Math.abs(2 * lightness - 1));
  const floor = next - ((max - min) * ratio) / 2;
  return `#${channels
    .map((channel) =>
      Math.round(Math.min(1, Math.max(0, floor + (channel - min) * ratio)) * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`;
}

export function resolveStyleColor(fields?: Map<string, string>, colors?: StyleColors) {
  if (
    !fields ||
    [...fields.keys()].some((key) => !['rgb', 'theme', 'indexed', 'tint'].includes(key))
  )
    return;
  const argb = fields.get('rgb');
  const theme = fields.get('theme');
  const indexed = fields.get('indexed');
  const rawTint = fields.get('tint');
  if (
    Number(argb !== undefined) + Number(theme !== undefined) + Number(indexed !== undefined) !==
      1 ||
    (rawTint !== undefined &&
      (rawTint.length > 50 || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?$/i.test(rawTint)))
  )
    return;
  const tint = Number(rawTint ?? 0);
  if (!Number.isFinite(tint) || tint < -1 || tint > 1) return;
  let rgb: string | undefined;
  if (argb !== undefined && /^FF[\dA-F]{6}$/i.test(argb)) rgb = `#${argb.slice(2).toLowerCase()}`;
  else if (theme !== undefined && /^(?:[0-9]|1[01])$/.test(theme))
    rgb = colors?.theme?.[Number(theme)];
  else if (indexed !== undefined && /^(?:\d|[1-5]\d|6[0-3])$/.test(indexed))
    rgb = colors?.indexed?.[Number(indexed)];
  if (rgb) return { rgb: tintRgb(rgb, tint), fixed: argb === undefined || tint !== 0 };
}
