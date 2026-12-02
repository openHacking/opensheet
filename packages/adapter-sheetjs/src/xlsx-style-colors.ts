export type ThemeColors = ReadonlyArray<string | undefined>;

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

export function resolveStyleColor(fields?: Map<string, string>, palette?: ThemeColors) {
  if (!fields || [...fields.keys()].some((key) => !['rgb', 'theme', 'tint'].includes(key))) return;
  const argb = fields.get('rgb');
  const index = fields.get('theme');
  const rawTint = fields.get('tint');
  if (
    (argb === undefined) === (index === undefined) ||
    (rawTint !== undefined &&
      (rawTint.length > 50 || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?$/i.test(rawTint)))
  )
    return;
  const tint = Number(rawTint ?? 0);
  if (!Number.isFinite(tint) || tint < -1 || tint > 1) return;
  const rgb =
    argb && /^FF[\dA-F]{6}$/i.test(argb)
      ? `#${argb.slice(2).toLowerCase()}`
      : index !== undefined && /^(?:[0-9]|1[01])$/.test(index)
        ? palette?.[Number(index)]
        : undefined;
  if (rgb) return { rgb: tintRgb(rgb, tint), fixed: index !== undefined || tint !== 0 };
}
