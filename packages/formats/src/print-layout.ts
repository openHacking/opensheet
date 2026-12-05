import { assert } from '@opensheetjs/core';

export type PrintLayout = {
  paper?: 'A4' | 'A5' | 'letter';
  orientation?: 'portrait' | 'landscape';
  /** A percentage from 60 to 150, or shrink to one page wide at up to 100%. */
  scale?: number | 'fit-width';
  /** Zero-based, half-open spans. A title span can precede or start the print area. */
  repeatRows?: readonly [start: number, end: number];
  repeatColumns?: readonly [start: number, end: number];
  /** Zero-based positions of the first row or column after each manual break. */
  rowBreaks?: readonly number[];
  columnBreaks?: readonly number[];
};

export type PrintTrack = { index: number; size: number };

const inch = 96;
const mm = inch / 25.4;
const paperSizes = {
  A4: [210 * mm, 297 * mm],
  A5: [148 * mm, 210 * mm],
  letter: [8.5 * inch, 11 * inch],
} as const;
export const printMargin = 40;
export const printHeaderHeight = 24;
export const maxPrintPages = 200;

export function printPaper(layout: PrintLayout) {
  const paper = layout.paper ?? 'A4';
  const orientation = layout.orientation ?? 'portrait';
  assert(Object.hasOwn(paperSizes, paper), 'INVALID_ARGUMENT', 'Unknown print paper');
  assert(
    orientation === 'portrait' || orientation === 'landscape',
    'INVALID_ARGUMENT',
    'Unknown print orientation',
  );
  const [short, long] = paperSizes[paper];
  const [width, height] = orientation === 'landscape' ? [long, short] : [short, long];
  return { paper, orientation, width, height };
}

export function printAxis(
  start: number,
  end: number,
  repeats: readonly [number, number] | undefined,
  breaks: readonly number[] | undefined,
  trackSize: (index: number) => number,
) {
  if (repeats !== undefined)
    assert(
      Array.isArray(repeats) &&
        repeats.length === 2 &&
        repeats.every(Number.isSafeInteger) &&
        repeats[0] >= 0 &&
        repeats[0] < repeats[1] &&
        (repeats[1] <= start || (repeats[0] === start && repeats[1] <= end)),
      'INVALID_RANGE',
      'Repeated titles must precede or start the print area',
    );

  const bodyStart = Math.max(start, repeats?.[1] ?? start);
  if (breaks !== undefined)
    assert(
      Array.isArray(breaks) &&
        breaks.length <= end - bodyStart &&
        Array.from(breaks).every(
          (index) => Number.isSafeInteger(index) && index > bodyStart && index < end,
        ),
      'INVALID_RANGE',
      'Page breaks must be between cells in the print body',
    );
  const visibleTracks = (first: number, last: number) => {
    const tracks: PrintTrack[] = [];
    for (let index = first; index < last; index++) {
      const size = trackSize(index);
      if (size > 0) tracks.push({ index, size });
    }
    return tracks;
  };
  return {
    titles: repeats ? visibleTracks(repeats[0], repeats[1]) : [],
    body: visibleTracks(bodyStart, end),
    breaks: Array.from(new Set(breaks)).sort((a, b) => a - b),
  };
}

export function paginatePrintAxis(axis: ReturnType<typeof printAxis>, capacity: number) {
  const titleSize = totalPrintSize(axis.titles);
  assert(titleSize <= capacity, 'LIMIT_EXCEEDED', 'Repeated titles are too large to print');
  const pages: PrintTrack[][] = [];
  let start = 0;
  let size = titleSize;
  let nextBreak = 0;
  for (const [position, track] of axis.body.entries()) {
    const limit = axis.breaks[nextBreak];
    if (
      position > start &&
      ((limit !== undefined && track.index >= limit) || size + track.size > capacity)
    ) {
      pages.push([...axis.titles, ...axis.body.slice(start, position)]);
      assert(pages.length < maxPrintPages, 'LIMIT_EXCEEDED', 'Too many print pages');
      start = position;
      size = titleSize;
    }
    // A break inside several hidden tracks belongs before the next visible track.
    while (axis.breaks[nextBreak] !== undefined && axis.breaks[nextBreak] <= track.index)
      nextBreak++;
    assert(
      size + track.size <= capacity,
      'LIMIT_EXCEEDED',
      'A row or column is too large for the printable page at this scale',
    );
    size += track.size;
  }
  pages.push([...axis.titles, ...axis.body.slice(start)]);
  assert(pages[0].length > 0, 'INVALID_RANGE', 'The print area has no visible cells');
  return pages;
}

export function totalPrintSize(tracks: readonly PrintTrack[]) {
  return tracks.reduce((sum, track) => sum + track.size, 0);
}
