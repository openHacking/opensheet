import { assert, checkPrintAxisBounds, type PrintLayout } from '@opensheetjs/core';

export type PrintTrack = { index: number; size: number };

export const printPixelsPerInch = 96;
const mm = printPixelsPerInch / 25.4;
const paperSizes = {
  A4: [210 * mm, 297 * mm],
  A5: [148 * mm, 210 * mm],
  letter: [8.5 * printPixelsPerInch, 11 * printPixelsPerInch],
} as const;
export const printMargin = 40;
export const defaultPrintMarginInches = printMargin / printPixelsPerInch;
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
  const bodyStart = checkPrintAxisBounds(start, end, repeats, breaks);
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

/** Count automatic page breaks without allocating pages during scale search. */
export function fitsPrintAxis(
  body: readonly PrintTrack[],
  titleSize: number,
  capacity: number,
  limit: number,
) {
  if (titleSize > capacity) return false;
  let pages = 1;
  let used = titleSize;
  for (const track of body) {
    if (used + track.size > capacity) {
      if (++pages > limit || titleSize + track.size > capacity) return false;
      used = titleSize;
    }
    used += track.size;
  }
  return true;
}
