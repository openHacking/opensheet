import type { WorkbookFile } from '@opensheetjs/core';

type DateSystem = WorkbookFile['dateSystem'];
const calcEpochOffset1904 = 1462;
const afterLastDate = 2_958_466;

/** Calc's default 1899-12-30 epoch follows the Gregorian calendar. */
export function fromCalcClipboardDate(value: number, system: DateSystem): number | undefined {
  if (!(value >= 2 && value < afterLastDate)) return;
  const offset = system === '1904' ? calcEpochOffset1904 : value < 61 ? 1 : 0;
  const serial = value - offset;
  if (serial >= 0 && serial + offset === value) return serial;
}

export function toCalcClipboardDate(value: number, system: DateSystem): number | undefined {
  const offset = system === '1904' ? calcEpochOffset1904 : value < 60 ? 1 : 0;
  const serial = value + offset;
  // Serial zero and the fictional leap day in 1900 have no matching date.
  if (fromCalcClipboardDate(serial, system) === value) return serial;
}
