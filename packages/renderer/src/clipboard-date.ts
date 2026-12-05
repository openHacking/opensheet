import { formatValue, OpenSheetError, type WorkbookFile } from '@opensheetjs/core';

export type DateSystem = WorkbookFile['dateSystem'];
const epochOffset1904 = 1462;
const afterLastDate = 2_958_466;
const calendarFormat = /^(?:yyyy-mm-dd|m{1,2}\/d{1,2}\/(?:yyyy|yy))(?:[ T]h{1,2}:mm(?::ss)?)?$/i;

/** Calc's default 1899-12-30 epoch follows the Gregorian calendar. */
export function fromCalcClipboardDate(value: number, system: DateSystem): number | undefined {
  if (!(value >= 2 && value < afterLastDate)) return;
  const offset = system === '1904' ? epochOffset1904 : value < 61 ? 1 : 0;
  const serial = value - offset;
  if (serial >= 0 && serial + offset === value) return serial;
}

export function toCalcClipboardDate(value: number, system: DateSystem): number | undefined {
  const offset = system === '1904' ? epochOffset1904 : value < 60 ? 1 : 0;
  const serial = value + offset;
  // Serial zero and the fictional leap day in 1900 have no matching date.
  if (fromCalcClipboardDate(serial, system) === value) return serial;
}

export function rebaseClipboardDate(
  value: number,
  format: string,
  source: DateSystem,
  target: DateSystem,
): number {
  if (source === target || !calendarFormat.test(format.replace(/\\([-:/ ])/g, '$1'))) return value;
  // Both date systems agree on the calendar from 1904-01-01 onward.
  const shift = source === '1904' ? epochOffset1904 : -epochOffset1904;
  const converted = value + shift;
  const last = target === '1900' ? afterLastDate : afterLastDate - epochOffset1904;
  if (!(converted >= 0 && converted < last) || value < 0)
    throw new OpenSheetError(
      'INVALID_ARGUMENT',
      'A copied date is outside the destination workbook’s date range',
    );
  if (
    Math.floor(converted) !== Math.floor(value) + shift ||
    formatValue(value, format, source) !== formatValue(converted, format, target)
  )
    throw new OpenSheetError(
      'INVALID_ARGUMENT',
      'A copied date cannot keep its displayed time in the destination workbook',
    );
  return converted;
}
