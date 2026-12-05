import type { WorkbookFile } from '@opensheetjs/core';
import { isXlsxDecimalBound, parseXlsxDecimalLiteral } from './validation-decimal.js';

type DateSystem = WorkbookFile['dateSystem'];
const day = 86_400_000;

export function serialFromUtc(time: number, system: DateSystem): number {
  if (system === '1904') return (time - Date.UTC(1904, 0, 1)) / day;
  const days = (time - Date.UTC(1899, 11, 31)) / day;
  return days + (days >= 60 ? 1 : 0);
}

export function xlsxDateEnd(system: DateSystem): number {
  return system === '1904' ? 2_957_004 : 2_958_466;
}

export function isXlsxDateBound(value: number, system: DateSystem): boolean {
  return value >= 0 && value < xlsxDateEnd(system) && isXlsxDecimalBound(value);
}

/** Fold a literal calendar date in the source epoch without evaluating a workbook formula. */
export function parseXlsxDateBound(input: string, system: DateSystem): number | undefined {
  const literal = parseXlsxDecimalLiteral(input);
  if (literal !== undefined) return isXlsxDateBound(literal, system) ? literal : undefined;

  const match = /^DATE\(\s*([1-9]\d{3})\s*,\s*(\d{1,2})\s*,\s*(\d{1,2})\s*\)$/i.exec(input.trim());
  if (!match) return;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const date = Number(match[3]);
  if (year < (system === '1904' ? 1904 : 1900)) return;
  const time = Date.UTC(year, month - 1, date);
  const verified = new Date(time);
  if (
    verified.getUTCFullYear() !== year ||
    verified.getUTCMonth() !== month - 1 ||
    verified.getUTCDate() !== date
  )
    return;
  const serial = serialFromUtc(time, system);
  if (isXlsxDateBound(serial, system)) return serial;
}
