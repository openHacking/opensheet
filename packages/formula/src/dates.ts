import { number } from './coercion.js';
import { fail } from './errors.js';
import type { FormulaValue } from './types.js';

export type DateSystem = '1900' | '1904';
const DAY = 86400000;
const SECONDS_PER_DAY = DAY / 1000;
const epoch = (system: DateSystem) =>
  Date.UTC(system === '1904' ? 1904 : 1899, system === '1904' ? 0 : 11, system === '1904' ? 1 : 31);
const maximum = (system: DateSystem) => (system === '1904' ? 2957003 : 2958465);
function valid(serial: number, system: DateSystem) {
  if (!Number.isFinite(serial) || serial < 0 || serial >= maximum(system) + 1) fail('#NUM!');
  return serial;
}
function fromUTC(time: number, system: DateSystem) {
  const serial = (time - epoch(system)) / DAY;
  return serial + (system === '1900' && serial >= 60 ? 1 : 0);
}
function utcDay(day: number, system: DateSystem): Date {
  // In the Gregorian calendar, the fictional serial 60 shares February 28.
  return new Date(epoch(system) + (day - (system === '1900' && day >= 60 ? 1 : 0)) * DAY);
}
function parts(serial: number, system: DateSystem): [number, number, number] {
  const day = Math.floor(valid(serial, system));
  if (system === '1900' && day === 0) return [1900, 1, 0];
  if (system === '1900' && day === 60) return [1900, 2, 29];
  const date = utcDay(day, system);
  return [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate()];
}
function serial(value: FormulaValue, system: DateSystem): number {
  if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const [year, month, day] = value.split('-').map(Number);
    if (system === '1900' && value === '1900-02-29') return 60;
    const date = new Date(0);
    date.setUTCFullYear(year, month - 1, day);
    date.setUTCHours(0, 0, 0, 0);
    if (
      date.getUTCFullYear() !== year ||
      date.getUTCMonth() + 1 !== month ||
      date.getUTCDate() !== day
    )
      fail();
    return valid(fromUTC(date.getTime(), system), system);
  }
  return valid(number(value), system);
}

function shiftMonth(values: FormulaValue[], system: DateSystem, endOfMonth: boolean) {
  const start = serial(values[0], system);
  // Month arithmetic uses the real epoch for serial zero in the 1900 system.
  const [year, month, day] = system === '1900' && start < 1 ? [1899, 12, 31] : parts(start, system);
  const index = year * 12 + month - 1 + Math.trunc(number(values[1]));
  const minimum = system === '1900' ? 1900 * 12 - 1 : 1904 * 12;
  if (index < minimum || index >= 10000 * 12) fail('#NUM!');

  const targetYear = Math.floor(index / 12);
  const targetMonth = index % 12;
  const compatibilityFebruary = system === '1900' && targetYear === 1900 && targetMonth === 1;
  const lastDay = compatibilityFebruary
    ? 29
    : new Date(Date.UTC(targetYear, targetMonth + 1, 0)).getUTCDate();
  const targetDay = endOfMonth ? lastDay : Math.min(day, lastDay);
  if (compatibilityFebruary && targetDay === 29) return 60;
  return valid(fromUTC(Date.UTC(targetYear, targetMonth, targetDay), system), system);
}

function weekStart(mode: number): number {
  if (mode === 1) return 0;
  if (mode === 2) return 1;
  if (mode >= 11 && mode <= 17) return (mode - 10) % 7;
  return fail('#NUM!');
}

function evaluateWeek(name: string, values: FormulaValue[], system: DateSystem) {
  const day = Math.floor(serial(values[0], system));
  const mode = values.length === 1 ? 1 : Math.trunc(number(values[1]));
  if (name === 'WEEKDAY') {
    // The 1900 system counts the fictional leap day in its weekday sequence.
    const weekday = (day + (system === '1900' ? 6 : 5)) % 7;
    if (mode === 3) return (weekday + 6) % 7;
    return 1 + ((weekday - weekStart(mode) + 7) % 7);
  }

  const date = utcDay(day, system);
  if (name === 'ISOWEEKNUM' || mode === 21) {
    // Thursday determines the ISO week-year, even across a calendar-year boundary.
    date.setUTCDate(date.getUTCDate() + 3 - ((date.getUTCDay() + 6) % 7));
    return 1 + Math.floor((date.getTime() - Date.UTC(date.getUTCFullYear(), 0, 1)) / (7 * DAY));
  }

  const yearStart = new Date(Date.UTC(date.getUTCFullYear(), 0, 1));
  const offset = (yearStart.getUTCDay() - weekStart(mode) + 7) % 7;
  return 1 + Math.floor(((date.getTime() - yearStart.getTime()) / DAY + offset) / 7);
}

function timeValue(value: FormulaValue) {
  if (typeof value !== 'string') return fail();
  const match = /^(\d{1,2}):([0-5]\d)(?::([0-5]\d(?:\.\d{1,3})?))?$/.exec(value.trim());
  if (!match || Number(match[1]) > 23) return fail();
  return (
    (Number(match[1]) * 3600 + Number(match[2]) * 60 + Number(match[3] ?? 0)) / SECONDS_PER_DAY
  );
}

export function evaluateDate(
  name: string,
  values: FormulaValue[],
  system: DateSystem,
  readClock: () => number,
): FormulaValue | undefined {
  if (name === 'TODAY' || name === 'NOW') {
    const instant = readClock();
    const time = name === 'TODAY' ? Math.floor(instant / DAY) * DAY : instant;
    return valid(fromUTC(time, system), system);
  }
  if (name === 'DATE') {
    let year = Math.trunc(number(values[0]));
    const month = Math.trunc(number(values[1]));
    const day = Math.trunc(number(values[2]));
    if (year < 0 || year > 9999) fail('#NUM!');
    if (year < 1900) year += 1900;
    const first = new Date(0);
    first.setUTCFullYear(year, month - 1, 1);
    first.setUTCHours(0, 0, 0, 0);
    return valid(fromUTC(first.getTime(), system) + day - 1, system);
  }
  if (name === 'DAYS') return serial(values[0], system) - serial(values[1], system);
  if (name === 'EDATE' || name === 'EOMONTH') return shiftMonth(values, system, name === 'EOMONTH');
  if (name === 'WEEKDAY' || name === 'WEEKNUM' || name === 'ISOWEEKNUM')
    return evaluateWeek(name, values, system);
  if (name === 'TIME') {
    const [hour, minute, second] = values.map(number);
    if ([hour, minute, second].some((value) => value < 0 || value > 32767)) fail('#NUM!');
    const total = Math.trunc(hour) * 3600 + Math.trunc(minute) * 60 + Math.trunc(second);
    return (total % SECONDS_PER_DAY) / SECONDS_PER_DAY;
  }
  if (name === 'TIMEVALUE') return timeValue(values[0]);
  if (name === 'HOUR' || name === 'MINUTE' || name === 'SECOND') {
    const input = values[0];
    const value =
      typeof input === 'string' && input.includes(':') ? timeValue(input) : serial(input, system);
    // Match the workbook's seconds display, including a carry across midnight.
    const seconds = Math.round(value * SECONDS_PER_DAY) % SECONDS_PER_DAY;
    if (name === 'HOUR') return Math.floor(seconds / 3600);
    if (name === 'MINUTE') return Math.floor((seconds % 3600) / 60);
    return seconds % 60;
  }
  const index = ['YEAR', 'MONTH', 'DAY'].indexOf(name);
  if (index < 0) return undefined;
  return parts(serial(values[0], system), system)[index];
}
