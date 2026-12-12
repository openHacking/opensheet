import { number, truth } from './coercion.js';
import { fail } from './errors.js';
import { area, cell } from './ranges.js';
import type { AST, FormulaValue } from './types.js';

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
function isoDate(value: string, system: DateSystem): number {
  const [year, month, day] = value.split('-').map(Number);
  if (system === '1900' && value === '1900-02-29') return 60;
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() + 1 !== month ||
    date.getUTCDate() !== day
  )
    fail();
  return fromUTC(date.getTime(), system);
}
function serial(value: FormulaValue, system: DateSystem): number {
  if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value))
    return valid(isoDate(value, system), system);
  return valid(number(value), system);
}

function daysInMonth(year: number, month: number, system: DateSystem): number {
  return system === '1900' && year === 1900 && month === 2
    ? 29
    : new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function dateDifference(values: FormulaValue[], system: DateSystem): number {
  const start = Math.floor(serial(values[0], system));
  const end = Math.floor(serial(values[1], system));
  const interval = values[2];
  if (typeof interval !== 'string' || interval.length > 2) return fail();
  const unit = interval.toUpperCase();
  if (!['D', 'M', 'Y', 'MD', 'YM', 'YD'].includes(unit)) return fail();
  if (start > end) return fail('#NUM!');
  if (unit === 'D' || start === end) return end - start;

  // Use the real epoch for month arithmetic at serial zero, as in EDATE.
  const [startYear, startMonth, startDay] =
    system === '1900' && start === 0 ? [1899, 12, 31] : parts(start, system);
  const [endYear, endMonth, endDay] = parts(end, system);
  const earlierDay = endDay < startDay;
  const months = (endYear - startYear) * 12 + endMonth - startMonth - Number(earlierDay);
  if (unit === 'M') return months;
  if (unit === 'YM') return months % 12;
  const years = Math.floor(months / 12);
  if (unit === 'Y') return years;
  if (unit === 'MD') {
    if (!earlierDay) return endDay - startDay;
    const previousYear = endMonth === 1 ? endYear - 1 : endYear;
    const previousMonth = endMonth === 1 ? 12 : endMonth - 1;
    return daysInMonth(previousYear, previousMonth, system) + endDay - startDay;
  }
  // Keep the original day offset, including roll-over for a missing anniversary day.
  const anniversaryMonth = fromUTC(Date.UTC(startYear + years, startMonth - 1, 1), system);
  return end - (anniversaryMonth + startDay - 1);
}

function days360(values: FormulaValue[], system: DateSystem): number {
  const [startYear, startMonth, startDay] = parts(serial(values[0], system), system);
  const [endYear, endMonth, endDay] = parts(serial(values[1], system), system);
  const european = values.length === 3 && truth(values[2]);
  // OpenFormula's US method retains operand order and adjusts the last day of February at the start.
  const adjustedStart =
    startDay === 31 ||
    (!european && startMonth === 2 && startDay === daysInMonth(startYear, startMonth, system))
      ? 30
      : startDay;
  const adjustedEnd = endDay === 31 && (european || adjustedStart === 30) ? 30 : endDay;
  return (endYear - startYear) * 360 + (endMonth - startMonth) * 30 + adjustedEnd - adjustedStart;
}

function yearFraction(values: FormulaValue[], system: DateSystem): number {
  const a = Math.floor(serial(values[0], system));
  const b = Math.floor(serial(values[1], system));
  const basis = values.length === 2 ? 0 : Math.trunc(number(values[2]));
  if (basis < 0 || basis > 4) fail('#NUM!');
  const start = Math.min(a, b),
    end = Math.max(a, b);
  if (start === end) return 0;
  if (basis === 2 || basis === 3) return (end - start) / (basis === 2 ? 360 : 365);
  const [startYear, startMonth, startDay] = parts(start, system);
  const [endYear, endMonth, endDay] = parts(end, system);
  if (basis === 1) {
    const years = endYear - startYear + 1;
    const startMonthDay = startMonth * 32 + startDay;
    const endMonthDay = endMonth * 32 + endDay;
    if (years > 2 || (years === 2 && endMonthDay > startMonthDay)) {
      // OpenFormula averages whole calendar years for spans longer than a year.
      const days = (Date.UTC(endYear + 1, 0, 1) - Date.UTC(startYear, 0, 1)) / DAY;
      const compatibilityDay = system === '1900' && startYear === 1900 ? 1 : 0;
      return ((end - start) * years) / (days + compatibilityDay);
    }
    const leapStart = daysInMonth(startYear, 2, system) === 29;
    const leapEnd = daysInMonth(endYear, 2, system) === 29;
    const february29 = 2 * 32 + 29;
    const leapBasis =
      (years === 2 && leapStart) ||
      (leapEnd && endMonthDay >= february29 && (years === 2 || startMonthDay <= february29));
    return (end - start) / (leapBasis ? 366 : 365);
  }

  // Procedure A handles February after adjusting the 31st; European 30/360 only adjusts the 31st.
  let first = Math.min(startDay, 30),
    last = endDay;
  if (last === 31 && (basis === 4 || first === 30)) last = 30;
  if (basis === 0 && startMonth === 2 && startDay === daysInMonth(startYear, 2, system)) {
    first = 30;
    if (endMonth === 2 && endDay === daysInMonth(endYear, 2, system)) last = 30;
  }
  return ((endYear - startYear) * 360 + (endMonth - startMonth) * 30 + last - first) / 360;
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
  const lastDay = daysInMonth(targetYear, targetMonth + 1, system);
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

// The 1900 system counts the fictional leap day in its weekday sequence.
const weekdayOf = (day: number, system: DateSystem) => (day + (system === '1900' ? 6 : 5)) % 7;

function evaluateWeek(name: string, values: FormulaValue[], system: DateSystem) {
  const day = Math.floor(serial(values[0], system));
  const mode = values.length === 1 ? 1 : Math.trunc(number(values[1]));
  if (name === 'WEEKDAY') {
    const weekday = weekdayOf(day, system);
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

function lowerBound(sorted: readonly number[], target: number): number {
  let first = 0;
  let end = sorted.length;
  while (first < end) {
    const mid = Math.floor((first + end) / 2);
    if (sorted[mid] < target) first = mid + 1;
    else end = mid;
  }
  return first;
}

const defaultWeekend = '0000011';

function weekendMask(value: FormulaValue): string {
  if (value === null) return defaultWeekend;
  if (typeof value === 'string') {
    if (value.length !== 7 || /[^01]/.test(value)) return fail();
    return value;
  }
  const code = number(value);
  if (!Number.isInteger(code) || !((code >= 1 && code <= 7) || (code >= 11 && code <= 17)))
    return fail('#NUM!');
  const mask = code <= 7 ? defaultWeekend : '0000001';
  const split = code <= 7 ? 8 - code : 18 - code;
  return mask.slice(split) + mask.slice(0, split);
}

export function* calendar(
  name: string,
  args: AST[],
  system: DateSystem,
): Generator<AST, FormulaValue, FormulaValue> {
  const start = Math.floor(serial(yield args[0], system));
  const second = yield args[1];
  const shift = name === 'WORKDAY' || name === 'WORKDAY.INTL';
  const international = name.endsWith('.INTL');
  const endOrOffset = shift ? Math.trunc(number(second)) : Math.floor(serial(second, system));
  const weekend = international && args[2] ? weekendMask(yield args[2]) : defaultWeekend;
  const workdaysPerWeek = weekend.replaceAll('1', '').length;
  if (shift && workdaysPerWeek === 0) fail();
  const isWorkday = (day: number) => weekend[(weekdayOf(day, system) + 6) % 7] === '0';
  const holidays = new Set<number>();
  const addHoliday = (value: FormulaValue) => {
    if (value === null || value === '') return;
    const day = Math.floor(serial(value, system));
    if (isWorkday(day)) holidays.add(day);
  };
  const input = args[international ? 3 : 2];
  if (input?.kind === 'range') {
    const range = area(input);
    for (let row = 0; row < range.rows; row++)
      for (let column = 0; column < range.columns; column++)
        addHoliday(yield cell(range, row, column));
  } else if (input) addHoliday(yield input);
  const daysOff = [...holidays].sort((a, b) => a - b);
  const count = (first: number, last: number) => {
    const length = last - first + 1;
    let workdays = Math.floor(length / 7) * workdaysPerWeek;
    for (let i = 0; i < length % 7; i++) if (isWorkday(first + i)) workdays++;
    return workdays - (lowerBound(daysOff, last + 1) - lowerBound(daysOff, first));
  };
  if (!shift) {
    const workdays = count(Math.min(start, endOrOffset), Math.max(start, endOrOffset));
    return start <= endOrOffset || workdays === 0 ? workdays : -workdays;
  }
  if (endOrOffset === 0) return start;

  // Search the supported serial domain. Counting whole weeks and indexed
  // holidays avoids iterating over every date for a large offset.
  const forward = endOrOffset > 0;
  const through = (distance: number) =>
    forward ? count(start + 1, start + distance) : count(start - distance, start - 1);
  const needed = Math.abs(endOrOffset);
  let low = 1;
  let high = forward ? maximum(system) - start : start;
  if (through(high) < needed) fail('#NUM!');
  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    if (through(mid) >= needed) high = mid;
    else low = mid + 1;
  }
  return forward ? start + low : start - low;
}

function timeValue(value: FormulaValue) {
  if (typeof value !== 'string') return fail();
  const match = /^(\d{1,2}):([0-5]\d)(?::([0-5]\d(?:\.\d{1,3})?))?$/.exec(value.trim());
  if (!match || Number(match[1]) > 23) return fail();
  return (
    (Number(match[1]) * 3600 + Number(match[2]) * 60 + Number(match[3] ?? 0)) / SECONDS_PER_DAY
  );
}

function dateValue(value: FormulaValue, system: DateSystem) {
  if (typeof value !== 'string') return fail();
  const match = /^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?))?$/.exec(
    value.trim(),
  );
  if (!match) return fail();
  if (match[2]) timeValue(match[2]);
  const day = isoDate(match[1], system);
  if (day < (system === '1900' ? 1 : 0) || day > maximum(system)) return fail();
  return day;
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
  if (name === 'DATEVALUE') return dateValue(values[0], system);
  if (name === 'DAYS') return serial(values[0], system) - serial(values[1], system);
  if (name === 'DATEDIF') return dateDifference(values, system);
  if (name === 'DAYS360') return days360(values, system);
  if (name === 'YEARFRAC') return yearFraction(values, system);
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
