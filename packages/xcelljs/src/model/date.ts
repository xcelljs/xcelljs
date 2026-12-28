import { XcellError } from '../util/errors';

/**
 * A calendar date and wall-clock time with no time zone, exactly what an Excel
 * cell holds. Converting to or from a JS `Date` requires
 * choosing UTC or local time explicitly.
 */
export interface ExcelDate {
  readonly year: number;
  /** 1–12. */
  readonly month: number;
  /** 1–31. */
  readonly day: number;
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
  readonly millisecond: number;
}

export type DateSystem = 1900 | 1904;

const MS_PER_DAY = 86_400_000;

/** Days since 1970-01-01 in the proleptic Gregorian calendar (H. Hinnant's algorithm). */
function daysFromCivil(year: number, month: number, day: number): number {
  const y = month <= 2 ? year - 1 : year;
  const era = Math.floor(y / 400);
  const yoe = y - era * 400;
  const mp = (month + 9) % 12;
  const doy = Math.floor((153 * mp + 2) / 5) + day - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146_097 + doe - 719_468;
}

function civilFromDays(days: number): [number, number, number] {
  const z = days + 719_468;
  const era = Math.floor(z / 146_097);
  const doe = z - era * 146_097;
  const yoe = Math.floor(
    (doe -
      Math.floor(doe / 1460) +
      Math.floor(doe / 36_524) -
      Math.floor(doe / 146_096)) /
      365,
  );
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100));
  const mp = Math.floor((5 * doy + 2) / 153);
  const day = doy - Math.floor((153 * mp + 2) / 5) + 1;
  const month = mp < 10 ? mp + 3 : mp - 9;
  return [yoe + era * 400 + (month <= 2 ? 1 : 0), month, day];
}

/** 1899-12-31: serial 0 in the 1900 system (Excel shows it as 1900-01-00). */
const EPOCH_1900 = daysFromCivil(1899, 12, 31);
const EPOCH_1904 = daysFromCivil(1904, 1, 1);
/** Largest serial Excel accepts: 9999-12-31 23:59:59.999. */
const MAX_SERIAL = { 1900: 2_958_465.999_999_99, 1904: 2_957_003.999_999_99 };

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function daysInMonth(year: number, month: number): number {
  return [
    31,
    isLeapYear(year) ? 29 : 28,
    31,
    30,
    31,
    30,
    31,
    31,
    30,
    31,
    30,
    31,
  ][month - 1]!;
}

/**
 * Converts a cell serial number to calendar parts. Returns `undefined` for a
 * serial outside the range Excel can display as a date.
 *
 * The 1900 system keeps Lotus 1-2-3's bug: serial 60 is the nonexistent
 * 1900-02-29, so serials below 60 are one day earlier than a plain count.
 */
export function serialToDate(
  serial: number,
  system: DateSystem = 1900,
): ExcelDate | undefined {
  if (!Number.isFinite(serial) || serial < 0 || serial > MAX_SERIAL[system])
    return undefined;
  let whole = Math.floor(serial);
  let ms = Math.round((serial - whole) * MS_PER_DAY);
  if (ms >= MS_PER_DAY) {
    whole += 1;
    ms -= MS_PER_DAY;
  }
  const time = {
    hour: Math.floor(ms / 3_600_000),
    minute: Math.floor(ms / 60_000) % 60,
    second: Math.floor(ms / 1000) % 60,
    millisecond: ms % 1000,
  };
  if (system === 1900 && whole === 60)
    return { year: 1900, month: 2, day: 29, ...time };
  const days =
    system === 1904
      ? EPOCH_1904 + whole
      : EPOCH_1900 + whole - (whole > 60 ? 1 : 0);
  const [year, month, day] = civilFromDays(days);
  return { year, month, day, ...time };
}

/** Converts calendar parts to a cell serial number. Throws for invalid or out-of-range dates. */
export function dateToSerial(
  date: ExcelDate,
  system: DateSystem = 1900,
): number {
  if (!isValidDate(date, system))
    throw new XcellError(`invalid date: ${JSON.stringify(date)}`);
  const fraction =
    (date.hour * 3_600_000 +
      date.minute * 60_000 +
      date.second * 1000 +
      date.millisecond) /
    MS_PER_DAY;
  if (
    system === 1900 &&
    date.year === 1900 &&
    date.month === 2 &&
    date.day === 29
  )
    return 60 + fraction;
  const days = daysFromCivil(date.year, date.month, date.day);
  let whole = days - (system === 1904 ? EPOCH_1904 : EPOCH_1900);
  if (system === 1900 && whole >= 60) whole += 1;
  if (whole < 0) {
    throw new XcellError(
      `${formatDate(date)} is before the start of the ${system} date system`,
    );
  }
  return whole + fraction;
}

function isValidDate(date: ExcelDate, system: DateSystem): boolean {
  const { year, month, day, hour, minute, second, millisecond } = date;
  const ints = [year, month, day, hour, minute, second, millisecond];
  const bug = system === 1900 && year === 1900 && month === 2 && day === 29;
  return (
    ints.every(Number.isInteger) &&
    year <= 9999 &&
    month >= 1 &&
    month <= 12 &&
    day >= 1 &&
    (day <= daysInMonth(year, month) || bug) &&
    hour >= 0 &&
    hour < 24 &&
    minute >= 0 &&
    minute < 60 &&
    second >= 0 &&
    second < 60 &&
    millisecond >= 0 &&
    millisecond < 1000
  );
}

/** Whether the value has a time-of-day part. */
export function hasTime(date: ExcelDate): boolean {
  return (
    date.hour !== 0 ||
    date.minute !== 0 ||
    date.second !== 0 ||
    date.millisecond !== 0
  );
}

/** ISO 8601 without a zone: `2024-03-05T14:30:00` (or just the date when there is no time). */
export function formatDate(date: ExcelDate): string {
  const pad = (n: number, width = 2) => String(n).padStart(width, '0');
  const day = `${pad(date.year, 4)}-${pad(date.month)}-${pad(date.day)}`;
  if (!hasTime(date)) return day;
  const ms = date.millisecond ? `.${pad(date.millisecond, 3)}` : '';
  return `${day}T${pad(date.hour)}:${pad(date.minute)}:${pad(date.second)}${ms}`;
}

/**
 * Builds calendar parts from a JS `Date`. `timeZone` says which wall clock the
 * `Date` should be read in; there is deliberately no default.
 */
export function fromJsDate(value: Date, timeZone: 'utc' | 'local'): ExcelDate {
  if (Number.isNaN(value.getTime())) throw new XcellError('invalid Date');
  return timeZone === 'utc'
    ? {
        year: value.getUTCFullYear(),
        month: value.getUTCMonth() + 1,
        day: value.getUTCDate(),
        hour: value.getUTCHours(),
        minute: value.getUTCMinutes(),
        second: value.getUTCSeconds(),
        millisecond: value.getUTCMilliseconds(),
      }
    : {
        year: value.getFullYear(),
        month: value.getMonth() + 1,
        day: value.getDate(),
        hour: value.getHours(),
        minute: value.getMinutes(),
        second: value.getSeconds(),
        millisecond: value.getMilliseconds(),
      };
}

export function toJsDate(date: ExcelDate, timeZone: 'utc' | 'local'): Date {
  // The setters, unlike `Date.UTC` and `new Date(y, ...)`, do not map years 0–99 to 1900–1999.
  const result = new Date(0);
  if (timeZone === 'utc') {
    result.setUTCFullYear(date.year, date.month - 1, date.day);
    result.setUTCHours(date.hour, date.minute, date.second, date.millisecond);
  } else {
    result.setFullYear(date.year, date.month - 1, date.day);
    result.setHours(date.hour, date.minute, date.second, date.millisecond);
  }
  return result;
}

/**
 * Parses the `t="d"` cell form (ISO 8601). Any zone designator is ignored: cells
 * have no zone. Returns `undefined` for text that is not ISO 8601 or names a
 * date or time that does not exist (`2023-02-29`, `25:00`).
 */
export function parseIsoDate(text: string): ExcelDate | undefined {
  const date = matchIsoDate(text.trim());
  return date && isValidDate(date, 1900) ? date : undefined;
}

function matchIsoDate(text: string): ExcelDate | undefined {
  const match =
    /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3})\d*)?)?)?(?:Z|[+-]\d{2}:?\d{2})?$/.exec(
      text,
    );
  if (match) {
    const n = (i: number) => Number(match[i] ?? 0);
    return {
      year: n(1),
      month: n(2),
      day: n(3),
      hour: n(4),
      minute: n(5),
      second: n(6),
      millisecond: Number((match[7] ?? '0').padEnd(3, '0')),
    };
  }
  const time = /^(\d{2}):(\d{2})(?::(\d{2}))?$/.exec(text);
  if (!time) return undefined;
  return {
    year: 1899,
    month: 12,
    day: 31,
    hour: Number(time[1]),
    minute: Number(time[2]),
    second: Number(time[3] ?? 0),
    millisecond: 0,
  };
}
