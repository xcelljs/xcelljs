import type { ExcelDate } from './date';

import { describe, expect, it } from 'vitest';

import { XcellError } from '../util/errors';
import {
  dateToSerial,
  formatDate,
  fromJsDate,
  hasTime,
  parseIsoDate,
  serialToDate,
  toJsDate,
} from './date';

const day = (
  year: number,
  month: number,
  d: number,
  hour = 0,
  minute = 0,
  second = 0,
  millisecond = 0,
): ExcelDate => ({
  year,
  month,
  day: d,
  hour,
  minute,
  second,
  millisecond,
});

describe('1900 date system', () => {
  it.each([
    [1, day(1900, 1, 1)],
    [59, day(1900, 2, 28)],
    [60, day(1900, 2, 29)], // the Lotus 1-2-3 bug Excel keeps
    [61, day(1900, 3, 1)],
    [36_585, day(2000, 2, 29)],
    [45_351, day(2024, 2, 29)],
    [45_356.604_340_277_78, day(2024, 3, 5, 14, 30, 15, 0)],
    [2_958_465, day(9999, 12, 31)],
  ])('serial %d', (serial, date) => {
    expect(serialToDate(serial)).toEqual(date);
    expect(dateToSerial(date)).toBeCloseTo(serial, 8);
  });

  it('keeps the time of day on the fake 1900-02-29', () => {
    expect(serialToDate(60.5)).toEqual(day(1900, 2, 29, 12));
    expect(dateToSerial(day(1900, 2, 29, 12))).toBe(60.5);
  });

  it('treats serials below 1 as a time of day', () => {
    expect(serialToDate(0)).toEqual(day(1899, 12, 31));
    expect(serialToDate(0.75)).toEqual(day(1899, 12, 31, 18));
    expect(dateToSerial(day(1899, 12, 31, 18))).toBe(0.75);
  });

  it('accepts serials up to 9999-12-31 23:59:59.999', () => {
    expect(serialToDate(2_958_465.999_999_99)).toEqual(
      day(9999, 12, 31, 23, 59, 59, 999),
    );
    expect(serialToDate(2_958_466)).toBeUndefined();
    expect(dateToSerial(day(9999, 12, 31, 23, 59, 59, 999))).toBeCloseTo(
      2_958_465.999_999_99,
      8,
    );
  });
});

describe('1904 date system', () => {
  it('counts from 1904-01-01 without the Lotus bug', () => {
    expect(serialToDate(0, 1904)).toEqual(day(1904, 1, 1));
    expect(serialToDate(59, 1904)).toEqual(day(1904, 2, 29));
    expect(serialToDate(60, 1904)).toEqual(day(1904, 3, 1));
    expect(dateToSerial(day(1904, 3, 1), 1904)).toBe(60);
    expect(dateToSerial(day(2024, 2, 29, 12), 1904)).toBe(43_889.5);
  });

  it('has its own upper and lower limits', () => {
    expect(serialToDate(2_957_003.999_999_99, 1904)).toEqual(
      day(9999, 12, 31, 23, 59, 59, 999),
    );
    expect(serialToDate(2_957_004, 1904)).toBeUndefined();
    expect(() => dateToSerial(day(1903, 12, 31), 1904)).toThrow(
      /before the start of the 1904 date system/,
    );
  });

  it('has no 1900-02-29', () => {
    expect(() => dateToSerial(day(1900, 2, 29), 1904)).toThrow(/invalid date/);
  });
});

describe('serial fractions', () => {
  it('rounds to the millisecond and carries into the next day', () => {
    expect(serialToDate(1 - 1e-10)).toEqual(day(1900, 1, 1));
    expect(serialToDate(59.999_999_999)).toEqual(day(1900, 2, 29));
    expect(serialToDate(1904 - 1e-10, 1904)).toEqual(serialToDate(1904, 1904));
    expect(serialToDate(45_351 + 0.5 + 0.000_001)).toEqual(
      day(2024, 2, 29, 12, 0, 0, 86),
    );
    // 0.4 ms rounds down, 0.6 ms rounds up.
    expect(serialToDate(1 + 0.000_4 / 86_400_000)).toEqual(day(1900, 1, 1));
    expect(serialToDate(1 + 1.6 / 86_400_000)).toEqual(
      day(1900, 1, 1, 0, 0, 0, 2),
    );
  });

  it('splits milliseconds into hours, minutes and seconds', () => {
    const ms = ((13 * 60 + 14) * 60 + 15) * 1000 + 16;
    expect(serialToDate(10 + ms / 86_400_000)).toEqual(
      day(1900, 1, 10, 13, 14, 15, 16),
    );
  });
});

describe('invalid dates', () => {
  it.each([Number.NaN, Number.POSITIVE_INFINITY, -1, -1e-9, 3_000_000])(
    'serial %d has no date',
    (serial) => {
      expect(serialToDate(serial)).toBeUndefined();
      expect(serialToDate(serial, 1904)).toBeUndefined();
    },
  );

  it.each([
    ['non-integer year', day(2024.5, 1, 1)],
    ['non-integer second', day(2024, 1, 1, 0, 0, 1.5)],
    ['year 10000', day(10_000, 1, 1)],
    ['month 0', day(2024, 0, 1)],
    ['month 13', day(2024, 13, 1)],
    ['day 0', day(2024, 1, 0)],
    ['Feb 30', day(2024, 2, 30)],
    ['Feb 29 in a common year', day(2023, 2, 29)],
    ['Feb 29 in 2100', day(2100, 2, 29)],
    ['Apr 31', day(2024, 4, 31)],
    ['hour -1', day(2024, 1, 1, -1)],
    ['hour 24', day(2024, 1, 1, 24)],
    ['minute -1', day(2024, 1, 1, 0, -1)],
    ['minute 60', day(2024, 1, 1, 0, 60)],
    ['second -1', day(2024, 1, 1, 0, 0, -1)],
    ['second 60', day(2024, 1, 1, 0, 0, 60)],
    ['millisecond -1', day(2024, 1, 1, 0, 0, 0, -1)],
    ['millisecond 1000', day(2024, 1, 1, 0, 0, 0, 1000)],
  ])('%s throws', (_, date) => {
    expect(() => dateToSerial(date)).toThrow(XcellError);
    expect(() => dateToSerial(date)).toThrow(/invalid date/);
  });

  it('accepts the last day of every month', () => {
    const last = [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    last.forEach((d, i) => {
      expect(() => dateToSerial(day(2000, i + 1, d))).not.toThrow();
    });
  });

  it('rejects dates before the epoch', () => {
    expect(() => dateToSerial(day(1899, 12, 30))).toThrow(
      /1899-12-30 is before the start of the 1900 date system/,
    );
  });
});

describe('formatting', () => {
  it('detects a time part in any field', () => {
    expect(hasTime(day(2024, 1, 1))).toBe(false);
    expect(hasTime(day(2024, 1, 1, 1))).toBe(true);
    expect(hasTime(day(2024, 1, 1, 0, 1))).toBe(true);
    expect(hasTime(day(2024, 1, 1, 0, 0, 1))).toBe(true);
    expect(hasTime(day(2024, 1, 1, 0, 0, 0, 1))).toBe(true);
  });

  it('writes ISO 8601 without a zone', () => {
    expect(formatDate(day(2024, 3, 5))).toBe('2024-03-05');
    expect(formatDate(day(2024, 3, 5, 1, 2, 3))).toBe('2024-03-05T01:02:03');
    expect(formatDate(day(2024, 3, 5, 1, 2, 3, 4))).toBe(
      '2024-03-05T01:02:03.004',
    );
    expect(formatDate(day(50, 1, 2))).toBe('0050-01-02');
  });
});

describe('JS Date conversion', () => {
  it('reads and writes UTC', () => {
    const value = new Date(Date.UTC(2024, 0, 2, 3, 4, 5, 6));
    expect(fromJsDate(value, 'utc')).toEqual(day(2024, 1, 2, 3, 4, 5, 6));
    expect(toJsDate(day(2024, 1, 2, 3, 4, 5, 6), 'utc').getTime()).toBe(
      value.getTime(),
    );
  });

  it('reads and writes local time', () => {
    const local = new Date(2024, 0, 2, 3, 4, 5, 6);
    expect(fromJsDate(local, 'local')).toEqual(day(2024, 1, 2, 3, 4, 5, 6));
    expect(toJsDate(day(2024, 1, 2, 3, 4, 5, 6), 'local').getTime()).toBe(
      local.getTime(),
    );
  });

  it('keeps years 0–99 instead of mapping them to the 1900s', () => {
    const utc = toJsDate(day(50, 6, 7, 8, 9, 10, 11), 'utc');
    expect(utc.getUTCFullYear()).toBe(50);
    expect(fromJsDate(utc, 'utc')).toEqual(day(50, 6, 7, 8, 9, 10, 11));
    const local = toJsDate(day(50, 6, 7, 8, 9, 10, 11), 'local');
    expect(local.getFullYear()).toBe(50);
    expect(fromJsDate(local, 'local')).toEqual(day(50, 6, 7, 8, 9, 10, 11));
  });

  it('rejects an invalid Date', () => {
    expect(() => fromJsDate(new Date(Number.NaN), 'utc')).toThrow(
      /invalid Date/,
    );
    expect(() => fromJsDate(new Date('nope'), 'local')).toThrow(XcellError);
  });
});

describe('ISO 8601 parsing', () => {
  it.each([
    ['2024-03-05', day(2024, 3, 5)],
    ['2024-03-05T14:30', day(2024, 3, 5, 14, 30)],
    ['2024-03-05 14:30:15', day(2024, 3, 5, 14, 30, 15)],
    ['2024-03-05T14:30:15.25Z', day(2024, 3, 5, 14, 30, 15, 250)],
    ['2024-03-05T14:30:15.5', day(2024, 3, 5, 14, 30, 15, 500)],
    ['2024-03-05T14:30:15.123456', day(2024, 3, 5, 14, 30, 15, 123)],
    ['2024-03-05T14:30:15+09:00', day(2024, 3, 5, 14, 30, 15)],
    ['2024-03-05T14:30:15-0530', day(2024, 3, 5, 14, 30, 15)],
    ['2024-03-05Z', day(2024, 3, 5)],
    ['  2024-03-05T01:02:03  ', day(2024, 3, 5, 1, 2, 3)],
    ['1900-02-29', day(1900, 2, 29)],
    ['09:15', day(1899, 12, 31, 9, 15)],
    ['09:15:30', day(1899, 12, 31, 9, 15, 30)],
    [' 23:59:59 ', day(1899, 12, 31, 23, 59, 59)],
  ])('%j', (text, date) => {
    expect(parseIsoDate(text)).toEqual(date);
  });

  it.each([
    'yesterday',
    '',
    '2024-3-5',
    '2024/03/05',
    '2024-03-05T14',
    '2024-03-05T14:30:15.',
    '2024-03-05T14:30+9',
    '2024-03-05X',
    '09:15:30.5',
    '9:15',
    // well-formed but nonexistent
    '2023-02-29',
    '2024-13-01',
    '2024-00-10',
    '2024-04-31',
    '2024-03-05T24:00',
    '2024-03-05T12:60',
    '2024-03-05T12:00:60',
    '25:00',
    '12:61',
  ])('%j is not a date', (text) => {
    expect(parseIsoDate(text)).toBeUndefined();
  });
});
