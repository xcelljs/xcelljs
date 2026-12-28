import { fromJsDate } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import { dateReader, dateWriter } from './csv-date';

const iso = (format: string, field: string): string | undefined =>
  dateReader([format])(field)?.toISOString();

describe('reading a date by its format', () => {
  // What dayjs gave ExcelJS 4.4.0 on a machine set to UTC (2026-12-22).
  it.each([
    ['DD/MM/YYYY', '27/11/2026', '2026-11-27T00:00:00.000Z'],
    ['D/M/YYYY', '7/1/2026', '2026-01-07T00:00:00.000Z'],
    ['DD MMM YYYY', '27 Nov 2026', '2026-11-27T00:00:00.000Z'],
    ['D MMMM YYYY', '7 May 2026', '2026-05-07T00:00:00.000Z'],
    ['DD/MM/YY', '27/11/68', '2068-11-27T00:00:00.000Z'],
    ['DD/MM/YY', '27/11/69', '1969-11-27T00:00:00.000Z'],
    ['YYYY-MM-DD hh:mm A', '2026-11-27 01:05 PM', '2026-11-27T13:05:00.000Z'],
    ['YYYY-MM-DD hh:mm A', '2026-11-27 12:05 AM', '2026-11-27T00:05:00.000Z'],
    ['YYYY-MM-DD h:m a', '2026-11-27 12:5 pm', '2026-11-27T12:05:00.000Z'],
    ['YYYY-MM-DDTHH:mm', '2026-11-27T01:02', '2026-11-27T01:02:00.000Z'],
    ['YYYY-MM-DD[at]H', '2026-11-27at9', '2026-11-27T09:00:00.000Z'],
    ['MM/YYYY', '11/2026', '2026-11-01T00:00:00.000Z'],
    ['YYYY.MM.DD', '2026.11.27', '2026-11-27T00:00:00.000Z'],
    [
      'YYYY-MM-DD HH:mm:ss.SSS',
      '2026-11-27 01:02:03.045',
      '2026-11-27T01:02:03.045Z',
    ],
    ['YYYY-MM-DD H:m:s', '2026-11-27 1:2:3', '2026-11-27T01:02:03.000Z'],
  ])('reads %s from %s', (format, field, at) => {
    expect(iso(format, field)).toBe(at);
  });

  it.each([
    ['DD/MM/YYYY', '7/1/2026'],
    ['D/M/YYYY', '07/01/2026'],
    ['DD/MM/YYYY', '31/02/2026'],
    ['DD/MM/YYYY', ' 27/11/2026'],
    ['DD MMM YYYY', '27 nov 2026'],
    ['YYYY.MM.DD', '2026-11-27'],
    // A number first, as ExcelJS has it.
    ['YYYYMMDD', '20261127'],
    // Excel has no such day.
    ['DD/MM/YYYY', '31/12/1899'],
  ])('finds no %s in %s', (format, field) => {
    expect(iso(format, field)).toBeUndefined();
  });

  it('takes the first format that fits', () => {
    const read = dateReader(['DD/MM/YYYY', 'MM/DD/YYYY']);
    expect(read('01/02/2026')?.toISOString()).toContain('2026-02-01');
    expect(read('01/31/2026')?.toISOString()).toContain('2026-01-31');
  });

  it('refuses a format it cannot read by', () => {
    expect(() => dateReader(['Do MMM YYYY'])).toThrow(/`o`|`D`/);
    expect(() => dateReader(['ddd DD/MM/YYYY'])).toThrow('`ddd`');
    expect(() => dateReader(['YYYY-MM-DDTHH:mm:ssZ'])).toThrow('`Z`');
    // dayjs would fill in the day it is read on.
    expect(() => dateReader(['HH:mm'])).toThrow('a year and a month');
    expect(() => dateReader(['YYYY'])).toThrow('a year and a month');
  });
});

describe('writing a date by its format', () => {
  const at = fromJsDate(new Date(Date.UTC(2026, 10, 7, 13, 2, 3, 45)), 'utc');
  it.each([
    ['DD/MM/YYYY HH:mm:ss', '07/11/2026 13:02:03'],
    ['D/M/YY h:m:s a A SSS', '7/11/26 1:2:3 pm PM 045'],
    ['MMM MMMM ddd dddd [at] hh H', 'Nov November Sat Saturday at 01 13'],
    ['YYYY-MM-DDTHH:mm:ssZ ZZ', '2026-11-07T13:02:03+09:00 +0900'],
  ])('writes %s', (format, said) => {
    expect(dateWriter(format)(at, 540)).toBe(said);
  });

  it('writes an hour before noon and a clock behind', () => {
    const early = { ...at, hour: 0 };
    expect(dateWriter('hh A Z')(early, -210)).toBe('12 AM -03:30');
  });

  it('writes the day only Excel has, a Wednesday', () => {
    const leap = { ...at, year: 1900, month: 2, day: 29 };
    expect(dateWriter('dddd D MMM YYYY')(leap, 0)).toBe(
      'Wednesday 29 Feb 1900',
    );
  });

  it('refuses a letter that is no token', () => {
    expect(() => dateWriter('YYYY Q')).toThrow('`Q`');
  });
});
