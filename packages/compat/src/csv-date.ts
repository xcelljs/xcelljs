import type { ExcelDate } from '@xcelljs/core';

import { XcellError, fromJsDate, toJsDate } from '@xcelljs/core';

/**
 * The date formats `workbook.csv` takes (`dateFormats`, `dateFormat`),
 * spelled as dayjs spells them, which is what ExcelJS hands them to. The
 * tokens here give what dayjs gave (ExcelJS 4.4.0, 2026-12-22); any other
 * letter is refused, because dayjs writes one it does not know as itself
 * and a format that says `Do` would come out as `27o`.
 */
const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];
const DAYS = [
  'Sunday',
  'Monday',
  'Tuesday',
  'Wednesday',
  'Thursday',
  'Friday',
  'Saturday',
];

const two = (n: number): string => String(n).padStart(2, '0');
const short = (name: string): string => name.slice(0, 3);
const hour12 = (at: ExcelDate): number => at.hour % 12 || 12;
const half = (at: ExcelDate): string => (at.hour < 12 ? 'AM' : 'PM');
const weekday = (at: ExcelDate): string => {
  const real = toJsDate(at, 'utc');
  // 29 February 1900 is a day only Excel has, and there it is the
  // Wednesday before 1 March, which is what a `Date` makes of it.
  const late = real.getUTCDate() === at.day ? 0 : 1;
  return DAYS[real.getUTCDay() - late]!;
};
const offset = (minutes: number, between: string): string => {
  const size = Math.abs(minutes);
  return `${minutes < 0 ? '-' : '+'}${two(Math.floor(size / 60))}${between}${two(size % 60)}`;
};

interface Token {
  /** What it writes, given the date a cell shows and the clock's offset. */
  readonly write: (at: ExcelDate, minutes: number) => string;
  /** What it matches in a field; none for one that cannot be read. */
  readonly read?: string;
}

const TOKENS: Readonly<Record<string, Token>> = {
  YYYY: {
    write: (at) => String(at.year).padStart(4, '0'),
    read: '\\d{4}',
  },
  YY: { write: (at) => two(at.year % 100), read: '\\d{2}' },
  MMMM: { write: (at) => MONTHS[at.month - 1]!, read: MONTHS.join('|') },
  MMM: {
    write: (at) => short(MONTHS[at.month - 1]!),
    read: MONTHS.map(short).join('|'),
  },
  MM: { write: (at) => two(at.month), read: '\\d{2}' },
  M: { write: (at) => String(at.month), read: '\\d{1,2}' },
  DD: { write: (at) => two(at.day), read: '\\d{2}' },
  D: { write: (at) => String(at.day), read: '\\d{1,2}' },
  dddd: { write: (at) => weekday(at) },
  ddd: { write: (at) => short(weekday(at)) },
  HH: { write: (at) => two(at.hour), read: '\\d{2}' },
  H: { write: (at) => String(at.hour), read: '\\d{1,2}' },
  hh: { write: (at) => two(hour12(at)), read: '\\d{2}' },
  h: { write: (at) => String(hour12(at)), read: '\\d{1,2}' },
  mm: { write: (at) => two(at.minute), read: '\\d{2}' },
  m: { write: (at) => String(at.minute), read: '\\d{1,2}' },
  ss: { write: (at) => two(at.second), read: '\\d{2}' },
  s: { write: (at) => String(at.second), read: '\\d{1,2}' },
  SSS: {
    write: (at) => String(at.millisecond).padStart(3, '0'),
    read: '\\d{3}',
  },
  A: { write: half, read: 'AM|PM' },
  a: { write: (at) => half(at).toLowerCase(), read: 'am|pm' },
  Z: { write: (_, minutes) => offset(minutes, ':') },
  ZZ: { write: (_, minutes) => offset(minutes, '') },
};

/** A token by its name, or the text between two. */
type Piece = { readonly token: string } | { readonly text: string };

function piecesOf(format: string): Piece[] {
  const pieces: Piece[] = [];
  for (const [run, held] of format.matchAll(
    /\[([^\]]+)\]|([A-Za-z])\2*|[^A-Za-z]/gu,
  )) {
    if (held !== undefined) pieces.push({ text: held });
    else if (Object.hasOwn(TOKENS, run)) pieces.push({ token: run });
    // The one letter written bare in a format everybody uses.
    else if (run === 'T' || !/[A-Za-z]/u.test(run)) pieces.push({ text: run });
    else
      throw new XcellError(
        `@xcelljs/compat does not support \`${run}\` in the date format ${JSON.stringify(format)}; text that is not a token goes in brackets, [${run}]`,
      );
  }
  return pieces;
}

/** Writes dates as the format says. */
export function dateWriter(
  format: string,
): (at: ExcelDate, minutes: number) => string {
  const pieces = piecesOf(format);
  return (at, minutes) =>
    pieces
      .map((one) =>
        'text' in one ? one.text : TOKENS[one.token]!.write(at, minutes),
      )
      .join('');
}

/**
 * Reads a field as the first of the formats that spells it, to the
 * letter: what the date writes back in that format has to be the field,
 * as dayjs's strict reading has it, so `31/02/2026` and `7/1/2026` are no
 * `DD/MM/YYYY`.
 *
 * The date is the one the field names, whichever machine reads it.
 * ExcelJS reads it on the machine's own clock and keeps it in UTC, so in
 * Seoul `27/11/2026` became 15:00 on the 26th (4.4.0, 2026-12-22); the
 * two agree on a machine set to UTC.
 */
export function dateReader(
  formats: readonly string[],
): (field: string) => Date | undefined {
  const readers = formats.map(readerOf);
  return (field) => {
    // A number is a number before it is a date, as ExcelJS has it:
    // `YYYYMMDD` never read `20261127` as one.
    if (!Number.isNaN(Number(field))) return undefined;
    for (const read of readers) {
      const at = read(field);
      if (at !== undefined) return at;
    }
    return undefined;
  };
}

function readerOf(format: string): (field: string) => Date | undefined {
  const pieces = piecesOf(format);
  const names = pieces.flatMap((one) => ('token' in one ? [one.token] : []));
  for (const name of names)
    if (TOKENS[name]!.read === undefined)
      throw new XcellError(
        `@xcelljs/compat does not read \`${name}\` in the date format ${JSON.stringify(format)}`,
      );
  // dayjs fills in today's date, and a file would then say another thing
  // on every day it is read.
  if (!names.some((n) => n.startsWith('Y')) || !names.some((n) => n[0] === 'M'))
    throw new XcellError(
      `the date format ${JSON.stringify(format)} has to name a year and a month`,
    );
  const shape = new RegExp(
    `^${pieces
      .map((one) =>
        'text' in one
          ? one.text.replace(/[\\^$.*+?()[\]{}|/]/gu, '\\$&')
          : `(${TOKENS[one.token]!.read!})`,
      )
      .join('')}$`,
    'u',
  );
  const write = dateWriter(format);
  return (field) => {
    const found = shape.exec(field);
    if (!found) return undefined;
    const said = new Map(names.map((name, i) => [name, found[i + 1]!]));
    const number = (...of: string[]): number | undefined => {
      const name = of.find((one) => said.has(one));
      return name === undefined ? undefined : Number(said.get(name));
    };
    const at = new Date(
      Date.UTC(
        number('YYYY') ?? century(number('YY')!),
        monthOf(said) ?? number('MM', 'M')! - 1,
        number('DD', 'D') ?? 1,
        hourOf(number('HH', 'H', 'hh', 'h') ?? 0, said),
        number('mm', 'm') ?? 0,
        number('ss', 's') ?? 0,
        number('SSS') ?? 0,
      ),
    );
    // Excel has no day before 1900, and shows one as the text it is.
    return at.getUTCFullYear() >= 1900 &&
      write(fromJsDate(at, 'utc'), 0) === field
      ? at
      : undefined;
  };
}

/** The century dayjs gives two digits: 1969 to 2068. */
function century(year: number): number {
  return year + (year > 68 ? 1900 : 2000);
}

function monthOf(said: ReadonlyMap<string, string>): number | undefined {
  const name = said.get('MMMM') ?? said.get('MMM');
  if (name === undefined) return undefined;
  return MONTHS.findIndex((month) => short(month) === short(name));
}

function hourOf(hour: number, said: ReadonlyMap<string, string>): number {
  const part = (said.get('A') ?? said.get('a'))?.toLowerCase();
  if (part === 'pm' && hour < 12) return hour + 12;
  return part === 'am' && hour === 12 ? 0 : hour;
}
