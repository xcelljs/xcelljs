import type {
  CellValue,
  Worksheet as CoreWorksheet,
  CsvWriteOptions as CoreWriteOptions,
  CsvParserOptions,
  ExcelDate,
} from '@xcelljs/core';

import type { CompatCellValue } from './value';

import {
  CsvParser,
  XcellError,
  decodeCsv,
  detectCsvEncoding,
  fromJsDate,
  parseRange,
  toJsDate,
  writeCsvBytes,
} from '@xcelljs/core';

import { dateReader, dateWriter } from './csv-date';
import { isBytes, joined } from './input';
import { refuse } from './pending';
import { isHyperlinkValue, partOf, toCoreValue } from './value';

/**
 * What a CSV can be read from here: what ExcelJS takes, a Node stream,
 * and the text or the bytes themselves, for where there is no Node. A
 * stream is anything that hands them over chunk by
 * chunk — a Node `Readable` is one of those, so
 * `csv.read(fs.createReadStream(path))` goes on working.
 *
 * Chunks of text and chunks of bytes may be mixed, as a stream in object
 * mode hands them over; see {@link csvBytes} for what that costs.
 */
export type CsvInput =
  | string
  | Uint8Array
  | ArrayBuffer
  | AsyncIterable<string | Uint8Array>
  | Iterable<string | Uint8Array>;

/** What ExcelJS types it as: the value is whatever the field or cell holds. */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type CsvMap = (value: any, index: number) => any;

/** `workbook.csv.read` options (ExcelJS 4.4.0 `CsvReadOptions`). */
export interface CsvReadOptionsLike {
  /** Only `'utf8'`, which is what is read without it too. */
  encoding?: string | undefined;
  /**
   * The name the sheet read gets. Without one it is named as
   * `addWorksheet` names a sheet — `sheet<next id>`, which ExcelJS does
   * too (measured 4.4.0, 2026-11-27).
   */
  sheetName?: string | undefined;
  /**
   * What each field is read as, given its text and its column from 0. It
   * takes the place of every other reading, `dateFormats` included, as in
   * ExcelJS.
   */
  map?: CsvMap | undefined;
  /**
   * The spellings read as a date, in dayjs's tokens (`DD/MM/YYYY`). With
   * none given nothing is: a date stays the text it was.
   */
  dateFormats?: readonly string[] | undefined;
  /** What fast-csv is told; `quote: false` leaves a `"` a character. */
  parserOptions?:
    | {
        delimiter?: string | undefined;
        quote?: string | boolean | null | undefined;
      }
    | undefined;
}

/** `workbook.csv.write*` options (ExcelJS 4.4.0 `CsvWriteOptions`). */
export interface CsvWriteOptionsLike {
  /** Which sheet to write; the first unless `sheetName` or `sheetId` says. */
  sheetName?: string | undefined;
  sheetId?: number | undefined;
  /** Whether a row with nothing in it is written as an empty line. */
  includeEmptyRows?: boolean | undefined;
  /**
   * What each cell is written as, given its value and its column from 0.
   * A cell holding nothing is not asked about.
   */
  map?: CsvMap | undefined;
  /** How a date is spelled, in dayjs's tokens (`DD/MM/YYYY HH:mm:ss`). */
  dateFormat?: string | undefined;
  /**
   * `false` writes a date on this machine's clock. Otherwise it is the
   * one the cell shows, which is what ExcelJS writes for `true`.
   */
  dateUTC?: boolean | undefined;
  /** Only `'utf8'`, which is what is written without it too. */
  encoding?: string | undefined;
  /** What fast-csv is told. */
  formatterOptions?:
    | {
        delimiter?: string | undefined;
        quote?: string | boolean | undefined;
        rowDelimiter?: string | undefined;
        includeEndRowDelimiter?: boolean | undefined;
        writeBOM?: boolean | undefined;
      }
    | undefined;
}

/** What ExcelJS's options may call the encoding compat uses. */
const UTF_8 = /^utf-?8$/i;

/** How a CSV is to be read. */
export interface CsvReading {
  readonly sheetName?: string;
  readonly map?: CsvMap;
  readonly date?: (field: string) => Date | undefined;
  readonly parser: CsvParserOptions;
}

/** The read options compat carries, the rest named and refused. */
export function readOptions(
  options: CsvReadOptionsLike | undefined,
): CsvReading {
  const { sheetName, map, dateFormats, parserOptions, encoding } =
    options ?? {};
  refuse(
    options,
    ['sheetName', 'map', 'dateFormats', 'parserOptions', 'encoding'],
    'csv.read options',
  );
  if (encoding !== undefined && !UTF_8.test(encoding))
    throw new XcellError(
      `@xcelljs/compat reads a CSV as UTF-8 unless its first bytes say otherwise, not as ${JSON.stringify(encoding)}; the core’s \`readCsv\` takes an encoding. See https://xcelljs.github.io/xcelljs/migration`,
    );
  refuse(parserOptions, ['delimiter', 'quote'], 'csv.read `parserOptions`');
  if (dateFormats && !Array.isArray(dateFormats))
    throw new XcellError('`dateFormats` is an array of date formats');
  const delimiter = parserOptions?.delimiter;
  const quote = parserOptions?.quote;
  return {
    ...(sheetName === undefined ? {} : { sheetName }),
    ...(map && { map }),
    ...(dateFormats && { date: dateReader(dateFormats) }),
    parser: {
      // `a, "b,c"` is two fields to ExcelJS (4.4.0, 2026-12-29).
      spaceBeforeQuote: true,
      // A delimiter somebody names is the one they mean, whatever a
      // `sep=` line in the file says.
      ...(delimiter === undefined
        ? {}
        : { delimiter, delimiterFromFile: false }),
      // fast-csv takes `null` for no quotes too.
      ...(quote === null || isBare(quote, 'parserOptions')
        ? { quote: false }
        : {}),
    },
  };
}

/** How a sheet is to be written. */
export interface CsvWriting {
  readonly sheetName?: string;
  readonly sheetId?: number;
  readonly map?: CsvMap;
  /** What a date is written as, given the one the cell shows. */
  readonly date?: (at: ExcelDate) => CellValue;
  readonly skipEmptyRows: boolean;
  readonly dropLastRowEnd: boolean;
  readonly writer: CoreWriteOptions;
}

/** The write options compat carries, the rest named and refused. */
export function writeOptions(
  options: CsvWriteOptionsLike | undefined,
): CsvWriting {
  const { sheetName, sheetId, map, encoding, formatterOptions } = options ?? {};
  refuse(
    options,
    [
      'sheetName',
      'sheetId',
      'encoding',
      'includeEmptyRows',
      'map',
      'dateFormat',
      'dateUTC',
      'formatterOptions',
    ],
    'csv write options',
  );
  refuse(
    formatterOptions,
    [
      'delimiter',
      'quote',
      'rowDelimiter',
      'includeEndRowDelimiter',
      'writeBOM',
    ],
    'csv write `formatterOptions`',
  );
  const { delimiter, quote, rowDelimiter, includeEndRowDelimiter, writeBOM } =
    formatterOptions ?? {};
  if (encoding !== undefined && !UTF_8.test(encoding))
    throw new XcellError(
      `@xcelljs/compat writes a CSV as UTF-8, not ${JSON.stringify(encoding)}; the core’s \`toCsv\` takes an encoding. See https://xcelljs.github.io/xcelljs/migration`,
    );
  // A field is quoted for holding a row end, and only these are looked for.
  if (rowDelimiter !== undefined && !/^(?:\r\n|\n|\r)$/u.test(rowDelimiter))
    throw new XcellError(
      `a CSV row ends with a line break, not ${JSON.stringify(rowDelimiter)}`,
    );
  const date = dateOf(options?.dateFormat, options?.dateUTC);
  return {
    ...(sheetName === undefined ? {} : { sheetName }),
    ...(sheetId === undefined ? {} : { sheetId }),
    ...(map && { map }),
    ...(date && { date }),
    skipEmptyRows: options?.includeEmptyRows === false,
    dropLastRowEnd: includeEndRowDelimiter === false,
    writer: {
      ...(delimiter === undefined ? {} : { delimiter }),
      ...(isBare(quote, 'formatterOptions') ? { quote: false } : {}),
      ...(rowDelimiter === undefined ? {} : { newline: rowDelimiter }),
      ...(writeBOM === undefined ? {} : { bom: writeBOM }),
    },
  };
}

function dateOf(
  format: string | undefined,
  utc: boolean | undefined,
): CsvWriting['date'] {
  const local = utc === false;
  if (format === undefined && !local) return undefined;
  const write = format === undefined ? undefined : dateWriter(format);
  return (at) => {
    const instant = toJsDate(at, 'utc');
    // 29 February 1900 is a day only Excel has. No clock was ever at it,
    // so there is none to move it to: it is written as the cell shows it.
    const moves = local && instant.getUTCDate() === at.day;
    const shown = moves ? fromJsDate(instant, 'local') : at;
    return write
      ? {
          kind: 'string',
          value: write(shown, moves ? -instant.getTimezoneOffset() : 0),
        }
      : { kind: 'date', value: shown };
  };
}

/** Whether the option asks for no quotes; any mark but `"` is refused. */
function isBare(
  quote: string | boolean | null | undefined,
  where: string,
): boolean {
  if (quote === false) return true;
  if (quote === undefined || quote === true || quote === '"') return false;
  throw new XcellError(
    `@xcelljs/compat quotes a CSV field with \`"\` or not at all; \`quote\` in \`${where}\` cannot be ${JSON.stringify(quote)}`,
  );
}

/**
 * The text or bytes of a CSV, however they were handed over. Bytes stay
 * bytes, so the byte-order mark still says how the file is spelled; text
 * stays text.
 *
 * Mixing the two is read as UTF-8: a chunk of text has already been
 * decoded by whoever made it, so there is no mark left to go by, and the
 * bytes beside it are taken as the UTF-8 that text will be joined with.
 * Bytes spelled any other way are refused rather than read as mojibake.
 */
export async function csvBytes(input: CsvInput): Promise<string | Uint8Array> {
  if (typeof input === 'string') return input;
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  const chunks: (string | Uint8Array)[] = [];
  // A chunk of bytes is copied as it arrives: a stream may hand the same
  // buffer over again with the next chunk in it, and a `Buffer`'s own
  // `slice` would be another window on that very memory.
  const take = (chunk: string | Uint8Array): void => {
    if (typeof chunk === 'string') chunks.push(chunk);
    else if (isBytes(chunk)) chunks.push(new Uint8Array(chunk));
    else
      throw new XcellError(
        'a CSV is read from text or bytes, and this stream hands over something else',
      );
  };
  if (Symbol.asyncIterator in input)
    for await (const chunk of input) take(chunk);
  else for (const chunk of input) take(chunk);
  if (chunks.every((chunk) => typeof chunk === 'string'))
    return (chunks as string[]).join('');
  if (chunks.every((chunk) => typeof chunk !== 'string'))
    return joined(chunks as Uint8Array[]);
  return mixed(chunks);
}

/**
 * Chunks of text and of bytes as one string. Neighbouring byte chunks are
 * put back together before they are read, because a chunk may cut a
 * character in two; text is taken as it is, because a chunk may just as
 * well cut a surrogate pair in two.
 */
function mixed(chunks: readonly (string | Uint8Array)[]): string {
  // As the core reads a file: bytes that are not UTF-8 are refused rather
  // than handed back as mojibake, and a U+FEFF that is not the file's own
  // mark is a character like any other.
  const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
  let out = '';
  let run: Uint8Array[] = [];
  let first = true;
  const flush = (): void => {
    if (run.length === 0) return;
    const bytes = joined(run);
    run = [];
    // Only the file's first bytes can carry its mark. A mark further in,
    // or after a chunk of text, is content — and U+FEFF is the one
    // character the file is free to hold there.
    const { encoding, bom } = first
      ? detectCsvEncoding(bytes)
      : { encoding: 'utf-8' as const, bom: 0 };
    first = false;
    if (encoding !== 'utf-8')
      throw new XcellError(
        '@xcelljs/compat does not support bytes spelled in anything but UTF-8 among chunks of text in csv.read; see https://xcelljs.github.io/xcelljs/migration',
      );
    try {
      out += decoder.decode(bytes.subarray(bom));
    } catch {
      throw new XcellError(
        'these bytes are not UTF-8, and the text they come with leaves no mark to read them by; hand the whole CSV over as bytes to name its encoding',
      );
    }
  };
  for (const chunk of chunks) {
    if (typeof chunk === 'string') {
      flush();
      first = false;
      out += chunk;
    } else run.push(chunk);
  }
  flush();
  return out;
}

/** A cell holding nothing. */
const EMPTY: CellValue = { kind: 'empty' };

/**
 * The sheet as the rows ExcelJS writes to a CSV, which is not what the
 * sheet stores:
 *
 * - a merged block fills every cell it covers, because that is where
 *   ExcelJS keeps the block's value and what Excel shows there;
 * - a cell carrying a link is written as the link's target, as ExcelJS
 *   writes it — a CSV has one field for the two, and the address is the
 *   part the text cannot be worked back out of. That holds for a cell
 *   holding nothing else, and for every cell of a linked range: compat
 *   reads them all as `{text, hyperlink}`;
 * - a row is only as wide as its own last field, so a lone value in a far
 *   column does not pad every other row out to it.
 *
 * All three were measured against ExcelJS 4.4.0 on 2026-11-27. A field
 * no cell stands behind is `undefined`, which is not the same as a cell
 * holding nothing: ExcelJS asks a `map` about a merged block's empty cells
 * and not about a gap between two (2026-12-22).
 */
export function csvRows(sheet: CoreWorksheet): (CellValue | undefined)[][] {
  checkSpread(sheet);
  const rows: (CellValue | undefined)[][] = [];
  const put = (row: number, col: number, value: CellValue): void => {
    const line = (rows[row - 1] ??= []);
    while (line.length < col - 1) line.push(undefined);
    line[col - 1] = value;
  };
  for (const cell of sheet.cells()) {
    // A cell may be stored for a style alone, and ExcelJS writes nothing
    // for one: it widens no row and ends no file.
    if (cell.value.kind === 'empty') continue;
    put(cell.row, cell.col, cell.value);
  }
  // The links come after the values, because a link's address is what
  // compat reads the cell as. They are their own pass because the core
  // keeps a link beside the cell rather than in it, and may keep one on a
  // range: a cell holding nothing but a link is on no row of its own, and
  // `getCell` there still reads `{text: '', hyperlink}`.
  for (const link of sheet.hyperlinks) {
    // What `Cell.hyperlink` gives: the address the link points at.
    const target = link.url ?? link.location;
    if (target === undefined) continue;
    // A link the sheet holds is on a cell or a range: the sheet turned
    // down anything else when it was put there.
    const range = parseRange(link.ref)!;
    const value: CellValue = { kind: 'string', value: target };
    for (let row = range.top; row <= range.bottom; row++)
      for (let col = range.left; col <= range.right; col++)
        put(row, col, value);
  }
  for (const ref of sheet.merges) {
    // A merge the sheet holds is a range: the sheet turned down anything
    // else when it was merged.
    const range = parseRange(ref)!;
    // A block whose master holds nothing still has its cells, so it still
    // makes the rows it covers that wide — ExcelJS wrote `a,,` and `,,`
    // for a sheet holding `A1` and an empty merge over `B1:C2`.
    const master = rows[range.top - 1]?.[range.left - 1] ?? EMPTY;
    for (let row = range.top; row <= range.bottom; row++)
      for (let col = range.left; col <= range.right; col++)
        put(row, col, master);
  }
  for (let i = 0; i < rows.length; i++) rows[i] ??= [];
  return rows;
}

/** How many cells the links and merges of a sheet are written out over. */
const MAX_SPREAD = 2 ** 26;

/**
 * A link or a merge is written in every cell it covers, and a file says
 * `A1:XFD1048576` in as many letters as `A1:B2`.
 */
function checkSpread(sheet: CoreWorksheet): void {
  let cells = 0;
  for (const ref of [...sheet.hyperlinks.map((l) => l.ref), ...sheet.merges]) {
    const { top, left, bottom, right } = parseRange(ref)!;
    cells += (bottom - top + 1) * (right - left + 1);
  }
  if (cells > MAX_SPREAD)
    throw new XcellError(
      `the links and merges of "${sheet.name}" cover ${cells} cells; a CSV is written of up to ${MAX_SPREAD}`,
    );
}

/** The fields of a CSV as they are written in it, for a `map` to read. */
export function csvFields(
  input: string | Uint8Array,
  options: CsvParserOptions,
): string[][] {
  const rows: string[][] = [];
  // As the core reads one: UTF-16 is tab-separated unless told otherwise.
  const wide =
    typeof input !== 'string' &&
    detectCsvEncoding(input).encoding.startsWith('utf-16');
  const parser = new CsvParser(
    // A line with nothing on it has no field to ask about.
    (row, blank) => rows.push(blank ? [] : row),
    wide ? { delimiter: '\t', ...options } : options,
  );
  parser.write(typeof input === 'string' ? input : decodeCsv(input));
  parser.end();
  return rows;
}

/** One sheet as the bytes of a CSV file, written as the options say. */
export function csvOf(
  sheet: CoreWorksheet,
  { map, date, skipEmptyRows, dropLastRowEnd, writer }: CsvWriting,
  valueAt: (row: number, col: number) => CompatCellValue,
): Uint8Array<ArrayBuffer> {
  const written = (value: CellValue): CellValue => {
    if (value.kind === 'formula') return written(value.result ?? EMPTY);
    return value.kind === 'date' && date ? date(value.value) : value;
  };
  const rows = csvRows(sheet).map((row, r) =>
    row.map((value, c) => {
      if (value === undefined) return EMPTY;
      return written(
        map ? mapped(map(valueAt(r + 1, c + 1), c), value) : value,
      );
    }),
  );
  const kept = skipEmptyRows ? rows.filter((row) => row.length > 0) : rows;
  const bytes = writeCsvBytes(kept, writer);
  const end =
    dropLastRowEnd && kept.length > 0 ? (writer.newline ?? '\r\n') : '';
  return bytes.subarray(0, bytes.length - end.length);
}

/**
 * What a `map` gave, as the field it is written as: a value of a cell is
 * written the way that cell would be. ExcelJS writes one that is not
 * plain as `[object Object]` (4.4.0, 2026-12-22).
 *
 * A date that comes back as it was given is the cell's own: a JS `Date`
 * has no 29 February 1900, which Excel does, and turns it into 1 March.
 */
function mapped(value: CompatCellValue, held: CellValue): CellValue {
  const given = held.kind === 'formula' ? held.result : held;
  const made = fieldOf(value);
  if (made.kind === 'number' && !Number.isFinite(made.value))
    throw new XcellError(
      `the csv \`map\` gave ${made.value}, which no cell holds`,
    );
  return made.kind === 'date' &&
    given?.kind === 'date' &&
    toJsDate(made.value, 'utc').getTime() ===
      toJsDate(given.value, 'utc').getTime()
    ? given
    : made;
}

function fieldOf(value: CompatCellValue): CellValue {
  if (isHyperlinkValue(value))
    return { kind: 'string', value: value.hyperlink };
  if (
    typeof value === 'object' &&
    value !== null &&
    ('formula' in value || 'sharedFormula' in value)
  )
    return partOf(value.result);
  return toCoreValue(value);
}
