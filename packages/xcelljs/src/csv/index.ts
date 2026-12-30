import type { CellValue } from '../model/value';
import type { CsvEncoding, CsvWriteEncoding } from './encoding';
import type { CsvParserOptions } from './parse';

import { EMPTY } from '../model/value';
import { XcellError } from '../util/errors';
import { CsvDecoder, encodeCsv, normalizeEncoding } from './encoding';
import { csvField, csvText, isCsvText, isSeparatorLine } from './format';
import { CsvParser, checkDelimiter } from './parse';

export type { CsvEncoding, CsvWriteEncoding } from './encoding';
export { decodeCp949, encodeCp949, usesCp949Extension } from './cp949';
export type { CsvParserOptions } from './parse';
export { csvField, csvText, isCsvText, isSeparatorLine } from './format';
export { CsvParser, checkDelimiter } from './parse';
export {
  CsvDecoder,
  canWriteEncoding,
  decodeCsv,
  detectCsvEncoding,
  encodeCsv,
  normalizeEncoding,
} from './encoding';

export interface CsvReadOptions extends CsvParserOptions {
  /** The sheet's name; `Sheet1` unless given. */
  readonly sheetName?: string;
  /**
   * How the bytes are spelled. Without this the byte-order mark decides,
   * and a file without one must be UTF-8 (see {@link detectCsvEncoding}).
   */
  readonly encoding?: CsvEncoding;
  /**
   * `typed` (the default) reads a field as a number only when writing that
   * number back gives the same text, so no field's text is reshaped on the
   * way in; `text` keeps every field as a string.
   *
   * Excel infers much more and loses the original doing it: opening a CSV,
   * 16.115 read `007` as 7, `12.50` as 12.5, `1-2` and `1/2` as dates,
   * `50%` as 0.5, `(3)` as −3, `1234567890123456789` as
   * 1234567890123450000 and `=1+1` as a live formula (2026-11-25).
   */
  readonly values?: 'typed' | 'text';
}

export interface CsvWriteOptions {
  /**
   * The field separator, one character. `,` by default, except with
   * `utf-16le`, where it is a tab: Excel 16.115 read a UTF-16LE CSV
   * separated by commas as one field a line, and the tab-separated one
   * as columns (2026-11-25).
   */
  readonly delimiter?: string;
  /** The row end; `\r\n`, as Excel writes it, unless given. */
  readonly newline?: string;
  /**
   * `utf-8` (the default), `utf-16le` or `cp949` (which the standard
   * spells `euc-kr`). Any other name is refused.
   */
  readonly encoding?: CsvWriteEncoding;
  /**
   * Whether to start the file with a byte-order mark. On by default,
   * because without one Excel 16.115 read a UTF-8 CSV as its own system
   * code page and drew Korean text as mojibake (ko_KR, 2026-11-25).
   * CP949 has no mark, so this is off there and asking for it is refused.
   */
  readonly bom?: boolean;
  /**
   * Whether to put a `'` before a text field Excel would calculate, such as
   * `=1+1`. Off by default: the file gets what the workbook holds. Turn it on
   * when the values came from somebody else. The `'` stays visible in Excel.
   */
  readonly escapeFormulas?: boolean;
  /**
   * Whether to quote the fields that need it. On by default. Off writes
   * every field bare, for a reader that takes a `"` as a character like
   * any other; a field holding the delimiter or a row end is then
   * refused, because nothing could tell where it stops.
   */
  readonly quote?: boolean;
  /** Whether to write a leading `sep=` line, which Excel honours. */
  readonly separatorLine?: boolean;
}

/**
 * The value a field is read as. A number only when `String(Number(text))`
 * is the text itself, so `007`, `12.50` and `1e3` stay the strings they
 * were: every field that holds something comes back at the row and column
 * it was read from.
 *
 * The bytes are not the same. Row ends become `\r\n`, quotes that were not
 * needed go, and rows are written as wide as the last column holding a
 * value — so empty fields past that column, and rows past the last one
 * holding anything, are not kept. A sheet has no empty cell to hold them
 * with: `header,,` is a sheet of one cell.
 */
export function csvValue(text: string): CellValue {
  if (text === '') return EMPTY;
  const number = Number(text);
  if (Number.isFinite(number) && String(number) === text)
    return { kind: 'number', value: number };
  return { kind: 'string', value: text };
}

/**
 * Reads a CSV file into rows of values, fed text or bytes a chunk at a time
 * (one or the other, not both). A chunk may end anywhere; the rows are the
 * same as for the file in one piece.
 *
 * A UTF-16 file with no delimiter of its own is read as tab-separated,
 * which is the only way Excel 16.115 read one as columns (2026-11-25).
 */
export class CsvRowReader {
  private readonly decoder: CsvDecoder;
  private parser: CsvParser | undefined;

  constructor(
    private readonly options: CsvReadOptions,
    private readonly onRow: (row: readonly CellValue[]) => void,
  ) {
    // Both refuse what they cannot use here, before anything is read.
    this.decoder = new CsvDecoder(options.encoding);
    checkDelimiter(options.delimiter ?? ',');
  }

  write(chunk: string | Uint8Array): void {
    if (typeof chunk === 'string') this.open(false).write(chunk);
    else this.decoded(this.decoder.write(chunk));
  }

  end(): void {
    // A file of bytes is not over until its last character is whole; one
    // of text has no decoder that was given anything.
    if (this.parser === undefined || this.decoder.encoding !== undefined)
      this.decoded(this.decoder.end());
    this.parser!.end();
  }

  private decoded(text: string): void {
    const encoding = this.decoder.encoding;
    // The first bytes may not have said yet how the file is spelled, and
    // the delimiter depends on it.
    if (encoding === undefined) return;
    this.open(encoding === 'utf-16le' || encoding === 'utf-16be').write(text);
  }

  private open(wide: boolean): CsvParser {
    const asText = this.options.values === 'text';
    return (this.parser ??= new CsvParser(
      (row) =>
        this.onRow(
          row.map((field) =>
            asText
              ? field === ''
                ? EMPTY
                : { kind: 'string' as const, value: field }
              : csvValue(field),
          ),
        ),
      wide && this.options.delimiter === undefined
        ? { ...this.options, delimiter: '\t' }
        : this.options,
    ));
  }
}

/** Reads a whole CSV file into rows of values, row by row. */
export function readCsvRows(
  input: string | Uint8Array,
  options: CsvReadOptions,
  onRow: (row: readonly CellValue[]) => void,
): void {
  const reader = new CsvRowReader(options, onRow);
  reader.write(input);
  reader.end();
}

/**
 * Spells rows of values as lines of CSV text. It keeps nothing between
 * lines: a line depends on its values and on how many come before it.
 */
export class CsvLines {
  /** What goes before the first line: the `sep=` line, where one is asked for. */
  readonly start: string;
  private readonly delimiter: string;
  private readonly newline: string;

  constructor(private readonly options: CsvWriteOptions) {
    this.delimiter = checkDelimiter(
      options.delimiter ?? defaultDelimiter(options.encoding),
    );
    this.newline = options.newline ?? '\r\n';
    this.start = options.separatorLine
      ? `sep=${this.delimiter}${this.newline}`
      : '';
  }

  /** Line `at` (1-based), with its row end. */
  line(values: readonly CellValue[], at: number): string {
    const bare = this.options.quote === false;
    const guard = this.options.escapeFormulas ?? false;
    const { delimiter } = this;
    const fields = values.map((value) =>
      value.kind === 'empty' ? '' : csvText(value),
    );
    const line = (quote: boolean): string =>
      fields
        .map((text, i) => {
          if (text === '' && !quote) return '';
          const where = `row ${at}, field ${i + 1}`;
          const field = csvField(text, {
            where,
            delimiter,
            quote,
            bare,
            // Only text can be guarded: a `'` before a number would make
            // it the string `'-3` (see `isCsvText`).
            escapeFormulas: guard && isCsvText(values[i]!),
          });
          return bare ? unquoted(field, delimiter, where) : field;
        })
        .join(delimiter);
    let written = line(false);
    // A first line that would read as `sep=` has to be quoted, or reading
    // the file back takes it for the delimiter and loses the row.
    if (at === 1 && this.start === '' && isSeparatorLine(written)) {
      if (bare)
        throw new XcellError(
          `the CSV row ${at} cannot be written without quotes: ${JSON.stringify(written)} would name the delimiter`,
        );
      written = line(true);
    }
    return written + this.newline;
  }
}

/**
 * Writes rows of values as CSV text. A number in place of a row is one of
 * that many empty fields, which a sheet with cells far apart is mostly
 * made of.
 */
export function writeCsvText(
  rows: Iterable<readonly CellValue[] | number>,
  options: CsvWriteOptions = {},
): string {
  const lines = new CsvLines(options);
  let out = lines.start;
  let at = 0;
  let blank = { width: 0, line: '' };
  for (const values of rows) {
    at += 1;
    if (typeof values !== 'number') {
      out += lines.line(values, at);
      continue;
    }
    if (blank.width !== values)
      blank = {
        width: values,
        line: lines.line(new Array<CellValue>(values).fill(EMPTY), at),
      };
    out += blank.line;
  }
  return out;
}

/** A field without the quotes, where it can be read without them. */
function unquoted(field: string, delimiter: string, where: string): string {
  if (!field.startsWith('"')) return field;
  const text = field.slice(1, -1).replaceAll('""', '"');
  if (text.includes(delimiter) || /[\r\n]/u.test(text))
    throw new XcellError(
      `the CSV ${where} cannot be written without quotes: ${JSON.stringify(text)}`,
    );
  return text;
}

/** Excel reads a UTF-16 CSV as columns only when it is tab-separated. */
function defaultDelimiter(encoding: CsvWriteEncoding | undefined): string {
  // The name is the caller's: `UTF-16LE` is the same encoding as
  // `utf-16le` and has to get the same delimiter.
  return encoding !== undefined && normalizeEncoding(encoding) === 'utf-16le'
    ? '\t'
    : ',';
}

/** Writes rows of values as the bytes of a CSV file. */
export function writeCsvBytes(
  rows: Iterable<readonly CellValue[] | number>,
  options: CsvWriteOptions = {},
): Uint8Array<ArrayBuffer> {
  return encodeCsv(
    writeCsvText(rows, options),
    options.encoding ?? 'utf-8',
    options.bom,
  );
}
