import type { CellValue } from '../model/value';

import { MAX_STRING_LENGTH } from '../codec/cells';
import { hasTime } from '../model/date';
import { valueToText } from '../model/value';
import { XcellError } from '../util/errors';

/**
 * The text a cell is written as. It is the value's own text
 * ({@link valueToText}) with one change: a date keeps the space between the
 * day and the time that ISO 8601 writes as `T`, because Excel 16.115 read
 * `2026-11-25 13:45:00` back as a date and `2026-11-25T13:45:00` as plain
 * text (ko_KR, 2026-11-25).
 *
 * A formula is written as the result cached in the file, and as an empty
 * field when it has none — xcelljs does not calculate, so there is nothing
 * else to write.
 */
export function csvText(value: CellValue): string {
  if (value.kind === 'date' && hasTime(value.value))
    return valueToText(value).replace('T', ' ');
  if (value.kind === 'formula' && value.result) return csvText(value.result);
  return valueToText(value);
}

/**
 * How a field Excel calculates begins. Excel 16.118 (ko_KR, 2026-12-23)
 * calculated a CSV field starting with `=`, `+`, `-` or `@`, with the
 * full-width form of one, or with a NUL before one, and kept as text
 * those with a space, a tab, a row end or a zero-width character before
 * it. Tab and CR are here for other programs, as OWASP lists them; U+FEFF
 * because at the start of a file it is the byte-order mark, not text.
 */
const CALCULATED = /^[=+\-@\uFF1D\uFF0B\uFF0D\uFF20\0\t\r\uFEFF]/;

/**
 * Whether a `'` may go before this value's text to keep Excel from
 * calculating it. Only text can be meant as text: a number written `-3`
 * would become the string `'-3`, since Excel keeps the quote as content —
 * 16.115 read a field of `'abc` as `'abc` (2026-11-25). An error is text
 * too: its code is whatever the file says, `=1+1` as well as `#N/A`.
 */
export function isCsvText(value: CellValue): boolean {
  if (value.kind === 'formula')
    return value.result !== undefined && isCsvText(value.result);
  return (
    value.kind === 'string' ||
    value.kind === 'richText' ||
    value.kind === 'error'
  );
}

export interface CsvFieldOptions {
  readonly delimiter: string;
  /**
   * Whether to quote the field even where it needs no quotes. The first
   * line of a file needs it when it would otherwise read as a `sep=` line
   * and set the delimiter instead of being a row of its own.
   */
  readonly quote?: boolean;
  /**
   * Whether to put a `'` before a text field Excel would read as a formula.
   * Off by default: xcelljs writes what the workbook holds, and Excel
   * 16.115 did calculate a field of `=1+1` opened from a CSV (2026-11-25),
   * so turn it on when the file is going somewhere a formula should not
   * run. The `'` stays visible in Excel — 16.115 showed a field of `'abc`
   * as `'abc` — which is the cost of turning it on.
   *
   * It guards the fields as they are written. A program told another
   * delimiter splits the lines elsewhere, and may find a formula inside
   * a field that has none at its start.
   */
  readonly escapeFormulas?: boolean;
  /**
   * Whether the quotes will be taken off again (`quote: false`): a `"`
   * the text starts with then opens a quoted field to a reader that
   * knows quotes, and hides what comes after it from the guard.
   */
  readonly bare?: boolean;
  /** Which field this is, for what is said when it is refused. */
  readonly where?: string;
}

/**
 * Whether a line, as it is written, would be read as a `sep=` line, which
 * says what the delimiter is instead of holding data. It takes the whole
 * line: with `=` for a delimiter, `sep` and `;` side by side spell one.
 */
export function isSeparatorLine(line: string): boolean {
  return line.startsWith('sep=') && [...line.slice(4)].length === 1;
}

/** One field, quoted only where it has to be (RFC 4180). */
export function csvField(text: string, options: CsvFieldOptions): string {
  const calculated =
    CALCULATED.test(text) || (options.bare === true && text.startsWith('"'));
  const guarded = options.escapeFormulas === true && calculated;
  const escaped = guarded ? `'${text}` : text;
  // The guard is a character of the field, and the one too many for text
  // as long as a cell takes: Excel spills such a field into the next row.
  if (guarded && escaped.length > MAX_STRING_LENGTH)
    throw new XcellError(
      `the CSV ${options.where ?? 'field'} is ${escaped.length} characters with the ' before it; Excel allows ${MAX_STRING_LENGTH}`,
    );
  const special =
    options.quote ||
    escaped.includes(options.delimiter) ||
    escaped.includes('"') ||
    escaped.includes('\n') ||
    escaped.includes('\r');
  return special ? `"${escaped.replaceAll('"', '""')}"` : escaped;
}
