import { XcellError } from '../util/errors';

/** How a CSV is taken apart. */
export interface CsvParserOptions {
  /** The field separator, one character; `,` unless a `sep=` line says otherwise. */
  readonly delimiter?: string;
  /**
   * Whether a leading `sep=;` line sets the delimiter instead of being read
   * as a row. Excel 16.115 honours one (2026-11-25), so the default is on.
   */
  readonly separatorLine?: boolean;
  /**
   * Whether a `sep=` line may change {@link delimiter}. On unless said
   * otherwise, so a file that names its own separator is read the way
   * Excel reads it. Off where the caller means its delimiter to stand —
   * `xcell convert --delimiter` does — and then the line is still taken
   * off the front rather than read as a row, because it is a direction to
   * the reader either way.
   */
  readonly delimiterFromFile?: boolean;
  /**
   * Whether a field may stand in quotes. Off for a file that never quotes
   * — a tab-separated dump, say — where a `"` is a character of the field
   * like any other. On unless said otherwise.
   */
  readonly quote?: boolean;
  /**
   * Whether whitespace may stand before the quote that opens a field, as in
   * `a, "b,c"`. On, it is dropped, and that is the two fields `a` and `b,c`,
   * which is how ExcelJS reads it. Off unless said otherwise: the field then
   * does not start with a quote, so its quotes are characters like any other
   * and the line is three fields. The space of a field without quotes, as in
   * `a, b`, is kept either way.
   */
  readonly spaceBeforeQuote?: boolean;
}

/** One character, as a delimiter must be. */
export function checkDelimiter(delimiter: string): string {
  if ([...delimiter].length !== 1)
    throw new XcellError(
      `a CSV delimiter is one character, not ${JSON.stringify(delimiter)}`,
    );
  if (delimiter === '"' || delimiter === '\r' || delimiter === '\n')
    throw new XcellError(
      `${JSON.stringify(delimiter)} cannot be a CSV delimiter`,
    );
  return delimiter;
}

/**
 * A CSV reader, fed decoded text a chunk at a time. It follows RFC 4180: a
 * quoted field may hold row ends and delimiters, and a quote inside one is
 * written twice. A row ends at `\r\n`, `\n` or a lone `\r`. A `"` in a field
 * that did not start with one is a character like any other; whether
 * whitespace may come before it is for
 * {@link CsvParserOptions.spaceBeforeQuote} to say.
 *
 * A quote that is not closed properly is refused with an {@link XcellError},
 * which names the row and the field it was opened in: one still open at the
 * end of the file, and one with anything but whitespace between it and the
 * delimiter or the row end. Read on, either runs rows together into one
 * field; Excel 16.115 did read `"unclosed,x\n` as one (2026-11-25).
 * Whitespace after a closing quote is not part of the field and is dropped:
 * `"A" ,b` is `A` and `b`.
 *
 * Rows are counted from 1 as they are handed over, so a `sep=` line is not
 * one, and a field with row ends in it does not add any.
 *
 * Rows are handed over as they finish, so the whole file never has to be in
 * memory, and a chunk may split anywhere — inside a field, inside a quote or
 * between the `\r` and the `\n` of one row end.
 */
export class CsvParser {
  private delimiter: string;
  /** Whether a `sep=` line may change the delimiter it was given. */
  private readonly fromFile: boolean;
  private readonly quotes: boolean;
  private readonly spaceBeforeQuote: boolean;
  /** Text held back while the first line is checked for `sep=`. */
  private sniff: string | undefined;
  private field = '';
  private row: string[] = [];
  /** Whether anything of the current row has been read (fields or a quote). */
  private started = false;
  private quoted = false;
  /** Inside a quoted field, a `"` was read and may be the escape of another. */
  private afterQuote = false;
  /** A quoted field has ended, and only whitespace may follow it. */
  private closed = false;
  /** Whether the field holds anything but whitespace, so no quote opens it. */
  private text = false;
  /** How many rows have been handed over. */
  private rows = 0;
  /** The last character was a `\r`, which an immediate `\n` completes. */
  private afterCarriageReturn = false;
  /**
   * A high surrogate the chunk ended on. A delimiter may be a character
   * outside the basic plane, so the halves have to be put back together
   * before anything is compared.
   */
  private highSurrogate = '';

  constructor(
    /**
     * Takes each row as it finishes. `blank` says the line had nothing on
     * it at all, where a line of `""` has a field that says nothing: both
     * give one empty string.
     */
    private readonly onRow: (row: string[], blank: boolean) => void,
    options: CsvParserOptions = {},
  ) {
    this.delimiter = checkDelimiter(options.delimiter ?? ',');
    this.fromFile = options.delimiterFromFile ?? true;
    this.quotes = options.quote ?? true;
    this.spaceBeforeQuote = options.spaceBeforeQuote ?? false;
    if (options.separatorLine ?? true) this.sniff = '';
  }

  write(text: string): void {
    let rest = this.highSurrogate + text;
    this.highSurrogate = '';
    const last = rest.charCodeAt(rest.length - 1);
    if (last >= 0xd800 && last <= 0xdbff) {
      this.highSurrogate = rest.slice(-1);
      rest = rest.slice(0, -1);
    }
    if (this.sniff !== undefined) {
      const held = this.sniff + rest;
      const end = held.search(/\r|\n/);
      if (end === -1) {
        // The first line is not here yet; nothing can be decided.
        if (held.length > SNIFF_LIMIT || !'sep='.startsWith(held.slice(0, 4))) {
          this.sniff = undefined;
          rest = held;
        } else {
          this.sniff = held;
          return;
        }
      } else {
        this.sniff = undefined;
        const line = held.slice(0, end);
        const after = held[end] === '\r' && held[end + 1] === '\n' ? 2 : 1;
        if (line.startsWith('sep=') && [...line.slice(4)].length === 1) {
          // The line goes either way; only its answer is the caller's to
          // overrule.
          if (this.fromFile) this.delimiter = checkDelimiter(line.slice(4));
          rest = held.slice(end + after);
          // The `\n` of a `\r\n` cut off by the chunk is still to come.
          if (after === 1 && held[end] === '\r' && held[end + 1] === undefined)
            this.afterCarriageReturn = true;
        } else rest = held;
      }
    }
    for (const char of rest) this.read(char);
  }

  /**
   * Finishes the last row, if the file did not end with a row end. Refuses
   * a file that ends inside a quoted field.
   */
  end(): void {
    const tail = this.highSurrogate;
    this.highSurrogate = '';
    if (this.sniff !== undefined) {
      const held = this.sniff + tail;
      this.sniff = undefined;
      for (const char of held) this.read(char);
    } else if (tail !== '') this.read(tail);
    this.afterCarriageReturn = false;
    if (this.quoted && !this.afterQuote)
      throw new XcellError(
        `the quote that opens ${this.where()} of the CSV is never closed`,
      );
    if (this.started || this.field !== '') this.finishRow();
  }

  private read(char: string): void {
    if (this.afterCarriageReturn) {
      this.afterCarriageReturn = false;
      // The `\n` of a `\r\n` was already counted as the row end.
      if (char === '\n') return;
    }
    if (this.quoted && !this.afterQuote) {
      if (char === '"') this.afterQuote = true;
      else this.field += char;
      return;
    }
    if (this.afterQuote) {
      this.afterQuote = false;
      if (char === '"') {
        this.field += '"';
        return;
      }
      this.quoted = false;
      this.closed = true;
    }
    if (char === this.delimiter) {
      this.row.push(this.field);
      this.field = '';
      this.closed = false;
      this.text = false;
      this.started = true;
      return;
    }
    if (char === '\n' || char === '\r') {
      this.afterCarriageReturn = char === '\r';
      this.finishRow();
      return;
    }
    // After the two above: a delimiter may be whitespace itself.
    if (this.closed) {
      if (/\s/u.test(char)) return;
      throw new XcellError(
        `the quote that opens ${this.where()} of the CSV closes before ${JSON.stringify(char)}, where only a delimiter or a row end may follow: a closing quote is missing, or a quote inside the field is not written twice`,
      );
    }
    if (this.quotes && char === '"' && !this.text) {
      this.field = '';
      this.quoted = true;
      this.started = true;
      return;
    }
    this.field += char;
    // Remembered, because looking through the field again at every quote
    // would take a time that grows with its square.
    this.text ||= !this.spaceBeforeQuote || !/\s/u.test(char);
  }

  /** The field being read. No row ends inside a quote, so it was opened here. */
  private where(): string {
    return `row ${this.rows + 1}, field ${this.row.length + 1}`;
  }

  private finishRow(): void {
    const blank = !this.started && this.field === '';
    this.row.push(this.field);
    this.field = '';
    this.quoted = false;
    this.afterQuote = false;
    this.closed = false;
    this.text = false;
    this.started = false;
    this.rows += 1;
    const row = this.row;
    this.row = [];
    this.onRow(row, blank);
  }
}

/** How much of the first line to hold while looking for `sep=`. */
const SNIFF_LIMIT = 8;
