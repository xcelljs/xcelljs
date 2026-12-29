import type { CsvReadOptions, CsvWriteOptions } from '../csv';
import type { CellValue } from '../model/value';
import type { CellInput } from './input';

import { CsvLines, CsvRowReader, encodeCsv } from '../csv';
import { MAX_ROWS } from '../model/address';
import { concatBytes } from '../util/bytes';
import { WriteError, XcellError } from '../util/errors';
import { Output } from '../util/output';
import { checkLength, toCellValue } from './input';

/**
 * What {@link readCsvStream} reads: a file in one piece, or anything that
 * hands one over in chunks — a response body, `blob.stream()`, a Node
 * stream. The chunks are all bytes or all text, and may end anywhere.
 */
export type CsvStreamInput =
  | string
  | Uint8Array
  | ArrayBuffer
  | Blob
  | ReadableStream<Uint8Array | string>
  | AsyncIterable<Uint8Array | string>;

/** How much is parsed before the rows found are handed over. */
const PIECE = 1 << 16;

/** Bytes are handed to the output in chunks of about this many. */
const FLUSH_BYTES = 1 << 16;

/**
 * Reads a CSV file one row at a time, with memory that does not grow with
 * the number of rows. The rows are those
 * {@link Workbook.readCsv} puts in a sheet: each field is the value it has
 * there, and a line with nothing on it is a row too, so the nth row given
 * is row n of the file.
 *
 * ```ts
 * for await (const row of readCsvStream(response.body!)) await ws.addRow(row);
 * ```
 *
 * Breaking out of the loop stops the source. Three things follow from not
 * putting the file in a sheet first. Bytes the encoding has no meaning for
 * are refused when they are reached, and by then earlier rows may have been
 * given. A quote that is not closed properly is refused after every row
 * before it has been given, and one that nothing closes only at the end of
 * the file, with all that follows it held until then. And nothing is held
 * to what a sheet can take: text past 32,767 characters, columns past XFD
 * and rows past 1,048,576 are given like any other, for
 * {@link SheetWriter.addRow} to refuse.
 */
export function readCsvStream(
  input: CsvStreamInput,
  options: Omit<CsvReadOptions, 'sheetName'> = {},
): AsyncGenerator<readonly CellValue[], void, undefined> {
  const ready: (readonly CellValue[])[] = [];
  // Made here and not in the generator, whose body waits for the first row
  // to be asked for: options it refuses are refused by this call.
  // Copied, because the caller may change its own object between rows.
  const reader = new CsvRowReader({ ...options }, (row) => ready.push(row));
  return rowsOf(input, reader, ready);
}

async function* rowsOf(
  input: CsvStreamInput,
  reader: CsvRowReader,
  ready: (readonly CellValue[])[],
): AsyncGenerator<readonly CellValue[], void, undefined> {
  let kind: string | undefined;
  for await (const chunk of chunksOf(input)) {
    if (typeof chunk !== 'string' && !(chunk instanceof Uint8Array))
      throw new XcellError('a CSV stream must hand over bytes or text');
    // Text was decoded by whoever made it, so nothing says how bytes beside
    // it are spelled.
    if ((kind ??= typeof chunk) !== typeof chunk)
      throw new XcellError(
        'a CSV stream must hand over bytes or text, not some of each',
      );
    // A file may come as one chunk, and all its rows at once would be what
    // this is here to avoid.
    for (let at = 0; at < chunk.length; at += PIECE) {
      const piece =
        typeof chunk === 'string'
          ? chunk.slice(at, at + PIECE)
          : chunk.subarray(at, at + PIECE);
      yield* found(() => reader.write(piece), ready);
    }
  }
  yield* found(() => reader.end(), ready);
}

/**
 * The rows `parse` finds. Those before one it refuses are given first, so
 * that how the file was cut does not decide which rows are.
 */
function* found(
  parse: () => void,
  ready: (readonly CellValue[])[],
): Generator<readonly CellValue[], void, undefined> {
  try {
    parse();
  } finally {
    yield* ready.splice(0);
  }
}

async function* chunksOf(
  input: CsvStreamInput,
): AsyncGenerator<Uint8Array | string> {
  if (typeof input === 'string' || input instanceof Uint8Array) yield input;
  else if (input instanceof ArrayBuffer) yield new Uint8Array(input);
  else if (input instanceof Blob) yield* readableChunks(input.stream());
  // Not every browser can loop over a ReadableStream, so it is asked for
  // its reader first.
  else if ('getReader' in input) yield* readableChunks(input);
  else yield* input;
}

async function* readableChunks(
  stream: ReadableStream<Uint8Array | string>,
): AsyncGenerator<Uint8Array | string> {
  const reader = stream.getReader();
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) return;
      yield value;
    }
  } finally {
    // Asks the source to stop, where it has not ended, and does not wait:
    // one branch of a tee()d stream settles only once the other is
    // cancelled too. The stream is the caller's, so the lock goes back.
    reader.cancel().catch(() => undefined);
    reader.releaseLock();
  }
}

/**
 * What a field is written from. A file may hold what a cell would not take
 * as input — an error code from a later Excel, a run in a font nothing can
 * be said about — and only its text reaches the CSV, so those go through as
 * `toCsv` lets them. A formula is its saved result.
 */
function fieldValue(input: CellInput): CellValue {
  // Half a surrogate pair is text to a CSV, where a cell would refuse it.
  if (typeof input === 'string') {
    checkLength(input.length);
    return { kind: 'string', value: input };
  }
  if (typeof input === 'object' && input !== null && 'kind' in input) {
    if (input.kind === 'formula') return fieldValue(input.result);
    if (input.kind === 'error') return input;
    if (input.kind === 'string' && typeof input.value === 'string')
      return fieldValue(input.value);
    if (input.kind === 'richText') {
      checkLength(input.runs.reduce((n, run) => n + run.text.length, 0));
      return input;
    }
  }
  return toCellValue(input);
}

export interface CsvRowOptions {
  /**
   * Which row of the file this is (1-based), for rows taken from a sheet
   * that skips some. The lines between are written empty. Defaults to the
   * row after the last one; must increase. A sheet has 1,048,576 rows, so
   * no number past that is taken; rows added without one may go on past it.
   */
  readonly row?: number;
}

/**
 * Writes a CSV file as a stream, row by row, with memory that does not grow
 * with the number of rows. The same rows give the same bytes as
 * {@link Worksheet.toCsv}, with one difference: a line is as wide as the
 * row it was given. `toCsv` makes every line as wide as the sheet, which
 * is not known here until the last row.
 *
 * Consume {@link readable} while writing — for example
 * `await Promise.all([pipe(writer.readable), produce(writer)])`. Rows are
 * accepted only as fast as the output is read (backpressure); awaiting
 * `close()` before anything reads the stream never finishes.
 */
export class CsvWriter {
  readonly readable: ReadableStream<Uint8Array>;
  private readonly out = new Output();
  private readonly lines: CsvLines;
  /** The options as they were given: the caller may change its own object. */
  private readonly options: CsvWriteOptions;
  /** A line with nothing on it, which is what a gap between rows is made of. */
  private readonly blank: Uint8Array;
  /** What is still to go out, in order: bytes, or how many blank lines. */
  private pending: (Uint8Array | number)[];
  /** The last flush, which the next one waits for. */
  private flushing: Promise<void> = Promise.resolve();
  private size = 0;
  private lastRow = 0;
  private state: 'open' | 'closing' | 'closed' | 'failed' = 'open';

  constructor(options: CsvWriteOptions = {}) {
    this.options = { ...options };
    this.lines = new CsvLines(this.options);
    // The byte-order mark goes out once, ahead of everything; this also
    // refuses an encoding that cannot be written.
    this.pending = [
      encodeCsv(
        this.lines.start,
        this.options.encoding ?? 'utf-8',
        this.options.bom,
      ),
    ];
    this.blank = this.encode(this.lines.line([], 1));
    this.readable = this.out.readable;
  }

  /**
   * Writes a row. `values[0]` is the first field; `undefined` and `null`
   * leave one empty. Text past 32,767 characters is refused, as a cell
   * refuses it: Excel 16.115 cut such a field off and spilled the rest into
   * the next row (2026-11-25). The row is encoded completely before any of it is
   * written, so a rejected row leaves the file as it was. Resolves when the
   * output can take more.
   */
  async addRow(
    values: readonly CellInput[],
    options: CsvRowOptions = {},
  ): Promise<void> {
    this.check();
    if (this.out.failed) return await this.reportFailure();
    const row = options.row ?? this.lastRow + 1;
    if (
      options.row !== undefined &&
      (!Number.isInteger(row) || row <= this.lastRow || row > MAX_ROWS)
    )
      throw new WriteError(
        `row ${row} cannot follow row ${this.lastRow}: rows must increase, up to ${MAX_ROWS}`,
      );
    const bytes = this.encode(this.lines.line(values.map(fieldValue), row));
    const gap = row - this.lastRow - 1;
    // Nothing waits from here on: a second `addRow` cannot take this row
    // number while this one is still writing.
    this.lastRow = row;
    if (gap > 0) this.pending.push(gap);
    this.pending.push(bytes);
    this.size += gap * this.blank.byteLength + bytes.byteLength;
    if (this.size >= FLUSH_BYTES) await this.guard(() => this.flush());
  }

  /** Writes what is left and ends {@link readable}. */
  async close(): Promise<void> {
    this.check();
    if (this.out.failed) return await this.reportFailure();
    // Nothing more is taken from here on, also from a caller that does not
    // wait for the closing.
    this.state = 'closing';
    await this.guard(async () => {
      await this.flush();
      await this.out.close();
    });
    this.state = 'closed';
  }

  /** Stops writing; {@link readable} errors instead of ending with part of a file. */
  async abort(reason?: unknown): Promise<void> {
    if (this.state === 'closed' || this.state === 'failed') return;
    await this.fail(reason ?? new WriteError('the CSV writer was aborted'));
  }

  private async fail(reason: unknown): Promise<void> {
    this.state = 'failed';
    await this.out.abort(reason);
  }

  private check(): void {
    if (this.state === 'closing')
      throw new WriteError('the CSV writer is closing');
    if (this.state === 'closed')
      throw new WriteError('the CSV writer is closed');
    if (this.state === 'failed')
      throw new WriteError('the CSV writer failed and was aborted');
  }

  /**
   * Throws what the output failed with. Asked for at every call, because
   * rows wait here until there are enough to write, and one nobody will
   * read was not written.
   */
  private async reportFailure(): Promise<void> {
    await this.guard(() => this.out.reportFailure());
  }

  /** Text after the start of the file, so with no byte-order mark. */
  private encode(text: string): Uint8Array {
    return encodeCsv(text, this.options.encoding ?? 'utf-8', false);
  }

  private async flush(): Promise<void> {
    const items = this.pending;
    this.pending = [];
    this.size = 0;
    // A flush may take several writes, and the rows of the next one come
    // after all of them.
    const flushed = this.flushing.then(async () => {
      for (const chunk of this.chunks(items)) await this.out.write(chunk);
    });
    this.flushing = flushed.catch(() => undefined);
    await flushed;
  }

  /** The bytes to write, made only as far as the output has taken them. */
  private *chunks(items: readonly (Uint8Array | number)[]) {
    let batch: Uint8Array[] = [];
    let size = 0;
    for (const item of items)
      for (const bytes of typeof item === 'number'
        ? this.blankLines(item)
        : [item]) {
        batch.push(bytes);
        size += bytes.byteLength;
        if (size < FLUSH_BYTES) continue;
        yield concatBytes(batch);
        batch = [];
        size = 0;
      }
    if (size > 0) yield concatBytes(batch);
  }

  /** `count` blank lines, no more of them at once than fill a chunk. */
  private *blankLines(count: number): Generator<Uint8Array> {
    const most = Math.ceil(FLUSH_BYTES / this.blank.byteLength);
    for (let left = count; left > 0; left -= most)
      yield concatBytes(
        Array.from({ length: Math.min(left, most) }, () => this.blank),
      );
  }

  /** Once the output has failed, no more rows are taken. */
  private async guard(work: () => Promise<void>): Promise<void> {
    try {
      await work();
    } catch (error) {
      // A reader may cancel without saying why.
      const reason =
        error ?? new WriteError('the CSV stream was cancelled by its reader');
      await this.fail(reason);
      throw reason;
    }
  }
}
