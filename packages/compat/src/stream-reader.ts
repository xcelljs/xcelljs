import type {
  CellInput,
  CellRange,
  Hyperlink,
  SheetReader,
  StreamedCell,
} from '@xcelljs/core';

import type { Column } from './column';
import type { ReaderInput } from './input';
import type { Row } from './row';
import type { Worksheet } from './worksheet';

import {
  WorkbookReader as CoreWorkbookReader,
  XcellError,
  parseRange,
} from '@xcelljs/core';

import { Emitter } from './events';
import { pathToOpen } from './files';
import { bytesOf } from './input';
import { definePending } from './pending';
import { Range } from './range';
import { RelationshipType } from './value-type';
import { Workbook } from './workbook';

/**
 * ExcelJS's streaming reader (`ExcelJS.stream.xlsx.WorkbookReader`) over
 * the core's. The sheets and their rows come as they are read, and only
 * the row being looked at is held:
 *
 * ```js
 * for await (const sheet of new stream.xlsx.WorkbookReader(bytes))
 *   for await (const row of sheet) …
 * ```
 *
 * The row is an ordinary compat row — the cells, values and formats are
 * the ones ExcelJS code already reads — over a sheet of one row that is
 * emptied as the reading moves on.
 */

export interface WorkbookReaderOptionsLike {
  /** `'ignore'` reads no sheets at all. Default `'emit'`. */
  worksheets?: 'emit' | 'ignore';
  /** Only `'cache'`: the text of a cell is the text, never an index. */
  sharedStrings?: 'cache' | 'emit' | 'ignore';
  /**
   * `'cache'` puts a link on the cell it is for; `'emit'` tells the links
   * as events, and leaves the cells without. Default `'ignore'`.
   */
  hyperlinks?: 'cache' | 'emit' | 'ignore';
  /** `'cache'` puts the format on the cell it is for. Default `'ignore'`. */
  styles?: 'cache' | 'ignore';
  /** `'emit'` tells the parts of the file as `entry` events. */
  entries?: 'emit' | 'ignore';
}

const READER_OPTIONS = [
  'worksheets',
  'sharedStrings',
  'hyperlinks',
  'styles',
  'entries',
];

/** What a streaming read may be told to do, and what compat can do. */
function checkOptions(options: WorkbookReaderOptionsLike): void {
  const others = Object.keys(options).filter(
    (key) => !READER_OPTIONS.includes(key),
  );
  if (others.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${others
        .map((key) => `\`${key}\``)
        .join(
          ', ',
        )} on a streaming workbook reader yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  const said = (name: keyof WorkbookReaderOptionsLike, taken: string[]) => {
    const given = options[name];
    if (given !== undefined && !taken.includes(given))
      throw new XcellError(
        `@xcelljs/compat does not support \`${name}: '${given}'\` on a streaming workbook reader yet (it takes ${taken
          .map((one) => `'${one}'`)
          .join(' or ')}); see https://xcelljs.github.io/xcelljs/migration`,
      );
  };
  said('worksheets', ['emit', 'ignore']);
  // The text of a cell is the text: the core resolves the shared strings
  // as it reads, and an index in its place would be a different value.
  said('sharedStrings', ['cache']);
  said('hyperlinks', ['cache', 'emit', 'ignore']);
  said('styles', ['cache', 'ignore']);
  said('entries', ['emit', 'ignore']);
}

/** What a reader was told to do with the links: what its events are. */
type Links = NonNullable<WorkbookReaderOptionsLike['hyperlinks']>;

/**
 * What `parse()` of a workbook gives: its sheets, and their links where
 * the reader was made with `hyperlinks: 'emit'`.
 */
export type WorkbookReaderEvent<L extends Links = 'emit'> =
  | { eventType: 'worksheet'; value: WorksheetReader<L> }
  | (L extends 'emit'
      ? { eventType: 'hyperlinks'; value: HyperlinkReader }
      : never);

/** What `parse()` of a sheet gives: its rows, and then its links if asked. */
export type WorksheetReaderEvent<L extends Links = 'emit'> =
  | { eventType: 'row'; value: Row }
  | (L extends 'emit' ? { eventType: 'hyperlink'; value: SheetLink } : never);

/** Where a sheet has a link; `rId` finds it among the link's `hyperlink` events. */
export interface SheetLink {
  readonly ref: string;
  /** `undefined` for a link into the workbook itself, which has no target. */
  readonly rId: string | undefined;
}

export class WorkbookReader<L extends Links = 'ignore'> extends Emitter {
  private options: WorkbookReaderOptionsLike;
  private readonly source: Source;

  constructor(
    input: ReaderInput | string,
    options: WorkbookReaderOptionsLike & { hyperlinks?: L } = {},
  ) {
    super();
    this.source = sourceOf(input);
    checkOptions(options);
    this.options = options;
  }

  /** Each sheet in turn, as ExcelJS's README reads them. */
  async *[Symbol.asyncIterator](): AsyncGenerator<WorksheetReader<L>> {
    for await (const { eventType, value } of this.sheets(this.take()))
      if (eventType === 'worksheet') yield value as WorksheetReader<L>;
  }

  /**
   * Each sheet as an event, the way ExcelJS's `parse()` gives them:
   * `{ eventType: 'worksheet', value }`, and with `hyperlinks: 'emit'`
   * `{ eventType: 'hyperlinks', value }` after a sheet that links
   * anywhere. The bytes and the options may be given here instead of to
   * the constructor, as ExcelJS takes them.
   */
  async *parse(
    input?: ReaderInput | string,
    options?: WorkbookReaderOptionsLike,
  ): AsyncGenerator<WorkbookReaderEvent<L>> {
    for await (const event of this.sheets(this.take(input, options)))
      yield event as WorkbookReaderEvent<L>;
  }

  /**
   * Reads the whole workbook, telling the listeners as it goes:
   * `worksheet` for each sheet (its rows are read right after, so a
   * `row` listener goes on it there and then), `hyperlinks` and `entry`
   * where the options ask for them, then `end` and `finished`. A read that throws is told as `error`, as ExcelJS
   * tells it.
   */
  async read(
    input?: ReaderInput | string,
    options?: WorkbookReaderOptionsLike,
  ): Promise<void> {
    try {
      for await (const { eventType, value } of this.sheets(
        this.take(input, options),
      )) {
        this.emit(eventType, value);
        // The links are read by whoever asked for them, as in ExcelJS.
        if (eventType === 'worksheet') await value.read();
      }
      this.emit('end');
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }

  /**
   * What this read reads, and how. Bytes given to the call are **that
   * call's**: the next one with none of its own reads what the reader
   * was made with, as ExcelJS reads it (4.4.0 measured, 2026-12-01).
   * Options given to a call stay on the reader, which is ExcelJS's way
   * too — but the read holds the ones it started with, so two reads
   * running at once do not take each other's.
   */
  private take(
    input?: ReaderInput | string,
    options?: WorkbookReaderOptionsLike,
  ): {
    source: Source;
    options: WorkbookReaderOptionsLike;
    held: Workbook;
  } {
    if (options !== undefined) {
      checkOptions(options);
      this.options = options;
    }
    return {
      source: input === undefined ? this.source : sourceOf(input),
      options: this.options,
      // One workbook for the whole read, so a cell names the sheet it is
      // really in and the sheets read so far — and a read of its own, so
      // two reads never take each other's sheet names.
      held: buffer('read'),
    };
  }

  private async *sheets(reading: {
    source: Source;
    options: WorkbookReaderOptionsLike;
    held: Workbook;
  }): AsyncGenerator<WorkbookReaderEvent> {
    const { options, held } = reading;
    const entry = (value: { type: string; id?: string }) => {
      if (options.entries === 'emit') this.emit('entry', value);
    };
    const core = await CoreWorkbookReader.open(
      await bytesOf(await reading.source()),
    );
    // ExcelJS tells them as the archive happens to hold them; here they
    // come in the order they are read.
    for (const type of ['workbook', 'shared-strings', 'styles'])
      entry({ type });
    for (const sheet of core.sheets) {
      const id = String(sheet.id);
      entry({ type: 'worksheet', id });
      if (options.worksheets !== 'ignore')
        yield {
          eventType: 'worksheet',
          value: new WorksheetReader<'emit'>(this, sheet, options, held),
        };
      if (options.hyperlinks !== 'emit') continue;
      const links = new HyperlinkReader(this, sheet);
      if (!(await links.any())) continue;
      entry({ type: 'hyperlinks', id });
      yield { eventType: 'hyperlinks', value: links };
    }
  }
}

/**
 * The places outside the workbook one sheet links to, as the
 * `hyperlinks` event gives them: `read()` tells each as `hyperlink`.
 */
export class HyperlinkReader extends Emitter {
  /** @internal */
  constructor(
    readonly workbook: WorkbookReader<Links>,
    private readonly core: SheetReader,
  ) {
    super();
  }

  /** The id of the sheet whose links these are. */
  get id(): number {
    return this.core.id;
  }

  /** @internal Whether the sheet links anywhere outside the workbook. */
  async any(): Promise<boolean> {
    return (await linksOf(this.core)).some(({ rId }) => rId !== undefined);
  }

  /** Tells each link's target as `hyperlink`, then `finished`. */
  async read(): Promise<void> {
    for (const { rId, url } of await linksOf(this.core))
      if (rId !== undefined)
        this.emit('hyperlink', {
          type: RelationshipType.Hyperlink,
          rId,
          target: url,
          targetMode: 'External',
        });
    this.emit('finished');
  }
}

/**
 * A sheet's links, each that leads outside under an id of this reading's
 * own: the file's ids join two parts nobody sees here.
 */
async function linksOf(sheet: SheetReader): Promise<(SheetLink & Hyperlink)[]> {
  let external = 0;
  return (await sheet.info()).hyperlinks.map((link) => ({
    ...link,
    rId: link.url === undefined ? undefined : `rId${++external}`,
  }));
}

/** What is to be read, opened when the reading begins. */
type Source = () => ReaderInput | Promise<ReaderInput>;

/** A string is a file's path here, as it is to ExcelJS. */
function sourceOf(input: ReaderInput | string): Source {
  return typeof input === 'string'
    ? pathToOpen(
        input,
        'reading a file by its name',
        'give the bytes or a stream',
      )
    : () => input;
}

/** One sheet of a streaming read: its name, and its rows as they come. */
export class WorksheetReader<L extends Links = 'ignore'> extends Emitter {
  /** @internal */
  constructor(
    private readonly owner: WorkbookReader<Links>,
    private readonly core: SheetReader,
    private readonly options: WorkbookReaderOptionsLike,
    /** The workbook this read holds its rows in, shared by its sheets. */
    private readonly book: Workbook,
  ) {
    super();
  }

  get workbook(): WorkbookReader<Links> {
    return this.owner;
  }

  get name(): string {
    return this.core.name;
  }

  /** The sheet's own id, as the document reader gives it. */
  get id(): number {
    return this.core.id;
  }

  get state(): 'visible' | 'hidden' | 'veryHidden' {
    return this.core.state;
  }

  /**
   * The block of cells the file says the sheet uses (`<dimension>`), as
   * ExcelJS's `Range`. Before the first row is read it is the empty
   * range (`A1:A1`): ExcelJS has not looked at the sheet yet either,
   * and says the same (4.4.0 measured, 2026-12-01).
   */
  get dimensions(): Range {
    return Range.of(this.used);
  }

  /** What the file says the sheet uses, once a row has been read. */
  private used: CellRange | undefined;

  /**
   * The columns the rows read so far have cells in, as ExcelJS gives
   * them: **nothing at all** until a row has been read, and then one
   * column per column seen, with nothing said of its width — a
   * streaming read does not look at `<cols>` (4.4.0 measured,
   * 2026-12-01).
   */
  get columns(): Column[] | null {
    if (this.widest === 0) return null;
    const sheet = this.held();
    // A column asked for is a column the sheet has, as in ExcelJS: the
    // list reaches as far as the cells read or the columns asked after.
    const last = Math.max(this.widest, this.asked);
    return Array.from({ length: last }, (_, at) => sheet.getColumn(at + 1));
  }

  /**
   * One column of the sheet, by its number or its letter. As in
   * ExcelJS, a column the rows have not reached is a column all the
   * same: it says where it is and nothing more.
   */
  getColumn(indexOrKey: number | string): Column {
    const column = this.held().getColumn(indexOrKey);
    this.asked = Math.max(this.asked, column.number);
    return column;
  }

  /**
   * The key a column goes by, kept as the sheet being read keeps it:
   * `getColumn(key)` then finds the column it stands for.
   */
  setColumnKey(key: string, column: Column): void {
    this.held().setColumnKey(key, column);
  }

  /** The column that key stands for, if any. */
  getColumnKey(key: string): Column | undefined {
    return this.held().getColumnKey(key);
  }

  /** Takes the key away; `getColumn(key)` then reads it as a letter. */
  deleteColumnKey(key: string): void {
    this.held().deleteColumnKey(key);
  }

  /** Each keyed column in turn, in the order the keys were given. */
  eachColumnKey(each: (column: Column, key: string) => void): void {
    this.held().eachColumnKey(each);
  }

  /** The furthest column anybody has asked this sheet for. */
  private asked = 0;

  /** How many columns the rows read so far have cells in. */
  private widest = 0;

  private buffer: Worksheet | undefined;

  /**
   * The sheet the rows being read are held in, made when first needed:
   * a sheet of its own, named as the file names this one so that
   * `row.worksheet.name` is the name the reading is of. A field, not a
   * method, so that nothing of ours shows up on the surface a test
   * compares with ExcelJS's.
   */
  private readonly held = (): Worksheet => {
    if (!this.buffer) {
      this.buffer = this.book.addBufferedSheet(this.name);
      // The sheet is the one the file names, id and all: the buffer
      // workbook hands its own ids out in the order sheets are read,
      // which a file's ids need not follow.
      this.buffer.tellId(this.core.id);
      this.buffer.streamed = () => Promise.resolve();
    }
    return this.buffer;
  };

  /** Each row in turn. The row before is let go of as the next one comes. */
  async *[Symbol.asyncIterator](): AsyncGenerator<Row> {
    for await (const events of this.parse())
      for (const { eventType, value } of events)
        if (eventType === 'row') yield value;
  }

  /**
   * Reads the sheet, telling the listeners: `row` for each row,
   * `hyperlink` for each link with `hyperlinks: 'emit'`, then
   * `finished`. A read that throws is told as `error`, as ExcelJS
   * tells it.
   */
  async read(): Promise<void> {
    try {
      for await (const events of this.parse())
        for (const { eventType, value } of events) this.emit(eventType, value);
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }

  /**
   * The rows as events, the way ExcelJS's `parse()` gives them: a
   * **list** of `{ eventType: 'row', value }` each time. ExcelJS puts
   * in one list the rows one chunk of the file held; compat gives one
   * row at a time, since that is what it holds. With `hyperlinks:
   * 'emit'` a list of `{ eventType: 'hyperlink', value }` comes last.
   */
  async *parse(): AsyncGenerator<WorksheetReaderEvent<L>[]> {
    // The row being looked at is held in a sheet of its own (see
    // {@link held}). A row the sheet before handed out says it is gone
    // rather than reading as a row of this one: the sheet is armed with
    // `streamed` so that it says so (`Worksheet.stillHere`), and
    // committing a row that is being read does nothing, as it does on a
    // workbook held in memory.
    const sheet = this.held();
    // A link is written over a range of cells as readily as over one
    // (`ref="A1:C1"`), and a cell may hold nothing else at all, so the
    // ranges are kept and every cell each one covers is given the link.
    const links =
      this.options.hyperlinks === 'cache'
        ? (await this.core.info()).hyperlinks.map((link) => {
            const { ref, ...held } = link;
            // The core reads the ref from the file, so it is a range.
            return { over: parseRange(ref)!, link: held };
          })
        : [];
    const styles = this.options.styles === 'cache';
    // Where the text of each shared formula group was, by `si`, for the
    // rows below that only say which group they are in. The cell itself
    // goes with its row; this is forgotten once the group's last row has
    // been read.
    const groups = new Map<
      number,
      {
        address: string;
        row: number;
        col: number;
        formula: string;
        bottom: number;
      }
    >();
    sheet.sharedFrom = (index) => groups.get(index)?.address;
    // The text goes with the address: a cell below reads it moved by how
    // far away it is, and the cell that held it is gone by then.
    sheet.core.sharedTold = (index) => groups.get(index);
    let last = 0;
    for await (const streamed of this.core.rows()) {
      if (last > 0) sheet.releaseRow(last);
      for (const [index, group] of groups)
        if (group.bottom < streamed.number) groups.delete(index);
      const put = (cell: StreamedCell): void => {
        const into = sheet.core.cell(streamed.number, cell.col);
        let value = cell.value;
        if (value.kind === 'formula' && value.shared?.ref !== undefined) {
          groups.set(value.shared.index, {
            address: into.address,
            row: into.row,
            col: into.col,
            formula: value.formula,
            bottom: parseRange(value.shared.ref)!.bottom,
          });
          // Written as the formula it holds, which is what ExcelJS reads
          // such a cell as: a group of its own in the buffer would have
          // to be kept for as long as the read lasts, since the core
          // will not have a group's anchor taken away.
          const { shared: _group, ...own } = value;
          value = own;
        }
        // A cell that only says which group it is in is written as the
        // file holds it: the buffer mirrors what was read, and the group
        // whose text it names is a row that may already be gone.
        if (value.kind === 'formula' && value.shared !== undefined)
          into.putAsRead(value);
        else into.value = value as CellInput;
        if (styles) into.style = cell.style;
        // The cells are written through the core, so the sheet is told
        // what is in this row rather than finding it stale.
        sheet.cellWritten(streamed.number, cell.col, false);
      };
      // An array formula covers cells that hold its cached results, and
      // the core lets nothing be written into one once it is there, so
      // the cells it covers go in first.
      const spread: StreamedCell[] = [];
      for (const cell of streamed.cells) {
        if (cell.value.kind === 'formula' && cell.value.array !== undefined)
          spread.push(cell);
        else put(cell);
      }
      for (const cell of spread) put(cell);
      for (const { over, link } of links) {
        if (streamed.number < over.top || streamed.number > over.bottom)
          continue;
        for (let col = over.left; col <= over.right; col++)
          sheet.core.cell(streamed.number, col).hyperlink = link;
      }
      const row = sheet.core.row(streamed.number);
      if (streamed.height !== undefined) row.height = streamed.height;
      if (streamed.hidden) row.hidden = true;
      if (streamed.outlineLevel !== 0) row.outlineLevel = streamed.outlineLevel;
      last = streamed.number;
      // A sheet being read says what it uses once it has been looked
      // at, as ExcelJS's does.
      this.used ??= parseRange((await this.core.info()).dimension ?? '');
      for (const cell of streamed.cells)
        this.widest = Math.max(this.widest, cell.col);
      yield [{ eventType: 'row', value: sheet.getRow(streamed.number) }];
    }
    if (last > 0) sheet.releaseRow(last);
    if (this.options.hyperlinks !== 'emit') return;
    const told = (await linksOf(this.core)).map(({ ref, rId }) => ({
      eventType: 'hyperlink' as const,
      value: { ref, rId },
    }));
    if (told.length > 0) yield told as WorksheetReaderEvent<L>[];
  }
}

/** ExcelJS members a streaming read does not carry. */
export const PENDING_STREAM_READ_WORKBOOK = ['styles'] as const;

definePending(WorkbookReader.prototype, PENDING_STREAM_READ_WORKBOOK);

/** The same for one sheet of it. */
export const PENDING_STREAM_READ_WORKSHEET = ['destroy'] as const;

definePending(WorksheetReader.prototype, PENDING_STREAM_READ_WORKSHEET);

/** A workbook that holds the rows a streaming read has in hand. */
function buffer(kind: 'read'): Workbook {
  const book = new Workbook();
  book.buffering = kind;
  return book;
}
