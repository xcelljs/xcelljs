import type {
  CellInput,
  CellSpec,
  RowOptions,
  SheetWriter,
} from '@xcelljs/core';

import type { Cell } from './cell';
import type { Column, ColumnDefinition } from './column';
import type { ConditionalFormattingLike } from './conditional-format';
import type { DataValidations } from './data-validations';
import type { DefinedNames } from './defined-names';
import type { DeepReadonly } from './frozen';
import type { ImageLike, MediaModel } from './image';
import type { AutoFilter, RangeArgs } from './merge';
import type { WritableLike } from './outlet';
import type { CompatHeaderFooter, PageSetupHandle } from './page-setup';
import type { CompatProtectOptions } from './protection';
import type { EachCellOptions, Row, RowInput } from './row';
import type { SheetPropertyName } from './sheet-properties';
import type { CompatSheetProtection } from './sheet-protection';
import type { BookViewLike } from './view';
import type { ViewLike, ViewModel } from './view';
import type { RowBreak, Worksheet } from './worksheet';

import {
  WorkbookWriter as CoreWorkbookWriter,
  XcellError,
  imageInfo,
} from '@xcelljs/core';

import {
  planConditionalFormatting,
  saidConditionalFormatting,
  toldConditionalFormatting,
} from './conditional-format';
import { pathToWrite } from './files';
import { toCoreColor } from './font';
import { deepFreeze } from './frozen';
import { type Writable, plainCopy } from './live';
import { asBuffer } from './node-buffer';
import { Outlet } from './outlet';
import { definePending } from './pending';
import { Range } from './range';
import { type SheetProperties, applyProperties } from './sheet-properties';
import { WorkbookReader } from './stream-reader';
import { toldBookViews } from './view';
import { DATE_FORMAT, type SheetOptions, Workbook } from './workbook';
import { rowOf } from './worksheet';

/** A row of a sheet, as `eachRow` is given one. */
type EachRow = (row: Row, rowNumber: number) => void;

/** Rules a streamed sheet is told to apply, until it is committed. */
type PlannedFormat = ReturnType<typeof planConditionalFormatting>;

/**
 * ExcelJS's streaming writer (`ExcelJS.stream.xlsx.WorkbookWriter`) over the
 * core's. The point of it is memory: a row goes out as it is committed
 * instead of being held until the end.
 *
 * The rows that are not committed yet live in a workbook of its own — an
 * ordinary compat worksheet, so `getCell`, styles and merges across rows
 * are the ones ExcelJS code already uses — and committing hands those rows
 * to the core's `SheetWriter` and empties them, so what is held is what is
 * still being written.
 */

/** The bytes a writer with no stream of its own keeps (ExcelJS's `StreamBuf`). */
export interface StreamBufLike {
  /**
   * Everything written since the last read, or `null` where nothing is
   * waiting: what is read is used up, as ExcelJS's own buffer reads.
   */
  read(): Uint8Array | null;
}

export interface WorkbookWriterOptionsLike {
  /** Where the bytes go. Without one they are kept in {@link WorkbookWriter.stream}. */
  stream?: WritableLike;
  /** The file they go to instead, by its path, where no stream is given. */
  filename?: string;
  /** Store repeated text once (the core's `sharedStrings`). Default `false`. */
  useSharedStrings?: boolean;
  /**
   * ExcelJS's switch for leaving formatting out of a streamed file. compat
   * writes it either way (apps/docs/migration.md).
   */
  useStyles?: boolean;
  /**
   * ExcelJS's options for its zip library. `forceZip64` is done as asked;
   * how hard to compress (`zlib`, `store`) is taken and changes nothing,
   * since the file holds the same either way.
   */
  zip?: { forceZip64?: boolean; store?: boolean; zlib?: object };
}

const ZIP_OPTIONS = ['forceZip64', 'store', 'zlib'];

const WRITER_OPTIONS = [
  'stream',
  'filename',
  'useSharedStrings',
  'useStyles',
  'zip',
];

export class WorkbookWriter {
  /** @internal The core writer every committed row goes to. */
  readonly core: CoreWorkbookWriter;
  /** The bytes, where no stream was given to write them to. */
  readonly stream: StreamBufLike | undefined;
  /** The rows not written yet, one sheet each. */
  /**
   * The rows this writer has in hand, held in a workbook of its own. A
   * cell of a streamed sheet names it as its workbook, so it says it is
   * a buffer and turns down what belongs to this writer.
   */
  private readonly buffer = ((book: Workbook) => {
    book.buffering = 'write';
    return book;
  })(new Workbook());

  /**
   * The names go out with the last part, which `commit()` writes after
   * the sheets: one given once the commit has begun would land in the
   * file although the caller has been told the workbook is closing. The
   * buffer's own names say no from then on — `definedNames` and a
   * cell's `name` both go through it.
   */
  private readonly guard = (this.buffer.definedNames.beforeWrite = () => {
    if (this.done)
      throw new XcellError(
        'the workbook is already committed, so a name would not be written',
      );
  });
  /** The part each image id's bytes went into, once a sheet wrote them. */
  private readonly written = new Map<number, string>();
  private readonly sheets: WorksheetWriter[] = [];
  /** The bytes going out; what goes wrong there is thrown at the commit. */
  private readonly pump: Promise<void>;
  private failure: { error: unknown } | undefined;
  private done = false;
  /** The sheets being closed, one after another. */
  private writing: Promise<void> = Promise.resolve();
  /** Whether a sheet is in the middle of being closed. */
  private closing = false;

  constructor(options: WorkbookWriterOptionsLike = {}) {
    checkOptions(options);
    this.core = new CoreWorkbookWriter({
      sharedStrings: options.useSharedStrings ?? false,
      zip64: options.zip?.forceZip64 ?? false,
    });
    this.core.dateTimeFormat = DATE_FORMAT;
    const kept: Uint8Array[] = [];
    // As in ExcelJS, a stream comes before a file name.
    const file =
      options.stream === undefined && options.filename
        ? pathToWrite(
            options.filename,
            'a streaming writer’s `filename`',
            'give it a `stream`, or read what it keeps in `stream`',
          )
        : undefined;
    const out = options.stream ?? file;
    if (out === undefined)
      this.stream = {
        // What is read is used up, as ExcelJS's `StreamBuf` reads.
        read: () => {
          if (kept.length === 0) return null;
          const all = join(kept);
          kept.length = 0;
          return asBuffer(all);
        },
      };
    this.pump = this.pour(out && new Outlet(out), kept).finally(() => {
      // The file is this writer's own: one that was not finished is still
      // open, and nobody else has it to close.
      file?.destroy();
    });
  }

  /**
   * Takes a picture into the workbook and gives back the id a sheet
   * puts behind its cells with `addBackgroundImage`. ExcelJS's
   * streaming writer takes this one and no other picture: there is no
   * `ws.addImage` there (4.4.0, 2026-12-04).
   */
  addImage(image: ImageLike): number {
    return this.buffer.addImage(image);
  }

  /** @internal The bytes behind an id this workbook handed out. */
  imageBytes(id: number): { data: Uint8Array; extension: string } {
    return this.buffer.imageBytes(id);
  }

  /** A picture this workbook was given, as ExcelJS hands it back. */
  getImage(id: number): MediaModel & { readonly buffer: Uint8Array } {
    return this.buffer.getImage(id);
  }

  /**
   * The pictures this writer was given, in id order (`wb.media`).
   * Nothing is read here, so every one of them is a picture somebody
   * handed over, with no name of a file's own.
   */
  get media(): readonly MediaModel[] {
    return this.buffer.media;
  }

  /** @internal The part an id's bytes were written to, once one has them. */
  partOfImage(id: number): string | undefined {
    return this.written.get(id);
  }

  /** @internal Says which part an id's bytes went into. */
  noteImagePart(part: string, id: number): void {
    this.written.set(id, part);
  }

  /**
   * A sheet to write. As in ExcelJS it cannot be removed, and its rows go
   * out as they are committed; unlike ExcelJS, the sheets are written one
   * at a time, in the order they were added (apps/docs/migration.md).
   */
  addWorksheet(name?: string, options?: SheetOptions): WorksheetWriter {
    this.check();
    if (this.done) throw new XcellError('the workbook is already committed');
    // The properties go on after the sheet is on the list, so a name the
    // sheet turns down still leaves a sheet `getWorksheet` can reach —
    // the buffer workbook keeps it either way, and a second `addWorksheet`
    // under the same name would be refused as a duplicate.
    const { properties, ...rest } = options ?? {};
    const sheet = new WorksheetWriter(
      this,
      this.buffer.addBufferedSheet(name, rest),
      this.sheets.length + 1,
    );
    this.sheets.push(sheet);
    if (properties !== undefined) applyProperties(sheet.properties, properties);
    return sheet;
  }

  getWorksheet(id?: string | number): WorksheetWriter | undefined {
    if (typeof id === 'number')
      return this.sheets.find((sheet) => sheet.id === id);
    if (typeof id === 'string')
      return this.sheets.find((sheet) => sheet.name === id);
    return this.sheets[0];
  }

  /**
   * The names the workbook gives formulas, as `wb.definedNames` does: a
   * streaming workbook writes them with its last part, so a name may be
   * given at any time before the commit — through a cell's `name` too.
   */
  get definedNames(): DefinedNames {
    return this.buffer.definedNames;
  }

  // ===== what the workbook says about itself ==============================

  /**
   * What the file says about itself (`docProps/core.xml`), as the
   * document workbook says it. The part is written with the last ones,
   * so any of these may be said at any time **before the commit**;
   * saying one after is refused rather than taken and dropped (ExcelJS
   * takes it into its model and writes the file without it — 4.4.0
   * measured, 2026-12-11).
   */
  get creator(): string | undefined {
    return this.buffer.creator;
  }

  set creator(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.creator = value;
  }

  get lastModifiedBy(): string | undefined {
    return this.buffer.lastModifiedBy;
  }

  set lastModifiedBy(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.lastModifiedBy = value;
  }

  get title(): string | undefined {
    return this.buffer.title;
  }

  set title(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.title = value;
  }

  get subject(): string | undefined {
    return this.buffer.subject;
  }

  set subject(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.subject = value;
  }

  get keywords(): string | undefined {
    return this.buffer.keywords;
  }

  set keywords(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.keywords = value;
  }

  get category(): string | undefined {
    return this.buffer.category;
  }

  set category(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.category = value;
  }

  get description(): string | undefined {
    return this.buffer.description;
  }

  set description(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.description = value;
  }

  get language(): string | undefined {
    return this.buffer.language;
  }

  set language(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.language = value;
  }

  get revision(): number | undefined {
    return this.buffer.revision;
  }

  set revision(value: number | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.revision = value;
  }

  get company(): string | undefined {
    return this.buffer.company;
  }

  set company(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.company = value;
  }

  get manager(): string | undefined {
    return this.buffer.manager;
  }

  set manager(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.manager = value;
  }

  get contentStatus(): string | undefined {
    return this.buffer.contentStatus;
  }

  set contentStatus(value: string | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.contentStatus = value;
  }

  get created(): Date | undefined {
    return this.buffer.created;
  }

  set created(value: Date | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.created = value;
  }

  get modified(): Date | undefined {
    return this.buffer.modified;
  }

  set modified(value: Date | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.modified = value;
  }

  get lastPrinted(): Date | undefined {
    return this.buffer.lastPrinted;
  }

  set lastPrinted(value: Date | undefined) {
    this.beforeCommit('what the workbook says about itself');
    this.buffer.lastPrinted = value;
  }

  /**
   * The windows the workbook opens in (`<bookViews>`), written with
   * `xl/workbook.xml` at the commit — so these too may be said until
   * then. A sheet's own view names one of these by number, so a window
   * a sheet has already named cannot be taken away.
   */
  get views(): readonly DeepReadonly<BookViewLike>[] | undefined {
    // A reading: the writer has to be told of a change, which `views = …`
    // does and one made inside the array would not.
    return (
      this.buffer.views &&
      deepFreeze(plainCopy(this.buffer.views) as BookViewLike[])
    );
  }

  set views(views: readonly BookViewLike[]) {
    this.beforeCommit('the windows the workbook opens in');
    // Every window read once, so the reading and the file cannot
    // disagree about what it said.
    const told = toldBookViews(views);
    // The workbook first: it holds every sheet's views, the ones not
    // written yet included, so it turns down a window a sheet names
    // that the writer has not been told of. Nothing the workbook takes
    // is turned down after it.
    this.buffer.views = told;
    // Straight on to the writer, not at the commit: a sheet's own view
    // names one of these windows, and a sheet is opened as its first
    // row goes out — long before the commit.
    this.core.views = this.buffer.xcelljs.views;
  }

  /** @internal Refuses what the commit has already written past. */
  private beforeCommit(what: string): void {
    if (this.done)
      throw new XcellError(
        `the workbook is already committed, so ${what} would not be written`,
      );
  }

  /** The next sheet id, as ExcelJS counts them. */
  get nextId(): number {
    return this.sheets.length + 1;
  }

  /**
   * Finishes the workbook: every sheet is committed in turn, with the rows
   * it still holds, and the bytes are flushed.
   */
  async commit(): Promise<void> {
    if (this.done) throw new XcellError('the workbook is already committed');
    this.done = true;
    // Said now, not once the sheets have been written: a caller that
    // does not wait for this would otherwise still be let in.
    for (const sheet of this.sheets) sheet.seal();
    try {
      await this.writing;
      for (const sheet of this.sheets) await sheet.finish();
      this.check();
      // The names cells and `definedNames` were given are the workbook's,
      // not any one sheet's, so they go out with the last part.
      for (const held of this.buffer.xcelljs.names)
        this.core.setName(held.name, held.formula, {
          sheet: held.sheet,
          hidden: held.hidden,
        });
      // What the workbook says about itself goes out with them: the
      // part is written only where something was said.
      const said = this.buffer.xcelljs.properties;
      if (Object.keys(said).length > 0) this.core.properties = said;
      await this.core.close();
    } catch (error) {
      await this.core.abort(error);
      await this.pump;
      throw error;
    }
    await this.pump;
    this.check();
  }

  /** @internal Reads the core's bytes into the stream, or keeps them. */
  private async pour(
    out: Outlet | undefined,
    kept: Uint8Array[],
  ): Promise<void> {
    const reader = this.core.readable.getReader();
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        if (out === undefined) kept.push(value);
        else await out.put(value);
      }
      await out?.close();
    } catch (error) {
      this.failed(error);
      // Nothing is reading any more, so the rows waiting for the output to
      // take them would wait for ever: the writer is stopped instead. It
      // says what it was stopped with, which is what is kept already, and
      // the commit is where it is thrown.
      await this.core.abort(error);
    } finally {
      out?.release();
    }
  }

  /**
   * @internal Whether this is the sheet being written: the parts of a zip
   * cannot interleave, so the sheets go out in the order they were added
   * and a later one holds its rows until its turn.
   */
  mine(sheet: WorksheetWriter): boolean {
    return this.sheets.find((other) => !other.done) === sheet && !this.closing;
  }

  /**
   * @internal Closes the sheets that are done, in turn, and lets the next
   * one write what it is holding.
   */
  advance(): void {
    this.writing = this.writing
      .then(() => this.step())
      .catch((error: unknown) => this.failed(error));
  }

  private async step(): Promise<void> {
    for (const sheet of this.sheets) {
      if (sheet.done) continue;
      sheet.pour();
      if (!sheet.ended) return;
      this.closing = true;
      try {
        await sheet.finish();
      } finally {
        this.closing = false;
      }
    }
  }

  /** @internal Throws what a row committed without `await` left behind. */
  check(): void {
    if (this.failure) throw this.failure.error;
  }

  /** @internal Keeps the first failure, for the next call that can throw. */
  failed(error: unknown): void {
    this.failure ??= { error };
  }
}

/**
 * One sheet of a streaming workbook. What is not committed yet lives in
 * {@link buffer}; committing writes those rows out and empties them.
 */
export class WorksheetWriter {
  /** The core writer, once this sheet is the one being written. */
  private writer: SheetWriter | undefined;
  /** The last row written out. */
  private written = 0;
  /** The highest row this sheet has been told to commit. */
  private wanted = 0;
  /** The last row handed to the core: waiting for it waits for them all. */
  private last: Promise<void> = Promise.resolve();
  /** @internal Whether the sheet has been told it is done. */
  ending = false;
  private closed = false;
  /** Whether the sheet was fitting to pages when its first row went out. */
  private fitted = false;

  private readonly formats: PlannedFormat[] = [];
  /**
   * The rules as the caller said them, which is what ExcelJS's
   * streaming sheet lists in `conditionalFormatting`.
   */
  private readonly told: DeepReadonly<ConditionalFormattingLike>[] = [];
  /**
   * The block the rows written out so far cover, as `dimensions`
   * counts it: nothing until a row with a cell in it has gone.
   */
  private poured: Block = EMPTY_BLOCK;
  /** The picture to put behind the cells, by its workbook id. */
  private background: number | undefined;

  /** @internal */
  constructor(
    private readonly owner: WorkbookWriter,
    /** @internal The rows that are not written yet. */
    readonly buffer: Worksheet,
    readonly id: number,
  ) {
    buffer.streamed = (row) => this.commitTo(row);
  }

  get workbook(): WorkbookWriter {
    return this.owner;
  }

  get name(): string {
    return this.buffer.name;
  }

  get state(): 'visible' | 'hidden' | 'veryHidden' {
    return this.buffer.state;
  }

  /** Shows the sheet or hides it, before its first row is committed. */
  set state(state: 'visible' | 'hidden' | 'veryHidden') {
    this.ahead('state');
    this.buffer.state = state;
  }

  /** Whether the sheet is written out and closed. */
  get committed(): boolean {
    return this.closed;
  }

  // ===== what the sheet says ahead of its rows ============================

  get views(): Writable<ViewModel>[] {
    return this.buffer.views;
  }

  set views(views: readonly ViewLike[]) {
    this.ahead('views');
    this.buffer.views = views;
  }

  /**
   * The sheet's own properties, as {@link Worksheet.properties}. They go
   * out in front of the rows, so what is said after the first row is
   * committed would not reach the file and is refused.
   */
  get properties(): SheetProperties {
    this.ahead('properties');
    return this.buffer.properties;
  }

  get columns(): Column[] {
    return this.buffer.columns;
  }

  set columns(definitions: readonly ColumnDefinition[]) {
    this.ahead('columns');
    this.buffer.columns = definitions;
  }

  getColumn(indexOrKey: number | string): Column {
    return this.buffer.getColumn(indexOrKey);
  }

  getColumnKey(key: string): Column | undefined {
    return this.buffer.getColumnKey(key);
  }

  setColumnKey(key: string, column: Column): void {
    this.buffer.setColumnKey(key, column);
  }

  deleteColumnKey(key: string): void {
    this.buffer.deleteColumnKey(key);
  }

  eachColumnKey(each: (column: Column, key: string) => void): void {
    this.buffer.eachColumnKey(each);
  }

  // ===== what it says until it is committed ===============================

  get pageSetup(): PageSetupHandle {
    return this.buffer.pageSetup;
  }

  get headerFooter(): CompatHeaderFooter {
    return this.buffer.headerFooter;
  }

  get autoFilter(): AutoFilter | undefined {
    return this.buffer.autoFilter;
  }

  set autoFilter(filter: AutoFilter | null | undefined) {
    this.buffer.autoFilter = filter;
  }

  mergeCells(...cells: RangeArgs): void {
    this.buffer.mergeCells(...cells);
  }

  /**
   * Rules to apply, kept until the commit: a streamed sheet has no rules
   * to read back, so these are what it was told, in the order it was told.
   */
  addConditionalFormatting(cf: ConditionalFormattingLike): void {
    // The rules are written after the rows, so they may be said until
    // the sheet is committed — and saying one after is refused rather
    // than taken and dropped.
    this.buffer.beforeCommit('a conditional formatting rule');
    // The rule is read once, and the plan is made from that reading:
    // what the sheet says back and what it writes are then the same
    // reading, whatever the caller's getters say the second time.
    const told = toldConditionalFormatting(cf);
    const planned = planConditionalFormatting(told);
    this.formats.push(planned);
    this.told.push(deepFreeze(saidConditionalFormatting(told)));
  }

  /**
   * The rules the sheet was told to apply, in the order it was told,
   * as ExcelJS's streaming sheet lists them. ExcelJS hands back the
   * array it writes from, so `push` there adds a rule; here it is a
   * frozen reading, and `addConditionalFormatting` is the way to add
   * one (apps/docs/migration.md).
   */
  get conditionalFormatting(): readonly DeepReadonly<ConditionalFormattingLike>[] {
    return Object.freeze([...this.told]);
  }

  /** Takes back every rule it was told. ExcelJS's by-number form is not here yet. */
  removeConditionalFormatting(filter?: unknown): void {
    this.buffer.beforeCommit('a conditional formatting rule');
    if (filter !== undefined)
      throw new XcellError(
        '@xcelljs/compat does not support `removeConditionalFormatting(n)` on a streaming sheet yet; see https://xcelljs.github.io/xcelljs/migration',
      );
    this.formats.length = 0;
    this.told.length = 0;
  }

  /**
   * Puts a picture behind the cells, by the id `workbook.addImage`
   * handed out. It is written with the sheet, so it may be said at any
   * time before the sheet is committed, as ExcelJS allows (4.4.0,
   * 2026-12-04: its streaming writer takes this one and no other
   * picture).
   */
  addBackgroundImage(imageId: number | string): void {
    // The same line `addRow` draws: once the sheet is told it is done,
    // what it says changes nothing in the file.
    if (this.ending)
      throw new XcellError(`sheet "${this.name}" is already committed`);
    const id = Number(imageId);
    const { data } = this.owner.imageBytes(id);
    // Read now, not at the commit: what the bytes are is the caller's
    // to hear where the call is, as it is on a workbook held in memory.
    imageInfo(data);
    this.background = id;
  }

  /** The id of the picture behind the cells, as ExcelJS gives it. */
  getBackgroundImageId(): number | undefined {
    return this.background;
  }

  /**
   * The page breaks of the sheet's rows. They are written after the
   * rows, so `row.addPageBreak()` may be called at any time until the
   * sheet is committed, as it may in ExcelJS (4.4.0, 2026-12-05
   * measured: its streaming sheet has `rowBreaks` too, and a break put
   * on a committed row reaches the file).
   */
  get rowBreaks(): readonly RowBreak[] {
    return this.buffer.rowBreaks;
  }

  /** @internal The sheet is done: what it says now changes no file. */
  seal(): void {
    this.ending = true;
    this.buffer.streamedDone = true;
  }

  async protect(
    password?: string,
    options?: CompatProtectOptions,
  ): Promise<void> {
    this.buffer.beforeCommit('its protection');
    await this.buffer.protect(password, options);
  }

  unprotect(): void {
    this.buffer.beforeCommit('its protection');
    this.buffer.unprotect();
  }

  /**
   * The sheet's protection, as ExcelJS's streaming sheet holds it:
   * `undefined` until `protect()` (ExcelJS says `null` there, see
   * apps/docs/migration.md), and a handle on it after, so
   * `ws.sheetProtection.formatCells = true` reaches the file. It is
   * written after the rows, so it may be said until the sheet is
   * committed and is refused after.
   */
  get sheetProtection(): CompatSheetProtection | undefined {
    return this.buffer.sheetProtection;
  }

  set sheetProtection(value: CompatSheetProtection | null | undefined) {
    this.buffer.sheetProtection = value;
  }

  /**
   * The rules saying what may be typed in the sheet's cells, as
   * ExcelJS's `ws.dataValidations`. They are written after the rows, so
   * a rule may be put on a row that has already gone out — until the
   * sheet is committed.
   */
  get dataValidations(): DataValidations {
    return this.buffer.dataValidations;
  }

  /**
   * The block of cells the sheet has something in, as ExcelJS's
   * `Range`: the rows written out so far and the ones still held
   * together. Nothing is written to the file for it: a streamed sheet
   * has no `<dimension>`, here or in ExcelJS, which leaves
   * `_writeDimensions` commented out for Excel's sake. ExcelJS's
   * streaming sheet never fills this in either, so there it is always
   * the empty range (4.4.0 measured, 2026-12-08; see apps/docs/migration.md).
   */
  get dimensions(): Range {
    const held = this.buffer.dimensions.model;
    const block = widen(this.poured, held.top === 0 ? EMPTY_BLOCK : held);
    return block === EMPTY_BLOCK
      ? new Range()
      : new Range(block.top, block.left, block.bottom, block.right);
  }

  // ===== rows =============================================================

  /** The row, to read and change until it is committed. */
  getRow(index: number): Row {
    this.held(index);
    return this.buffer.getRow(index);
  }

  getCell(r: number | string, c?: number | string): Cell {
    const cell = this.buffer.getCell(r, c);
    this.held(Number(cell.row));
    return cell;
  }

  /**
   * The row, where the sheet still holds one. A row already written out
   * is not found and is no error: ExcelJS's streaming `findRow` counts
   * from the first row it still holds, so a committed one lands below
   * the start of its array (`worksheet-writer.js`, 2026-12-06).
   */
  findRow(index: number): Row | undefined {
    return this.buffer.findRow(index);
  }

  /** The cell, where the sheet still holds its row; see {@link findRow}. */
  findCell(r: number | string, c?: number | string): Cell | undefined {
    return this.buffer.findCell(r, c);
  }

  /**
   * The last row the sheet still holds. A sheet whose rows have all gone
   * out has none, as ExcelJS has it (4.4.0 measured, 2026-11-30).
   */
  get lastRow(): Row | undefined {
    const last = this.buffer.lastRow;
    return last === undefined || last.number <= this.buffer.streamedUpTo
      ? undefined
      : last;
  }

  eachRow(options: EachCellOptions | EachRow, callback?: EachRow): void {
    this.buffer.eachRow(options as EachRow, callback);
  }

  addRow(values: RowInput, style?: string): Row {
    this.owner.check();
    if (this.ending)
      throw new XcellError(`sheet "${this.name}" is already committed`);
    // The row above may have been written out already, with its format.
    // ExcelJS's streaming sheet takes no style here and ignores one.
    if (style !== undefined && style !== 'n')
      throw new XcellError(
        `@xcelljs/compat does not support the row style ${JSON.stringify(style)} on a streaming sheet; see https://xcelljs.github.io/xcelljs/migration`,
      );
    return this.buffer.addRow(values);
  }

  /** Writes out the rows this sheet holds and closes it. */
  commit(): void {
    this.owner.check();
    this.wanted = Math.max(this.wanted, this.buffer.rowCount);
    this.seal();
    this.owner.advance();
  }

  /**
   * @internal Writes out every row up to `row` and empties them. The row
   * is handed to the core **now**, so neither the rows nor a queue of them
   * grows; only the waiting for the output to take them is left for later,
   * and what the core refuses is thrown by the next call that can.
   */
  commitTo(row: number): Promise<void> {
    this.owner.check();
    this.wanted = Math.max(this.wanted, row);
    // A committed row is no longer the caller's, whether or not it has
    // been written yet: a sheet whose turn has not come still holds its
    // rows, and changing one of them now would change what goes out.
    this.buffer.streamedUpTo = Math.max(this.buffer.streamedUpTo, row);
    this.pour();
    // Awaiting it waits for the output to take what went out, which is
    // what keeps a producer that never lets go from filling memory.
    return this.last;
  }

  /**
   * @internal Writes out the rows this sheet has been told to commit, as
   * far as it is the sheet being written. Rows a sheet is given before its
   * turn stay where they are until then (apps/docs/migration.md).
   */
  pour(): void {
    if (this.closed || this.wanted <= this.written || !this.owner.mine(this))
      return;
    const writer = this.open();
    for (let at = this.written + 1; at <= this.wanted; at++) {
      const { values, cells } = this.rowValues(at);
      if (values !== undefined)
        // The row is written from here; only the waiting for the output
        // to take it is left, and a failure there is kept for the next
        // call that can throw it.
        this.last = writer
          .addRow(values, this.rowOptions(at))
          .catch((error: unknown) => this.owner.failed(error));
      // A note or a link on a cell with nothing in it has no row of its
      // own to be written with, so this goes either way.
      this.extras(writer, at);
      this.written = at;
      // What this row covers, kept before the row is let go of: the
      // block the sheet covers is the written rows and the held ones
      // together, and the written ones are nowhere else by then. The
      // columns are the ones the row was written from, so the sheet is
      // asked for them once a row and not twice.
      if (cells.length > 0)
        this.poured = widen(this.poured, {
          top: at,
          left: cells[0]!,
          bottom: at,
          right: cells[cells.length - 1]!,
        });
      this.buffer.releaseRow(at);
    }
  }

  /** @internal Whether the sheet has been told it is done. */
  get ended(): boolean {
    return this.ending;
  }

  /** @internal Whether the sheet is written out and closed. */
  get done(): boolean {
    return this.closed;
  }

  /** @internal Writes everything left and closes the sheet. */
  async finish(): Promise<void> {
    if (this.closed) return;
    this.owner.check();
    this.wanted = Math.max(this.wanted, this.buffer.rowCount);
    this.pour();
    await this.last;
    const writer = this.open();
    // What the file holds after the rows is said here, so it is what the
    // sheet says at its commit rather than at its first row.
    for (const range of this.buffer.core.merges) writer.merge(range);
    const setup = this.buffer.core.pageSetup;
    if ((setup.fitToPage ?? false) !== this.fitted)
      throw new XcellError(
        `a sheet's \`pageSetup.fitToPage\` is written before its rows, so it cannot be changed once a row of "${this.name}" is committed`,
      );
    writer.setPageSetup(setup);
    writer.setHeaderFooter(this.buffer.core.headerFooter);
    const filter = this.buffer.core.autoFilter;
    if (filter !== undefined) writer.autoFilter = filter;
    for (const { ranges, rules } of this.formats)
      writer.addConditionalFormat(ranges, rules);
    // A rule over cells is the sheet's, not the rows', and is written
    // after them, so it goes over whole rather than row by row.
    for (const entry of this.buffer.core.dataValidations) {
      const { ranges, ...rule } = entry;
      writer.addDataValidation(ranges, rule);
    }
    // The breaks are written after the rows, so what the sheet says at
    // its commit is what goes out.
    const breaks = this.buffer.core.rowPageBreaks;
    if (breaks.length > 0) writer.rowPageBreaks = breaks;
    // What the sheet says about protecting it is written after the
    // rows. The hash is worked out once, where `protect` was called:
    // what the sheet holds carries it, so it is handed over rather
    // than worked out again.
    const protection = this.buffer.core.protection;
    if (protection !== undefined) {
      const {
        hasPassword: _hasPassword,
        recordedPassword,
        ...permissions
      } = protection;
      writer.protect({
        ...permissions,
        ...(recordedPassword === undefined ? {} : { recordedPassword }),
      });
    }
    if (this.background !== undefined) {
      // One part per image, however many sheets show it: the first
      // sheet writes the bytes and the rest name what it wrote.
      const written = this.owner.partOfImage(this.background);
      if (written !== undefined) writer.setBackgroundImagePart(written);
      else {
        writer.setBackgroundImage(this.owner.imageBytes(this.background).data);
        this.owner.noteImagePart(writer.backgroundImage!, this.background);
      }
    }
    this.closed = true;
    await writer.commit();
  }

  /** @internal The core writer, with what the sheet says ahead of its rows. */
  private open(): SheetWriter {
    if (this.writer !== undefined) return this.writer;
    const writer = this.owner.core.addSheet(this.name, {
      state: this.buffer.state,
    });
    writer.views = this.buffer.core.views;
    for (const { min, max } of this.buffer.core.columnRanges())
      for (let at = min; at <= max; at++) {
        const column = this.buffer.core.column(at);
        const held = writer.column(at);
        // Only a width the column was given itself: the one it shows
        // otherwise is the sheet's, and writing it would make it custom.
        if (column.hasOwnWidth) held.width = column.width;
        if (column.hidden) held.hidden = true;
        if (column.outlineLevel !== 0) held.outlineLevel = column.outlineLevel;
        if (column.hasOwnStyle) held.style = column.style;
      }
    // The sheet's own properties go out before the rows too. Only the
    // ones the bucket was told are carried: the rest are what a new
    // sheet writes anyway.
    const bucket = this.buffer.properties;
    for (const name of bucket.assigned) carryProperty(writer, bucket, name);
    // Fitting to pages is written in `<sheetPr>`, before the rows; the
    // rest of the page setup is written after them.
    this.buffer.streamedRows = true;
    this.fitted = this.buffer.core.pageSetup.fitToPage ?? false;
    writer.setPageSetup({ fitToPage: this.fitted });
    this.writer = writer;
    return writer;
  }

  /**
   * One held row as the core takes it, or nothing where the row says
   * nothing at all. A cell the sheet holds says something even when it
   * has been emptied — an empty cell with a format is a cell.
   */
  private rowValues(row: number): {
    values: (CellSpec | undefined)[] | undefined;
    /** The columns the row holds, in order, as the sheet gave them. */
    cells: readonly number[];
  } {
    const values: (CellSpec | undefined)[] = [];
    const cells = this.buffer.core.rowCells(row);
    for (const col of cells) {
      // Every cell the sheet holds has a format record of its own, the
      // default one included, so each goes over with its own.
      const cell = this.buffer.core.cell(row, col);
      values[col - 1] = {
        value: cell.value as CellInput,
        style: cell.style,
      };
    }
    const held = this.buffer.core.row(row);
    return {
      values:
        cells.length > 0 ||
        held.hasOwnStyle ||
        held.height !== undefined ||
        held.hidden ||
        held.outlineLevel !== 0
          ? values
          : undefined,
      cells,
    };
  }

  /** What the row itself says. */
  private rowOptions(row: number): RowOptions {
    const held = this.buffer.core.row(row);
    return {
      row,
      ...(held.height === undefined ? {} : { height: held.height }),
      ...(held.hidden ? { hidden: true } : {}),
      ...(held.outlineLevel === 0 ? {} : { outlineLevel: held.outlineLevel }),
      ...(held.hasOwnStyle ? { style: held.style } : {}),
    };
  }

  /**
   * What the sheet holds for the row beside its cells' values: a note or
   * a link sits in a table of the sheet's, so a cell with nothing else in
   * it is not one of the row's cells at all and would be missed.
   */
  private extras(writer: SheetWriter, row: number): void {
    for (const note of this.buffer.core.notes) {
      if (rowOf(note.address) !== row) continue;
      writer.note(note.address, {
        // Rich text is the runs themselves there, not the text they
        // join into: giving the text would flatten the note's fonts.
        text: note.runs ?? note.text,
        author: note.author,
        visible: note.visible,
        box: note.box,
      });
    }
    for (const link of this.buffer.core.hyperlinks) {
      if (rowOf(link.ref) !== row) continue;
      const { ref, ...held } = link;
      writer.hyperlink(ref, held);
    }
  }

  /** Refuses what the core writes ahead of the rows, once a row has gone. */
  private ahead(name: string): void {
    if (this.writer !== undefined)
      throw new XcellError(
        `a sheet's \`${name}\` is written before its rows, so it cannot be set once a row of "${this.name}" is committed`,
      );
  }

  /** Refuses a row that has been committed, written out or not. */
  private held(row: number): void {
    if (row <= this.buffer.streamedUpTo)
      throw new XcellError(
        `row ${row} of "${this.name}" is not here any more: a streaming sheet keeps only the rows it has not finished with`,
      );
  }
}

/** The options ExcelJS takes on a streaming writer that compat cannot. */
function checkOptions(options: WorkbookWriterOptionsLike): void {
  const others = Object.keys(options).filter(
    (key) => !WRITER_OPTIONS.includes(key),
  );
  if (others.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${others
        .map((key) => `\`${key}\``)
        .join(
          ', ',
        )} on a streaming workbook writer yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  const zip = Object.keys(options.zip ?? {}).filter(
    (key) => !ZIP_OPTIONS.includes(key),
  );
  if (zip.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${zip
        .map((key) => `\`zip.${key}\``)
        .join(', ')} yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
}

function join(parts: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  const out = new Uint8Array(parts.reduce((all, one) => all + one.length, 0));
  let at = 0;
  for (const one of parts) {
    out.set(one, at);
    at += one.length;
  }
  return out;
}

/** The four edges of a block of cells, as `Range` holds them. */
interface Block {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** What a sheet with nothing in it covers: ExcelJS's zeros. */
const EMPTY_BLOCK: Block = Object.freeze({
  top: 0,
  left: 0,
  bottom: 0,
  right: 0,
});

/** The smallest block holding both, where each may be nothing. */
function widen(one: Block, other: Block): Block {
  if (one === EMPTY_BLOCK) return other;
  if (other === EMPTY_BLOCK) return one;
  return {
    top: Math.min(one.top, other.top),
    left: Math.min(one.left, other.left),
    bottom: Math.max(one.bottom, other.bottom),
    right: Math.max(one.right, other.right),
  };
}

/** ExcelJS members a streaming sheet does not carry. */
export const PENDING_STREAM_WORKSHEET = ['destroy', 'model', 'stream'] as const;

definePending(WorksheetWriter.prototype, PENDING_STREAM_WORKSHEET);

/** ExcelJS members a streaming workbook does not carry. */
export const PENDING_STREAM_WORKBOOK = [
  'addStyles',
  'addThemes',
  'addOfficeRels',
  'addContentTypes',
  'addApp',
  'addCore',
  'addSharedStrings',
  'addWorkbookRels',
  'addWorkbook',
] as const;

definePending(WorkbookWriter.prototype, PENDING_STREAM_WORKBOOK);

/** ExcelJS's `stream.xlsx` namespace. */
export const stream = { xlsx: { WorkbookReader, WorkbookWriter } };

/**
 * Carries one property of a buffered sheet over to the core writer. The
 * writer takes them before the first row, which is where this runs.
 */
function carryProperty(
  writer: SheetWriter,
  bucket: SheetProperties,
  name: SheetPropertyName,
): void {
  switch (name) {
    case 'tabColor':
      writer.tabColor = bucket.tabColor && toCoreColor(bucket.tabColor);
      return;
    case 'outlineLevelCol':
      writer.columnOutlineLevel = bucket.outlineLevelCol!;
      return;
    case 'outlineLevelRow':
      writer.rowOutlineLevel = bucket.outlineLevelRow!;
      return;
    case 'defaultRowHeight':
      writer.defaultRowHeight = bucket.defaultRowHeight!;
      return;
    case 'dyDescent':
      // A sheet being written has none yet, so saying `undefined`
      // asks for nothing; the core writer takes a number only.
      if (bucket.dyDescent !== undefined) writer.rowDescent = bucket.dyDescent;
      return;
    case 'defaultColWidth':
      // Emptied again before the rows went out: the core writer's sheet
      // names no width either, so there is nothing to carry.
      if (bucket.defaultColWidth !== undefined)
        writer.defaultColumnWidth = bucket.defaultColWidth;
      return;
    default:
      writer.summaryRowsBelow = bucket.outlineProperties!.summaryBelow!;
      writer.summaryColumnsRight = bucket.outlineProperties!.summaryRight!;
  }
}
