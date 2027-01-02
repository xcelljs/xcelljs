import type { Worksheet as CoreWorksheet } from '@xcelljs/core';
import type { WorkbookView } from '@xcelljs/core';
import type { WriteOptions } from '@xcelljs/core';

import type { CsvInput, CsvReadOptionsLike, CsvWriteOptionsLike } from './csv';
import type { DefinedNameRanges } from './defined-names';
import type { CompatColor } from './font';
import type { HeldImage, ImageLike, MediaModel } from './image';
import type { ReaderInput } from './input';
import type { WritableLike } from './outlet';
import type { HeaderFooterLike, PageSetupLike } from './page-setup';
import type { SheetPropertiesLike } from './sheet-properties';
import type { CompatCellValue } from './value';
import type { BookViewLike, ViewLike } from './view';
import type { CompatWorkbookModel } from './workbook-model';

import { Workbook as CoreWorkbook, XcellError } from '@xcelljs/core';

import { Cell } from './cell';
import { csvBytes, csvFields, csvOf, readOptions, writeOptions } from './csv';
import { DefinedNames } from './defined-names';
import { readPath, writePath } from './files';
import { lazy } from './frozen';
import { extensionOf, nameOfPart, planImage } from './image';
import { bytesOf } from './input';
import { Place, type Writable } from './live';
import { asBuffer } from './node-buffer';
import { Outlet } from './outlet';
import { definePending } from './pending';
import {
  CompatCalcProperties,
  CompatWorkbookProperties,
  type DateProperty,
  type TextProperty,
  initialProperties,
} from './properties';
import {
  type XlsxReadOptionsLike,
  bytesOfBase64,
  readXlsxOptions,
} from './read-options';
import { applyProperties } from './sheet-properties';
import { toCoreValue } from './value';
import {
  fromCoreBookView,
  saidBookView,
  sameCoreViews,
  toCoreBookView,
  toldBookViews,
} from './view';
import { modelOfWorkbook } from './workbook-model';
import { type ImageHolder, Worksheet } from './worksheet';

/** What ExcelJS's `workbook.xlsx` offers that compat implements. */
export interface Xlsx {
  /**
   * Reads a file over this workbook. The text of one in base64 is taken
   * with `{ base64: true }`. A file past `maxRows` or `maxCols` is refused
   * while it is read, and the workbook stays as it was.
   */
  load(
    data: Uint8Array | ArrayBuffer | string,
    options?: XlsxReadOptionsLike,
  ): Promise<Workbook>;
  /**
   * The same from a stream: a Node `Readable`, a web `ReadableStream`, or
   * anything else that hands the file over in chunks. It is read to its
   * end first, because a file's list of parts is there; a stream that
   * fails leaves the workbook as it was.
   */
  read(input: ReaderInput, options?: XlsxReadOptionsLike): Promise<Workbook>;
  /**
   * The same from a file, by its path. It needs a file system, so in a
   * browser it is refused; {@link load} works there.
   */
  readFile(filename: string, options?: XlsxReadOptionsLike): Promise<Workbook>;
  /**
   * The bytes of the workbook: a `Buffer` in Node.js, as ExcelJS gives one,
   * and the `Uint8Array` the core wrote where there is none. It is typed as
   * what both are, so that the types need none of Node's.
   *
   * ExcelJS takes `Partial<XlsxWriteOptions>` here — `useStyles`,
   * `useSharedStrings`, `zip` and the rest — none of which compat
   * implements: the core decides those for itself. What this takes
   * instead is the core's {@link WriteOptions}, because the core
   * refuses by default to write a file Excel would have to repair,
   * which ExcelJS will do quite happily, and somebody who means to
   * keep such a file needs a way to say so.
   */
  writeBuffer(options?: WriteOptions): Promise<Uint8Array<ArrayBuffer>>;
  /**
   * The same into a stream — a Node `Writable`, a server's response —
   * which is ended, as ExcelJS ends it. The promise is kept once the
   * stream says all of it went out, and broken if the stream fails or
   * closes first — so something has to be reading a `PassThrough` by then,
   * or it waits for ever. A workbook that cannot be written is refused before the
   * stream is touched, so there is still a way to answer with an error.
   */
  write(stream: WritableLike, options?: WriteOptions): Promise<void>;
  /**
   * The same into a file, in place of what is there. A workbook that
   * cannot be written leaves that file as it was. In a browser there are
   * no files to write, and it is refused; {@link writeBuffer} works there.
   */
  writeFile(filename: string, options?: WriteOptions): Promise<void>;
}

/** What ExcelJS's `workbook.csv` offers that compat implements. */
export interface Csv {
  /**
   * Reads a CSV into a sheet of this workbook and gives that sheet.
   * ExcelJS takes a Node stream; this takes the text or the bytes too
   * (apps/docs/migration.md).
   */
  read(input: CsvInput, options?: CsvReadOptionsLike): Promise<Worksheet>;
  /** The same from a file, as {@link Xlsx.readFile} reads one. */
  readFile(filename: string, options?: CsvReadOptionsLike): Promise<Worksheet>;
  /**
   * One sheet as the bytes of a CSV file: the first, or the one
   * `sheetName` or `sheetId` names, as ExcelJS writes one sheet too.
   * A `Buffer` in Node.js and a `Uint8Array` elsewhere, as for
   * {@link Xlsx.writeBuffer}.
   */
  writeBuffer(options?: CsvWriteOptionsLike): Promise<Uint8Array<ArrayBuffer>>;
  /** The same into a stream, as {@link Xlsx.write} writes to one. */
  write(stream: WritableLike, options?: CsvWriteOptionsLike): Promise<void>;
  /** The same into a file, as {@link Xlsx.writeFile} writes one. */
  writeFile(filename: string, options?: CsvWriteOptionsLike): Promise<void>;
}

/**
 * The built-in format (`mm-dd-yy`) ExcelJS gives a date whose cell has none,
 * with a time of day or without (4.4.0 measured, 2027-01-02). The core's own
 * shows the time as well.
 */
export const DATE_FORMAT = 14;

function withExcelJsDates(document: CoreWorkbook): CoreWorkbook {
  document.dateTimeFormat = DATE_FORMAT;
  return document;
}

/**
 * A workbook, with the surface ExcelJS code uses.
 *
 * `xlsx.load` fills this same instance, as it does in ExcelJS, so the
 * canonical `const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf)`
 * works unchanged. Worksheet handles are cached per core sheet, so the
 * column keys a sheet was given survive `getWorksheet` being called again,
 * and the cache is dropped when a file is loaded over it.
 */
export class Workbook {
  private document = withExcelJsDates(new CoreWorkbook());
  /**
   * @internal What this workbook holds rows for, when it is a streaming
   * writer's or reader's buffer: a cell of such a sheet names it as its
   * workbook, and it is not the file.
   */
  buffering: 'write' | 'read' | undefined;

  /**
   * Refuses what belongs to the writer or the reader, rather than
   * changing a buffer the file never sees.
   */
  private notTheFile(what: string): void {
    if (this.buffering === undefined) return;
    const whose = this.buffering === 'write' ? 'Writer' : 'Reader';
    throw new XcellError(
      `this workbook holds the rows a streaming ${this.buffering} has in hand, not the file, so ${what} belongs to the Workbook${whose}`,
    );
  }

  /** @internal Adds a sheet to a buffer, which the gate above refuses. */
  addBufferedSheet(name?: string, options?: SheetOptions): Worksheet {
    const held = this.buffering;
    this.buffering = undefined;
    try {
      return this.addWorksheet(name, options);
    } finally {
      this.buffering = held;
    }
  }
  /**
   * The theme parts the file carries, by the name the file gives them
   * (`theme1`), as their XML. A workbook nobody read a file into has
   * none, which is what ExcelJS answers there (4.4.0 measured,
   * 2026-12-08). They are read as the file is read, because `wb.model`
   * is answered there and then and a part's bytes come back in their
   * own time.
   */
  private themes: Record<string, string> | undefined;

  /**
   * What went wrong reading a theme part, kept to be thrown where the
   * theme is asked for. A file whose theme cannot be read is a file
   * the core reads and writes back untouched, so refusing to load it
   * would turn a readable file into one compat cannot open; the one
   * key that cannot be answered says so where it is read.
   */
  private themesFailed: unknown;

  /**
   * The compat handle for each sheet, by the sheet's id. The core hands out
   * a new handle object every time, so the id is what identifies a sheet;
   * keeping one handle per sheet is what makes the column keys a sheet was
   * given survive `getWorksheet` being called again.
   */
  private sheets = new Map<number, Worksheet>();

  /**
   * The pictures of the file this workbook holds, with the ids they go
   * by. A file read over this workbook gets a set of its own, and the
   * sheets read from the old one keep asking the old set: a picture's
   * id names a picture of the file the sheet came from, whatever the
   * workbook goes on to hold (`wb.model`, apps/docs/migration.md).
   */
  private images = new Pictures(this.document);

  /**
   * What a workbook nobody has told anything says about itself: ExcelJS
   * fills these in its constructor, and a file read over it replaces
   * them with what the file says (measured 4.4.0, 2026-11-30).
   */
  private held = initialProperties(new Date());

  /**
   * The windows the workbook says it opens in. ExcelJS keeps the array it
   * was given, so compat keeps it too; a new workbook names none.
   */
  private heldViews: BookViewLike[] | undefined = [];

  /**
   * What the core said when {@link heldViews} was written down. The core
   * is the file, so anything that says otherwise now came from somewhere
   * else and is what the workbook answers with.
   */
  private viewsWere: readonly WorkbookView[] = this.document.views;

  /** The core workbook behind this one, for code that wants the native API. */
  get xcelljs(): CoreWorkbook {
    return this.document;
  }

  /** The date system, as ExcelJS keeps it (`properties.date1904`). */
  readonly properties = new CompatWorkbookProperties(() => this.document);

  /**
   * The names the workbook gives formulas (`wb.definedNames`), as
   * ExcelJS holds them: a set of cells per name, worked back into ranges
   * when asked.
   */
  readonly definedNames = new DefinedNames(() => this.document);

  /** Whether Excel recalculates on open (`calcProperties.fullCalcOnLoad`). */
  readonly calcProperties = new CompatCalcProperties(() => this.document);

  /** Who wrote the workbook (`dc:creator`). */
  get creator(): string | undefined {
    return this.textProperty('creator');
  }

  set creator(value: string | undefined) {
    this.setTextProperty('creator', value);
  }

  /** Who saved it last (`cp:lastModifiedBy`). */
  get lastModifiedBy(): string | undefined {
    return this.textProperty('lastModifiedBy');
  }

  set lastModifiedBy(value: string | undefined) {
    this.setTextProperty('lastModifiedBy', value);
  }

  /** The workbook's title. */
  get title(): string | undefined {
    return this.textProperty('title');
  }

  set title(value: string | undefined) {
    this.setTextProperty('title', value);
  }

  /** What the workbook is about. */
  get subject(): string | undefined {
    return this.textProperty('subject');
  }

  set subject(value: string | undefined) {
    this.setTextProperty('subject', value);
  }

  /** The words Excel's own box keeps, space-separated. */
  get keywords(): string | undefined {
    return this.textProperty('keywords');
  }

  set keywords(value: string | undefined) {
    this.setTextProperty('keywords', value);
  }

  /** The workbook's category. */
  get category(): string | undefined {
    return this.textProperty('category');
  }

  set category(value: string | undefined) {
    this.setTextProperty('category', value);
  }

  /** Excel calls this the comments on the file. */
  get description(): string | undefined {
    return this.textProperty('description');
  }

  set description(value: string | undefined) {
    this.setTextProperty('description', value);
  }

  /** What language the file is written in (`dc:language`), like `ko-KR`. */
  get language(): string | undefined {
    return this.textProperty('language');
  }

  set language(value: string | undefined) {
    this.setTextProperty('language', value);
  }

  /**
   * How many times the file has been revised (`cp:revision`). The part
   * holds text — Excel writes a whole number there — and ExcelJS reads
   * it with `parseInt`, so this reads it the same way and gives the
   * same answer for every text measured: `abc`, blank text and
   * `Infinity` are `NaN`, an element written empty is 0, and `1.5` is 1
   * (4.4.0 measured, 2026-12-08).
   *
   * Only a safe whole number is written. ExcelJS takes `'abc'`, `1.5`,
   * `1e21` and `Infinity` and puts them all in the file, where its own
   * reading gives `NaN`, 1, 1 and `NaN` back (4.4.0 measured,
   * 2026-12-08); compat says so instead of writing what does not read
   * back as what was said. `1e21` and up are written `1e+21`, so being
   * a whole number is not enough — it has to be a safe one.
   */
  get revision(): number | undefined {
    const text = this.textProperty('revision');
    if (text === undefined) return undefined;
    // `text || '0'` is ExcelJS's own expression: an element written
    // empty says 0 there, where a missing one says nothing at all.
    return Number.parseInt(text || '0', 10);
  }

  set revision(value: number | undefined) {
    if (value !== undefined && !Number.isSafeInteger(value))
      throw new XcellError('a workbook’s revision is a whole number');
    this.setTextProperty(
      'revision',
      value === undefined ? undefined : String(value),
    );
  }

  /** Where the file stands (`cp:contentStatus`): "Draft", "Final", … */
  get contentStatus(): string | undefined {
    return this.textProperty('contentStatus');
  }

  set contentStatus(value: string | undefined) {
    this.setTextProperty('contentStatus', value);
  }

  /** The company behind the file (`docProps/app.xml`). */
  get company(): string | undefined {
    return this.textProperty('company');
  }

  set company(value: string | undefined) {
    this.setTextProperty('company', value);
  }

  /** Who is in charge of it (`docProps/app.xml`). */
  get manager(): string | undefined {
    return this.textProperty('manager');
  }

  set manager(value: string | undefined) {
    this.setTextProperty('manager', value);
  }

  /** When the workbook was made. A new one says now, as ExcelJS does. */
  get created(): Date | undefined {
    return this.dateProperty('created');
  }

  set created(value: Date | undefined) {
    this.setDateProperty('created', value);
  }

  /** When it was last changed. A new one says now, as ExcelJS does. */
  get modified(): Date | undefined {
    return this.dateProperty('modified');
  }

  set modified(value: Date | undefined) {
    this.setDateProperty('modified', value);
  }

  /** When it was last printed; nothing until something says so. */
  get lastPrinted(): Date | undefined {
    return this.dateProperty('lastPrinted');
  }

  set lastPrinted(value: Date | undefined) {
    this.setDateProperty('lastPrinted', value);
  }

  private textProperty(name: TextProperty): string | undefined {
    return this.document.properties[name] ?? this.held.text[name];
  }

  private setTextProperty(name: TextProperty, value: string | undefined): void {
    this.document.properties = { [name]: value ?? null };
    delete this.held.text[name];
  }

  private dateProperty(name: DateProperty): Date | undefined {
    return this.document.properties[name] ?? this.held.dates[name];
  }

  private setDateProperty(name: DateProperty, value: Date | undefined): void {
    this.document.properties = { [name]: value ?? null };
    delete this.held.dates[name];
  }

  /**
   * Takes a picture into the workbook and gives back the id a sheet puts
   * it on with `ws.addImage`. ExcelJS counts them from 0 and keeps each
   * one it is given, placed or not.
   */
  addImage(image: ImageLike): number {
    return this.images.add(image);
  }

  /**
   * @internal The pictures this workbook holds now, as a reading to be
   * taken later: `wb.model` keeps it so that the model and the sheet
   * models in it go on naming the pictures of one file.
   */
  picturesOf(): () => readonly MediaModel[] {
    const images = this.images;
    return () => images.media;
  }

  /**
   * @internal What this workbook holds of the file's themes right now,
   * for `wb.model` to keep: the parts it read, or what went wrong
   * reading them, to be thrown where the theme is asked for.
   */
  themesHeld(): {
    themes: Record<string, string> | undefined;
    failed: unknown;
  } {
    return { themes: this.themes, failed: this.themesFailed };
  }

  /**
   * @internal The names of the file this workbook holds now, as a
   * reading to be taken later: `wb.model` keeps it so that reading
   * another file over this workbook does not change what the model
   * says.
   */
  definedNamesOf(): () => DefinedNameRanges[] {
    const document = this.document;
    return () => new DefinedNames(() => document).model;
  }

  /**
   * Everything the workbook holds, as ExcelJS reads it (`wb.model`): a
   * fresh object whose parts are what the workbook's own properties
   * answer. The sheets are read where they are read.
   */
  get model(): CompatWorkbookModel {
    return modelOfWorkbook(this);
  }

  set model(_value: CompatWorkbookModel) {
    throw new XcellError(
      '@xcelljs/compat cannot take a whole workbook’s model; see https://xcelljs.github.io/xcelljs/migration',
    );
  }

  /**
   * The pictures this workbook holds, in the order their ids run
   * (`wb.media`). A picture read from a file says what the file calls
   * it and where in the list it sits; one handed to `addImage` says
   * only what it was given, which is the two shapes ExcelJS has
   * (4.4.0 measured, 2026-12-08).
   */
  get media(): readonly MediaModel[] {
    return this.images.media;
  }

  set media(_value: readonly MediaModel[]) {
    throw new XcellError(
      '@xcelljs/compat cannot take a whole media list; add pictures with `workbook.addImage`. See https://xcelljs.github.io/xcelljs/migration',
    );
  }

  /**
   * A picture of this workbook, by its id: the bytes and what the file
   * calls them, as ExcelJS gives them back.
   */
  getImage(id: number): MediaModel & { readonly buffer: Uint8Array } {
    // Says no to an id nobody handed out, and to a picture whose bytes
    // this file does not carry.
    this.imageBytes(id);
    return this.images.at(id) as MediaModel & {
      readonly buffer: Uint8Array;
    };
  }

  /** @internal The bytes behind an id this workbook handed out. */
  imageBytes(id: number): { data: Uint8Array; extension: string } {
    return this.images.bytes(id);
  }

  readonly xlsx: Xlsx = {
    load: async (
      data: Uint8Array | ArrayBuffer | string,
      options?: XlsxReadOptionsLike,
    ): Promise<Workbook> => {
      if (typeof data !== 'string') return this.xlsx.read(data, options);
      if (!options?.base64)
        throw new XcellError(
          'a file is read from its bytes, and this is text; for base64 text say so with `{ base64: true }`, and for a path use `xlsx.readFile`',
        );
      const { base64: _read, ...rest } = options;
      return this.xlsx.read(await bytesOfBase64(data), rest);
    },
    read: async (
      input: ReaderInput,
      options?: XlsxReadOptionsLike,
    ): Promise<Workbook> => {
      this.notTheFile('reading a file');
      const reading = readXlsxOptions(options);
      // Read it all before anything here changes: a file whose pictures
      // cannot be read leaves the workbook as it was, rather than half
      // one book and half the other.
      const bytes = await (reading.base64
        ? bytesOfBase64(input)
        : bytesOf(input));
      const document = await CoreWorkbook.read(bytes, reading.core).catch(
        (error: unknown) => {
          throw reading.failure(error);
        },
      );
      // Before anything here changes, as the pictures are: a file read
      // this far is the one the workbook ends up holding.
      const themes = await readThemes(document);
      const images = await readPictures(document);
      this.images = images;
      this.themes = themes.themes;
      this.themesFailed = themes.failed;
      this.document = withExcelJsDates(document);
      this.sheets = new Map();
      this.orders = new Map(document.sheets.map(({ id }, at) => [id, at]));
      // What the file says is all it says: ExcelJS reads these over its
      // own constructor's values, so a file with no properties part has
      // no creator and no dates (measured 4.4.0, 2026-11-30).
      this.held = { text: {}, dates: {} };
      // A file naming no window says nothing about them, and that is what
      // ExcelJS answers there (measured 4.4.0, 2026-12-01).
      const windows = this.document.views;
      this.heldViews =
        windows.length === 0 ? undefined : windows.map(fromCoreBookView);
      this.viewsWere = windows;
      return this;
    },
    writeBuffer: async (
      options?: WriteOptions,
    ): Promise<Uint8Array<ArrayBuffer>> => {
      this.notTheFile('writing the file');
      return asBuffer(await this.document.write(options));
    },
    write: async (
      stream: WritableLike,
      options?: WriteOptions,
    ): Promise<void> => {
      // Listening before the bytes are made: a stream may fail meanwhile.
      const out = new Outlet(stream);
      await out.all(this.xlsx.writeBuffer(options));
    },
    readFile: async (
      filename: string,
      options?: XlsxReadOptionsLike,
    ): Promise<Workbook> =>
      this.xlsx.read(
        await readPath(
          filename,
          '`xlsx.readFile`',
          'give the bytes to `xlsx.load`',
        ),
        options,
      ),
    writeFile: (filename: string, options?: WriteOptions): Promise<void> =>
      writePath(
        filename,
        () => this.xlsx.writeBuffer(options),
        '`xlsx.writeFile`',
        'take the bytes from `xlsx.writeBuffer`',
      ),
  };

  readonly csv: Csv = {
    read: async (
      input: CsvInput,
      options?: CsvReadOptionsLike,
    ): Promise<Worksheet> => {
      this.notTheFile('reading a file');
      const { sheetName, map, date, parser } = readOptions(options);
      const held = await csvBytes(input);
      if (map) {
        const rows = csvFields(held, parser).map((row) => row.map(map));
        // On a sheet of its own first: a value no cell takes must leave
        // the workbook as it was, as a CSV the core turns down does.
        fill(new Workbook().addWorksheet(), rows);
        const sheet = this.addWorksheet(sheetName);
        fill(sheet, rows);
        return sheet;
      }
      // Read first: a CSV the core turns down must leave the workbook as
      // it was, with no sheet added for it.
      const read = CoreWorkbook.readCsv(held, parser);
      // ExcelJS adds the sheet by the same rule as `addWorksheet`, so an
      // unnamed one is `sheet<next id>` — `sheet2` in a workbook that
      // already holds a sheet (measured 4.4.0, 2026-11-27).
      const sheet = this.addWorksheet(sheetName);
      const core = sheet.core;
      // ExcelJS reads the CSV into the workbook it was called on, and
      // the core reads one of its own, so the rows are carried over.
      for (const { row, col, value } of read.sheets[0]!.cells()) {
        const at = value.kind === 'string' ? date?.(value.value) : undefined;
        core.cell(row, col).value = at ? toCoreValue(at) : value;
      }
      return sheet;
    },
    writeBuffer: async (
      options?: CsvWriteOptionsLike,
    ): Promise<Uint8Array<ArrayBuffer>> => {
      this.notTheFile('writing the file');
      const writing = writeOptions(options);
      const { sheetName, sheetId } = writing;
      const sheet =
        sheetName !== undefined
          ? this.document.sheet(sheetName)
          : sheetId !== undefined
            ? this.document.sheets.find((s) => s.id === sheetId)
            : this.document.sheets[0];
      // ExcelJS writes nothing at all for a workbook with no sheets
      // (measured 4.4.0, 2026-11-27).
      if (!sheet) return asBuffer(new Uint8Array());
      // Not `sheet.toCsv()`: the rows ExcelJS writes are not the ones the
      // sheet stores — see `csvRows`.
      const held = this.wrap(sheet);
      return asBuffer(
        csvOf(
          sheet,
          writing,
          // Not `getCell`, which counts the row as reached.
          (row, col) => new Cell(sheet.cell(row, col), held).value,
        ),
      );
    },
    write: async (
      stream: WritableLike,
      options?: CsvWriteOptionsLike,
    ): Promise<void> => {
      const out = new Outlet(stream);
      await out.all(this.csv.writeBuffer(options));
    },
    readFile: async (
      filename: string,
      options?: CsvReadOptionsLike,
    ): Promise<Worksheet> =>
      this.csv.read(
        await readPath(
          filename,
          '`csv.readFile`',
          'give the text or the bytes to `csv.read`',
        ),
        options,
      ),
    writeFile: (
      filename: string,
      options?: CsvWriteOptionsLike,
    ): Promise<void> =>
      writePath(
        filename,
        () => this.csv.writeBuffer(options),
        '`csv.writeFile`',
        'take the bytes from `csv.writeBuffer`',
      ),
  };

  /**
   * @internal What a sheet asks about pictures: the workbook for
   * everything that is the workbook's, and the pictures the sheet was
   * read with for the ids. A sheet of a file read over by another goes
   * on answering about its own file's pictures.
   */
  private holder(images: Pictures): ImageHolder {
    return {
      book: this,
      removeSheet: (sheet) => this.removeSheet(sheet),
      orderNo: (sheet) => this.orderNo(sheet),
      setOrderNo: (sheet, to) => this.setOrderNo(sheet, to),
      imageBytes: (id) => images.bytes(id),
      noteImagePart: (part, id) => images.noteImagePart(part, id),
      imagePart: (part) => images.imagePart(part),
      partOfImage: (id) => images.partOfImage(id),
      scratch: () => new Workbook(),
    };
  }

  /** What each sheet is ordered by, by its id (`ws.orderNo`). */
  private orders = new Map<number, number>();

  private orderNo(sheet: CoreWorksheet): number {
    let held = this.orders.get(sheet.id);
    if (held === undefined) {
      held = Math.max(0, ...this.orders.values()) + 1;
      this.orders.set(sheet.id, held);
    }
    return held;
  }

  /**
   * Puts a sheet where its new number has it among the others. A sheet
   * that says its tab is picked keeps the window on it, as in Excel;
   * otherwise `wb.views` names a place and not a sheet, as in ExcelJS.
   */
  private setOrderNo(sheet: CoreWorksheet, to: number): void {
    if (typeof to !== 'number' || Number.isNaN(to))
      throw new XcellError(
        `a sheet's \`orderNo\` must be a number, not ${String(to)}`,
      );
    const order = (held: CoreWorksheet) =>
      held === sheet ? to : this.orderNo(held);
    // Ids are given in the order the sheets were added.
    const wanted = [...this.document.sheets]
      .sort((a, b) => a.id - b.id)
      .sort((a, b) => order(a) - order(b));
    const { views } = this.document;
    for (const [at, held] of wanted.entries())
      if (this.document.sheets[at] !== held)
        this.document.moveSheet(held.name, at);
    this.orders.set(sheet.id, to);
    if (
      views.length > 0 &&
      !wanted.some((held) => held.views.some((view) => view.selected))
    )
      this.document.views = views;
  }

  private wrap(core: CoreWorksheet): Worksheet {
    let sheet = this.sheets.get(core.id);
    if (!sheet) {
      sheet = new Worksheet(core, this.document, this.holder(this.images));
      this.sheets.set(core.id, sheet);
    }
    return sheet;
  }

  /**
   * The windows Excel opens the workbook in (`wb.views`). A new workbook
   * names none, as ExcelJS's does; a file read over it says what the file
   * says, and nothing at all (`undefined`) where the file names no window
   * — which is what ExcelJS answers there too (measured 4.4.0, 2026-12-01).
   *
   * Changing the array, or a window in it, changes the workbook.
   */
  get views(): Writable<BookViewLike>[] | undefined {
    // What the core says wins, as it does for the properties: the array
    // handed over is only given back while the core still says what it
    // said then, so a window changed through `wb.xcelljs` is not hidden
    // behind a stale copy.
    const core = this.document.views;
    const held = sameCoreViews(core, this.viewsWere)
      ? this.heldViews
      : core.length === 0
        ? undefined
        : core.map(fromCoreBookView);
    return held && this.windows.give(() => held);
  }

  private readonly windows = new Place<Writable<BookViewLike>[]>({
    mark: () => JSON.stringify(this.document.views),
    write: (changed) => this.putViews(changed),
    name: () => 'the views of the workbook',
  });

  set views(views: readonly BookViewLike[]) {
    this.putViews(views);
    this.windows.assigned(views);
  }

  private putViews(views: readonly BookViewLike[]): void {
    const held = this.document.views;
    // Read it all before anything changes, every window only once: a
    // window the core turns down leaves the workbook opening as it did,
    // and one that says something new each time it is asked cannot make
    // the reading and the file disagree.
    const told = toldBookViews(views);
    const wanted = told.map((view, at) => toCoreBookView(view, at, held[at]));
    const said = told.map(saidBookView);
    this.document.views = wanted;
    this.heldViews = said;
    this.viewsWere = this.document.views;
  }

  /** The sheets in tab order. */
  get worksheets(): Worksheet[] {
    return this.document.sheets.map((core) => this.wrap(core));
  }

  /**
   * Adds a sheet. An unnamed one is `sheet<next id>`, as in ExcelJS — the
   * count of sheets would clash in a file whose ids have gaps.
   */
  addWorksheet(name?: string, options?: SheetOptions): Worksheet {
    this.notTheFile('adding a sheet');
    const { pageSetup, headerFooter, views, properties, state, ...rest } =
      sheetOptions(options);
    const others = Object.keys(rest);
    if (others.length > 0)
      throw new XcellError(
        `@xcelljs/compat does not support ${others.map((key) => `\`${key}\``).join(', ')} in addWorksheet options yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
    const next = Math.max(0, ...this.document.sheets.map((s) => s.id)) + 1;
    const sheet = this.wrap(this.document.addSheet(name ?? `sheet${next}`));
    this.orderNo(sheet.core);
    sheet.unsaidViews = JSON.stringify(sheet.core.views);
    // Both or neither: a page setup the core turns down leaves the new
    // sheet printing as a new sheet does. The sheet itself stays, since
    // the core cannot remove one yet — ExcelJS keeps it too.
    try {
      if (pageSetup !== undefined) sheet.pageSetup = fitted(pageSetup);
      if (headerFooter !== undefined) sheet.headerFooter = headerFooter;
      if (views !== undefined) sheet.views = views;
      if (properties !== undefined)
        applyProperties(sheet.properties, properties);
      if (state !== undefined) sheet.state = state;
    } catch (error) {
      sheet.pageSetup = undefined;
      sheet.headerFooter = undefined;
      throw error;
    }
    return sheet;
  }

  /** A sheet by name, or by the id the file records — not by position. */
  getWorksheet(indexOrName?: number | string): Worksheet | undefined {
    if (indexOrName === undefined) return this.worksheets[0];
    if (typeof indexOrName === 'string') {
      const core = this.document.sheet(indexOrName);
      return core && this.wrap(core);
    }
    // By the id the sheet itself says, which is the file's id for a
    // sheet holding the rows of a streaming read.
    return this.worksheets.find((sheet) => sheet.id === indexOrName);
  }

  eachSheet(callback: (worksheet: Worksheet, id: number) => void): void {
    for (const sheet of this.worksheets) callback(sheet, sheet.id);
  }

  /**
   * Takes a sheet out, by its id or its name, as ExcelJS does; one that
   * is not there is nothing to take out. Unlike ExcelJS, a sheet that
   * something still points at — a formula, a defined name, a rule, a
   * link, a chart — is refused rather than left dangling, and the last
   * sheet of a workbook cannot go (apps/docs/migration.md).
   */
  removeWorksheet(indexOrName?: number | string): void {
    this.notTheFile('taking a sheet out');
    const sheet = this.getWorksheet(indexOrName);
    if (sheet) this.removeSheet(sheet);
  }

  /**
   * Takes a sheet out by **which sheet it is**, not by the id it
   * carries. ExcelJS reads the id off whatever it is handed and takes
   * out the sheet that has it, so another workbook's sheet — or a bare
   * `{ id: 1 }` — takes this workbook's first sheet out instead (4.4.0
   * measured, 2026-12-11). A sheet this workbook has not got is
   * nothing to take out, as it is for {@link removeWorksheet}; anything
   * that is not a sheet at all is refused by name.
   */
  removeWorksheetEx(worksheet: Worksheet): void {
    if (!(worksheet instanceof Worksheet))
      throw new XcellError(
        'removeWorksheetEx takes the worksheet itself, not its id',
      );
    this.removeSheet(worksheet);
  }

  /**
   * The id the next sheet added here gets. ExcelJS keeps its sheets in
   * an array indexed by id and answers with the **first gap**, so a
   * workbook whose second sheet was taken out says `2` and gives the
   * next sheet that id; xcelljs counts on past the highest id the
   * workbook has, and this says what it will really do (4.4.0 measured,
   * 2026-12-11: the gap, and the new sheet takes it).
   */
  get nextId(): number {
    // Asked of the core, which hands the id out: a chart sheet holds one
    // too, and this workbook's `worksheets` do not name it.
    return this.document.nextSheetId;
  }

  /**
   * @internal What `ws.destroy()` and {@link removeWorksheet} both do.
   * The sheet is found by **which sheet it is**, not by its id: a
   * sheet added after one was taken out may be given the same id.
   */
  removeSheet(sheet: { readonly core: CoreWorksheet }): void {
    const held = this.document.sheets.find((s) => s === sheet.core);
    if (!held) return;
    this.document.removeSheet(held.name);
    this.sheets.delete(held.id);
    this.orders.delete(held.id);
  }
}

/** ExcelJS members of a workbook that compat does not carry yet. */
/**
 * A new sheet asked to print on so many pages wide or high is fitted to
 * them, unless it was given a scale: ExcelJS works `fitToPage` out that
 * way in its own constructor (`lib/doc/worksheet.js`), and nowhere else.
 */
function fitted(pageSetup: PageSetupLike): PageSetupLike {
  if (pageSetup.fitToPage !== undefined) return pageSetup;
  const fits = Boolean(
    (pageSetup.fitToWidth || pageSetup.fitToHeight) && !pageSetup.scale,
  );
  return fits ? { ...pageSetup, fitToPage: true } : pageSetup;
}

/** The `addWorksheet` options compat carries. */
/**
 * The options as they are, or what ExcelJS's first versions took in their
 * place: the colour of the tab, as an object or as its `argb`. ExcelJS still
 * takes it, and says it is deprecated (4.4.0 `lib/doc/workbook.js`).
 */
function sheetOptions(options: SheetOptions | undefined): SheetOptions {
  const given: unknown = options;
  if (typeof given === 'string' && given !== '')
    return { properties: { tabColor: { argb: given } } };
  const colour = (given || {}) as CompatColor;
  return colour.argb || colour.theme || colour.indexed
    ? { properties: { tabColor: colour } }
    : ((given || {}) as SheetOptions);
}

export interface SheetOptions {
  pageSetup?: PageSetupLike;
  headerFooter?: HeaderFooterLike;
  views?: ViewLike[];
  properties?: SheetPropertiesLike;
  state?: 'visible' | 'hidden' | 'veryHidden';
}

/**
 * The theme parts of a file, by the name it gives them, as their XML —
 * what ExcelJS keeps in `_themes` and hands over in `wb.model.themes`.
 * A file carrying none says nothing.
 */
/**
 * A part's XML as text. A package writes XML as UTF-8, but a file may
 * carry it as UTF-16 with a byte-order mark, and reading those bytes as
 * UTF-8 gives a word with a NUL between every letter. The mark says
 * which, as XML itself says it does (ECMA-376 Part 2 §9; XML 1.0 §4.3.3)
 * — ExcelJS reads every theme as UTF-8 and so gives the NULs back
 * (4.4.0 measured, 2026-12-08).
 */
function decodeXml(bytes: Uint8Array): string {
  const [a, b] = bytes;
  const encoding =
    a === 0xff && b === 0xfe
      ? 'utf-16le'
      : a === 0xfe && b === 0xff
        ? 'utf-16be'
        : 'utf-8';
  // The mark itself is not part of the text, and a UTF-8 decoder drops
  // its own; `ignoreBOM` is left off so that each drops the one it reads.
  return new TextDecoder(encoding).decode(bytes);
}

async function readThemes(
  document: CoreWorkbook,
): Promise<{ themes?: Record<string, string>; failed?: unknown }> {
  // The names ExcelJS reads: letters and digits, `.xml`, and nothing
  // else under `xl/theme` — a file holding `theme_2.xml` beside
  // `theme1.xml` gave it `theme1` alone (4.4.0 measured, 2026-12-08).
  const parts = document.partNames.filter((name) =>
    /^\/xl\/theme\/[a-zA-Z0-9]+\.xml$/.test(name),
  );
  if (parts.length === 0) return {};
  const themes: Record<string, string> = {};
  try {
    // Every name here is one the package holds, so the bytes are there.
    for (const part of parts)
      themes[nameOfPart(part)] = decodeXml((await document.partData(part))!);
  } catch (failed) {
    return { failed };
  }
  return { themes: Object.freeze(themes) };
}

/**
 * The media parts ExcelJS's reader counts: letters and digits, then a
 * dot and three or four more (`lib/xlsx/xlsx.js`). It walks past every
 * other name in `xl/media`, picture or not (4.4.0 measured, 2026-12-08).
 */
const EXCELJS_MEDIA = /\/xl\/media\/[a-zA-Z0-9]+\.[a-zA-Z0-9]{3,4}$/;

/**
 * One entry of `wb.media`. A picture read from a file carries the name
 * the file gave it and its place in the list; one given to `addImage`
 * carries what it was given and nothing more, in the order ExcelJS's
 * own `Object.assign({}, image, { type })` leaves the keys.
 */
/**
 * The pictures of one reading of a workbook: what `addImage` was given
 * and what the file carried, with the ids they go by. A workbook holds
 * one of these per file it reads, and the sheets of that file keep
 * asking the one they were read with — so a picture's id goes on
 * naming the same picture after another file is read over the workbook
 * (ExcelJS builds its whole model there and then, which comes to the
 * same thing — 4.4.0 measured, 2026-12-08).
 */
class Pictures {
  constructor(
    /** The file these pictures are of, which still holds their parts. */
    private readonly document: CoreWorkbook,
    /** The media parts, in the file's own order. */
    private readonly parts: string[] = [],
    /** The pictures, by the id `addImage` handed out. */
    private readonly held: HeldImage[] = [],
  ) {}

  /**
   * The id a part's bytes were added under, for the pictures placed
   * here. A file read back has none of this, and the parts are counted
   * in the order a reader meets them, as ExcelJS counts them.
   */
  private readonly placed = new Map<string, number>();

  /** Takes a picture in and gives back its id, counting from 0. */
  add(image: ImageLike): number {
    this.held.push(planImage(image));
    return this.held.length - 1;
  }

  /** The pictures in the order their ids run, as `wb.media` says them. */
  get media(): readonly MediaModel[] {
    return Object.freeze(this.held.map((held, id) => mediaOf(held, id)));
  }

  /** One picture, by its id — without building the whole list for it. */
  at(id: number): MediaModel {
    return mediaOf(this.held[id]!, id);
  }

  /** The bytes behind an id this handed out. */
  bytes(id: number): { data: Uint8Array; extension: string } {
    const held = Number.isInteger(id) ? this.held[id] : undefined;
    if (!held)
      throw new XcellError(
        `this workbook has no image ${JSON.stringify(id)}; ` +
          'ids come from `workbook.addImage`',
      );
    if (!held.data)
      throw new XcellError(
        `the bytes of image ${JSON.stringify(id)} are not in this file: the part holding them is missing`,
      );
    return { data: held.data, extension: held.extension };
  }

  /**
   * The id of a picture's media part, counting from 0 in part order.
   * ExcelJS numbers the pictures of a file it reads by the order its
   * media parts come in (`image1.png` is 0), and the same part shows
   * the same id on every sheet.
   */
  imagePart(part: string | undefined): number {
    if (part === undefined)
      throw new XcellError(
        'this picture is only linked to a file outside the workbook, so it has no image id; see https://xcelljs.github.io/xcelljs/migration',
      );
    // Without case, the way a package matches its own part names: a
    // drawing may spell the picture it shows `Image1.png`.
    const key = part.toLowerCase();
    for (const [name, placed] of this.placed)
      if (name.toLowerCase() === key) return placed;
    const at = this.parts.findIndex((name) => name.toLowerCase() === key);
    if (at !== -1) return at;
    // A picture put on a sheet through the core itself: this workbook was
    // never given those bytes, so it has no id to hand out — and handing
    // out a number would name somebody else's picture.
    throw new XcellError(
      `the picture in ${part} was not added through this workbook, so it has no image id; add it with \`workbook.addImage\` or read it with \`ws.core.imageData\`. See https://xcelljs.github.io/xcelljs/migration`,
    );
  }

  /** Says which id the bytes in a part were added under. */
  noteImagePart(part: string, id: number): void {
    this.placed.set(part, id);
  }

  /**
   * The part an id's bytes are already in, if they are in one: ExcelJS
   * holds a workbook's images once, so a picture and a sheet's
   * background given the same id read the same part.
   */
  partOfImage(id: number): string | undefined {
    for (const [part, placed] of this.placed)
      if (placed === id) {
        // A part the workbook has let go of since — a background that
        // was replaced, say — is no part to show: the bytes go out
        // again under a name of their own.
        if (this.document.holdsPart(part)) return part;
        this.placed.delete(part);
        return undefined;
      }
    const part = this.parts[id];
    return part !== undefined && this.document.holdsPart(part)
      ? part
      : undefined;
  }
}

/**
 * The pictures of the file that was loaded, numbered as ExcelJS
 * numbers them: by the media parts, in the order a reader meets them.
 * `addImage` then counts on from there, as it does there (measured
 * 4.4.0, 2026-11-27). Every media part counts, shown on a sheet or
 * not — ExcelJS takes them straight out of the package as it reads
 * (`xl/media/…`), and so does this (4.4.0 measured, 2026-12-08).
 */
async function readPictures(document: CoreWorkbook): Promise<Pictures> {
  const media = document.partNames.filter((name) =>
    name.toLowerCase().startsWith('/xl/media/'),
  );
  // The ones ExcelJS counts, first and in the package's own order: its
  // reader takes `xl/media/<letters and digits>.<3–4 of them>` and
  // walks past every other name there (4.4.0 measured, 2026-12-08).
  // The rest follow, so their bytes can still be asked for.
  const parts = [
    ...media.filter((name) => EXCELJS_MEDIA.test(name)),
    ...media.filter((name) => !EXCELJS_MEDIA.test(name)),
  ];
  const pictures: HeldImage[] = [];
  // Part names are matched the way a package matches them, which is
  // without case: a drawing may spell its own picture `Image1.png`.
  // Every name kept here is the package's own spelling, so nothing
  // downstream has to ask about a name the package does not use.
  const spelling = new Map(
    document.partNames.map((name) => [name.toLowerCase(), name]),
  );
  const seen = new Set(parts.map((part) => part.toLowerCase()));
  for (const part of parts)
    pictures.push({
      data: await document.partData(part),
      extension: extensionOf(part),
      part,
    });
  // A picture the sheets name that is not in `xl/media`: the file
  // says it is there, so it is counted after those and read like
  // them. One the package does not hold at all keeps its place with
  // no bytes to give.
  const other: string[] = [];
  for (const sheet of document.sheets) {
    for (const image of sheet.images) other.push(image.part ?? '');
    other.push(sheet.backgroundImage ?? '');
  }
  for (const named of other) {
    if (named === '' || seen.has(named.toLowerCase())) continue;
    seen.add(named.toLowerCase());
    const part = spelling.get(named.toLowerCase()) ?? named;
    parts.push(part);
    pictures.push({
      data: await document.partData(part),
      extension: extensionOf(part),
      part,
    });
  }
  return new Pictures(document, parts, pictures);
}

function mediaOf(held: HeldImage, id: number): MediaModel {
  const data = held.data;
  // The bytes are a copy — the list is there to read, and writing over
  // what it gave would reach the picture this workbook is holding — and
  // the copy is made where it is asked for, so that reading the list of
  // a workbook full of pictures does not copy every one of them.
  let copy: Uint8Array | undefined;
  const entry: Record<string, unknown> = {};
  const bytes = (): void => {
    if (data === undefined) return;
    lazy(entry, 'buffer', () => (copy ??= asBuffer(new Uint8Array(data))));
  };
  if (held.part === undefined) {
    bytes();
    Object.assign(entry, { extension: held.extension, type: 'image' });
  } else {
    Object.assign(entry, {
      type: 'image',
      name: nameOfPart(held.part),
      extension: held.extension,
    });
    bytes();
    entry.index = id;
  }
  return Object.freeze(entry) as unknown as MediaModel;
}

export const PENDING_WORKBOOK = [
  // ExcelJS's `clearThemes` does not take the file's theme out: it
  // throws away what the file said and writes its own in its place
  // (4.4.0 measured, 2026-12-11 — a 6,994-byte theme came back as its
  // 7,961-byte one). xcelljs has no theme of its own to put there, and
  // losing the file's is what P2 is for.
  'clearThemes',
] as const;

definePending(Workbook.prototype, PENDING_WORKBOOK);

/** Puts what a CSV's `map` gave into the cells, row by row. */
function fill(
  sheet: Worksheet,
  rows: readonly (readonly CompatCellValue[])[],
): void {
  for (const [r, row] of rows.entries())
    for (const [c, value] of row.entries())
      if (value !== null && value !== undefined)
        sheet.getCell(r + 1, c + 1).value = value;
}
