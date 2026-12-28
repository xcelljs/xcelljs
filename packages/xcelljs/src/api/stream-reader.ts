import type { Hyperlink } from '../codec/hyperlinks';
import type { Freeze } from '../codec/sheet-views';
import type { SheetView } from '../codec/sheet-views';
import type { WorkbookParts } from '../codec/spreadsheet';
import type { BuiltInName, SheetEntry } from '../codec/workbook';
import type { CellRecord, RowRecord } from '../codec/worksheet';
import type { DateSystem } from '../model/date';
import type { CellStyle } from '../model/style';
import type { CellValue } from '../model/value';
import type { XmlAttribute } from '../xml';
import type { ZipInput } from '../zip';
import type { ConditionalFormatEntry } from './conditional-format';
import type { ImageEntry } from './image';
import type { NoteEntry } from './note';
import type { HeaderFooter, PageSetup } from './page-setup';
import type { SheetProtection } from './protection';
import type { TableEntry } from './table';
import type { DataValidationEntry } from './validation';
import type { ReadOptions } from './workbook';

import { getAttribute, isTrue } from '../codec/attributes';
import { readAttributes } from '../codec/print';
import { readAutoFilter } from '../codec/sheet-settings';
import { frozenOf, readSheetViews } from '../codec/sheet-views';
import { skimSheet } from '../codec/skim';
import {
  openWorkbookParts,
  readDrawingSources,
  readNoteSources,
  readTableSources,
} from '../codec/spreadsheet';
import { SheetDecoder, WorksheetPart } from '../codec/worksheet';
import { formatAddress } from '../model/address';
import { EMPTY, frozenValue, valueToText } from '../model/value';
import { OpcPackage } from '../opc';
import { Utf8Decoder } from '../util/bytes';
import { readConditionalFormats } from './conditional-format';
import { readImages } from './image';
import { readNotes } from './note';
import { readHeaderFooter, readPageSetup } from './page-setup';
import { readProtection } from './protection';
import { readTables } from './table';
import { readHyperlinks, readValidations, readableRanges } from './validation';

/** A text stream's chunks; cancels the stream when the reader stops early. */
async function* chunksOf(
  stream: ReadableStream<string>,
): AsyncGenerator<string> {
  const reader = stream.getReader();
  let finished = false;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      yield value;
    }
    finished = true;
  } finally {
    if (!finished) await reader.cancel();
  }
}

/**
 * Reads a workbook one row at a time. Only the styles
 * and the shared string table are held in memory; a sheet's rows are decoded
 * as its data is inflated and are not kept, so memory does not grow with the
 * number of rows. Values and styles are the same as {@link Workbook.read}
 * gives, because both use the same decoder.
 */
/**
 * What a sheet holds besides its rows: elements that come after the rows in
 * the file (merges, hyperlinks, validations, protection, print settings) and
 * the sheet settings before them.
 */
export interface SheetInfo {
  /** The used range the file records (`<dimension>`), if any. */
  readonly dimension: string | undefined;
  readonly merges: readonly string[];
  /** Links with the cell or range they are on. */
  readonly hyperlinks: readonly (Hyperlink & { readonly ref: string })[];
  readonly dataValidations: readonly DataValidationEntry[];
  readonly conditionalFormats: readonly ConditionalFormatEntry[];
  /** The tables of the sheet, read from the parts it relates to. */
  readonly tables: readonly TableEntry[];
  /** The notes of the sheet, read from the parts it relates to. */
  readonly notes: readonly NoteEntry[];
  /**
   * The pictures of the sheet, in drawing order, read from the drawing
   * part it relates to; the image bytes are not read (the whole-sheet
   * reader's `imageData` gives those).
   */
  readonly images: readonly ImageEntry[];
  readonly frozen: Freeze | undefined;
  /** Every view of the sheet (see {@link Worksheet.views}). */
  readonly views: SheetView[];
  readonly autoFilter: string | undefined;
  readonly protection: SheetProtection | undefined;
  readonly pageSetup: PageSetup;
  readonly headerFooter: HeaderFooter;
}

export class WorkbookReader {
  private readonly styleCache = new Map<number, CellStyle>();
  private readonly infoCache = new Map<string, Promise<SheetInfo>>();

  private constructor(
    private readonly pkg: OpcPackage,
    private readonly parts: WorkbookParts,
  ) {}

  /**
   * Opens a workbook from bytes, a Blob/File or a `ReadableStream` (the sheets
   * are not read yet). A Blob or file is read in place; a stream is read to its
   * end first and held compressed in memory, because producers write the sheets
   * before the parts needed to decode them.
   */
  static async open(
    input: ZipInput,
    options: ReadOptions = {},
  ): Promise<WorkbookReader> {
    const pkg = await OpcPackage.open(
      input,
      options.limits ? { limits: options.limits } : {},
    );
    return new WorkbookReader(
      pkg,
      await openWorkbookParts(pkg, { readOnly: true }),
    );
  }

  /** Worksheets in tab order (chartsheets and dialog sheets have no rows and are not listed). */
  get sheets(): SheetReader[] {
    return this.parts.sheets
      .filter((s) => s.isWorksheet)
      .map((s) => new SheetReader(this, s.entry, s.partName));
  }

  sheet(name: string): SheetReader | undefined {
    const key = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === key);
  }

  get dateSystem(): DateSystem {
    return this.parts.workbook.dateSystem;
  }

  /** @internal Resolves a cell format, once per index. */
  style(index: number): CellStyle {
    let style = this.styleCache.get(index);
    if (!style) {
      style = this.parts.styles.resolve(index);
      this.styleCache.set(index, style);
    }
    return style;
  }

  /** @internal A sheet's {@link SheetInfo}, read once. */
  info(entry: SheetEntry, partName: string): Promise<SheetInfo> {
    let info = this.infoCache.get(partName);
    if (!info) {
      info = this.readInfo(entry, partName);
      this.infoCache.set(partName, info);
      // A failed read may be tried again.
      info.catch(() => this.infoCache.delete(partName));
    }
    return info;
  }

  private async readInfo(
    entry: SheetEntry,
    partName: string,
  ): Promise<SheetInfo> {
    const markup = await skimSheet(chunksOf(await this.text(partName)));
    const relationships = await this.pkg.relationships(partName);
    const part = WorksheetPart.parse(
      markup,
      this.parts.context,
      relationships,
      // A table part this cannot read is left out, as one it cannot
      // model is: the rest of the sheet is still read.
      await readTableSources(this.pkg, partName, relationships, true),
      await readNoteSources(this.pkg, partName, relationships, true),
      await readDrawingSources(this.pkg, partName, relationships, {
        skipUnreadable: true,
        // Only the pictures are listed, and a chart part says nothing
        // about those.
        withCharts: false,
      }),
    );
    const workbook = this.parts.workbook;
    const index = workbook.sheets.indexOf(entry);
    const names = {
      get: (name: BuiltInName) => workbook.builtInName(name, index),
    };
    const dimension = part.section('dimension');
    const views = readSheetViews(part.section('sheetViews'), part.ns);
    return {
      dimension: dimension && readAttributes(dimension).get('ref'),
      merges: readableRanges(part.merges.refs),
      hyperlinks: readHyperlinks(part),
      dataValidations: readValidations(part),
      conditionalFormats: readConditionalFormats(
        part.conditionalFormats,
        this.parts.styles,
      ),
      tables: readTables(part),
      notes: readNotes(part),
      images: readImages(part),
      frozen: frozenOf(views),
      views,
      autoFilter: readAutoFilter(part.section('autoFilter')),
      protection: readProtection(part),
      pageSetup: readPageSetup(part, names),
      headerFooter: readHeaderFooter(part),
    };
  }

  private async text(partName: string): Promise<ReadableStream<string>> {
    // Not a TextDecoderStream, which has a `TypeError` for bad bytes.
    const decoder = new Utf8Decoder();
    return (await this.pkg.stream(partName)).pipeThrough(
      new TransformStream<Uint8Array, string>({
        transform(bytes, out) {
          out.enqueue(decoder.write(bytes));
        },
        flush(out) {
          out.enqueue(decoder.end());
        },
      }),
    );
  }

  /** @internal Streams a sheet's rows through the shared decoder. */
  async *decode(partName: string): AsyncGenerator<[number, RowRecord]> {
    const pending: [number, RowRecord][] = [];
    const decoder = new SheetDecoder(
      this.parts.context,
      (index, row) => pending.push([index, row]),
      false, // no rows are kept, so array ranges need not be either
    );
    // Stopping early (break, or an error) stops inflating the rest.
    for await (const chunk of chunksOf(await this.text(partName))) {
      decoder.write(chunk);
      yield* pending.splice(0);
    }
    decoder.end();
    yield* pending.splice(0);
  }
}

export class SheetReader {
  /** @internal */
  constructor(
    private readonly workbook: WorkbookReader,
    private readonly entry: SheetEntry,
    private readonly partName: string,
  ) {}

  get name(): string {
    return this.entry.name;
  }

  /** The sheet's own id (see {@link Worksheet.id}), which Excel keeps for its life. */
  get id(): number {
    return this.entry.sheetId;
  }

  get state(): 'visible' | 'hidden' | 'veryHidden' {
    return this.entry.state;
  }

  /**
   * Merges, hyperlinks, data validations, protection, print and view
   * settings. Most of these come after the rows in the file, so the first
   * call reads through the sheet once (skipping the rows without decoding
   * them); the result is kept for later calls.
   */
  info(): Promise<SheetInfo> {
    return this.workbook.info(this.entry, this.partName);
  }

  /**
   * The sheet's rows in file order (rows without cells or properties are not
   * in the file and are skipped). Each call reads the sheet again from the
   * start. Breaking out of the loop stops reading.
   */
  async *rows(): AsyncGenerator<StreamedRow> {
    for await (const [index, row] of this.workbook.decode(this.partName))
      yield new StreamedRow(this.workbook, index, row);
  }
}

/** One row as read from the stream. Holds its own cells; nothing else is kept. */
export class StreamedRow {
  readonly cells: readonly StreamedCell[];

  /** @internal */
  constructor(
    workbook: WorkbookReader,
    /** 1-based row number. */
    readonly number: number,
    private readonly record: RowRecord,
  ) {
    const cells: StreamedCell[] = [];
    let sorted = true;
    for (const [col, cell] of record.cells) {
      if (cells.length > 0 && col < cells[cells.length - 1]!.col)
        sorted = false;
      cells.push(new StreamedCell(workbook, number, col, cell));
    }
    // Files list cells left to right; sort only the rare row that does not.
    if (!sorted) cells.sort((a, b) => a.col - b.col);
    this.cells = cells;
  }

  private get(name: string): string | undefined {
    return getAttribute(this.record.attributes, name);
  }

  /** Height in points, or `undefined` for the default height. */
  get height(): number | undefined {
    const ht = this.get('ht');
    return ht === undefined ? undefined : Number(ht);
  }

  get hidden(): boolean {
    return isTrue(this.get('hidden'));
  }

  get outlineLevel(): number {
    return Number(this.get('outlineLevel') ?? 0);
  }

  /** Raw `<row>` attributes, as written in the file. */
  get attributes(): readonly XmlAttribute[] {
    return this.record.attributes;
  }

  /**
   * The row's values from column A up to its last cell holding one, with an
   * empty value where the file has no cell. {@link cells} lists only the
   * cells there are, so a value's place in that list is not its column.
   */
  get values(): CellValue[] {
    const values: CellValue[] = [];
    for (const { col, value } of this.cells) {
      if (value.kind === 'empty') continue;
      while (values.length < col - 1) values.push(EMPTY);
      values[col - 1] = frozenValue(value);
    }
    return values;
  }

  /** The cell in column `col`, or `undefined` when the file has none there. */
  cell(col: number): StreamedCell | undefined {
    return this.cells.find((c) => c.col === col);
  }
}

export class StreamedCell {
  /** @internal */
  constructor(
    private readonly workbook: WorkbookReader,
    readonly row: number,
    readonly col: number,
    private readonly record: CellRecord,
  ) {}

  get address(): string {
    return formatAddress({ row: this.row, col: this.col });
  }

  get value(): CellValue {
    return frozenValue(this.record.value);
  }

  /** The value as plain text, as stored (not formatted). */
  get text(): string {
    return valueToText(this.record.value);
  }

  /** Index of the cell format (`cellXfs`). */
  get styleIndex(): number {
    return this.record.style;
  }

  /** The resolved, frozen style. */
  get style(): CellStyle {
    return this.workbook.style(this.record.style);
  }
}
