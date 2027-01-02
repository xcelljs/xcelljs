import type { PageBreakInput } from '../codec/breaks';
import type { DrawingContext } from '../codec/drawing';
import type { Hyperlink } from '../codec/hyperlinks';
import type { NoteContext } from '../codec/notes';
import type { DocumentProperties, PropertiesPatch } from '../codec/properties';
import type { BuiltInName, SheetState } from '../codec/workbook';
import type { RowRecord, SheetContext } from '../codec/worksheet';
import type { Font } from '../model/style';
import type { Color } from '../model/style';
import type { CellValue } from '../model/value';
import type { ConditionalFormat } from './conditional-format';
import type { ImageInput } from './image';
import type { CellInput, Patch, StyleInput } from './input';
import type { NoteInput } from './note';
import type {
  HeaderFooterInput,
  PageSetupInput,
  SheetNameWriter,
} from './page-setup';
import type { ProtectOptions } from './protection';
import type { TableInput } from './table';
import type { DataValidation } from './validation';

import { breaksMarkup, checkPageBreaks } from '../codec/breaks';
import { CellEncoder } from '../codec/cells';
import { DRAWING_CONTENT_TYPE } from '../codec/drawing';
import { imageInfo } from '../codec/image-info';
import {
  METADATA_CONTENT_TYPE,
  METADATA_RELATIONSHIP,
  MetadataPart,
} from '../codec/metadata';
import {
  CORE_PROPERTIES_CONTENT_TYPE,
  CORE_PROPERTIES_RELATIONSHIP,
  CORE_PROPERTY_NAMES,
  CorePropertiesPart,
  EXTENDED_PROPERTIES_CONTENT_TYPE,
  EXTENDED_PROPERTIES_RELATIONSHIP,
  EXTENDED_PROPERTY_NAMES,
  ExtendedPropertiesPart,
  toldProperties,
} from '../codec/properties';
import { SharedStringsPart } from '../codec/shared-strings';
import {
  frozenViews,
  readSheetViews,
  writeSheetViews,
} from '../codec/sheet-views';
import { CONTENT_TYPE, validateSheetName } from '../codec/spreadsheet';
import { StylesPart } from '../codec/styles';
import { TABLE_CONTENT_TYPE, checkExcelName } from '../codec/tables';
import {
  WorkbookPart,
  type WorkbookView,
  type WorkbookViewLike,
  absoluteRange,
  checkSheetState,
  quoteSheetName,
} from '../codec/workbook';
import { WorksheetPart, checkCell } from '../codec/worksheet';
import {
  type CellRange,
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  columnName,
  formatRange,
  parseAddress,
} from '../model/address';
import { checkClosed, keepsRefAddress } from '../model/formula';
import { maxColumnWidth } from '../model/units';
import {
  ContentTypes,
  REL,
  relationshipsPartFor,
  relativeTarget,
  resolveTarget,
  serializeRelationships,
} from '../opc';
import { utf8Encode } from '../util/bytes';
import { WriteError, XcellError } from '../util/errors';
import { assertXmlText } from '../xml/writer';
import { ZipWriter } from '../zip';
import { Column } from './column';
import { addConditionalFormats } from './conditional-format';
import { planImage } from './image';
import {
  type FreezeInput,
  type SheetViewLike,
  checkFreeze,
  checkSheetViews,
  checkWorkbookViews,
  rangeOf,
  setAutoFilter,
  setOutlineSummary,
  setTabColor,
  toHyperlink,
} from './input';
import {
  checkDigitWidth,
  checkOutlineLevel,
  checkSize,
  mergeFont,
  toCellValue,
} from './input';
import { toNote } from './note';
import { writeHeaderFooterInput, writePageSetup } from './page-setup';
import { protect } from './protection';
import { Row, checkDescent, setDefaultRowHeight } from './row';
import { changeStyle } from './style-change';
import { checkOutsideTables, planTable } from './table';
import { toRanges, toRule } from './validation';

/** A cell in {@link SheetWriter.addRow}: a value, or a value with a style. */
export type CellSpec =
  CellInput | { readonly value?: CellInput; readonly style?: StyleInput };

export interface RowOptions {
  /** Row number (1-based). Defaults to the row after the last one written; must increase. */
  readonly row?: number;
  readonly height?: number;
  readonly hidden?: boolean;
  /** Outline level 0–7. */
  readonly outlineLevel?: number;
  /** The row's default style (see {@link Row.style}). */
  readonly style?: StyleInput;
}

export interface WorkbookWriterOptions {
  /**
   * Store text in a shared string table instead of in each cell. Smaller
   * files with many repeated strings, but memory grows with the number of
   * distinct strings. Default `false`: inline strings, constant memory.
   */
  readonly sharedStrings?: boolean;
  /** Write ZIP64 records so a sheet may exceed 4 GiB (compressed or not). Default `false`. */
  readonly zip64?: boolean;
}

export interface SheetWriterOptions {
  /** Whether the sheet has a tab (see {@link Worksheet.state}). Default `'visible'`. */
  readonly state?: SheetState | undefined;
}

/** Text is flushed to the ZIP stream in chunks of about this many characters. */
const FLUSH_CHARS = 1 << 15;

const RELATIONSHIPS_CONTENT_TYPE =
  'application/vnd.openxmlformats-package.relationships+xml';

/**
 * Writes a workbook as a stream, row by row, with memory that does not grow
 * with the number of rows. Cells are encoded by the same
 * code as {@link Workbook.write}, so both produce the same markup.
 *
 * Consume {@link readable} while writing — for example
 * `await Promise.all([pipe(writer.readable), produce(writer)])`. Rows are
 * accepted only as fast as the output is read (backpressure); awaiting
 * `close()` before anything reads the stream never finishes.
 *
 * Only one sheet is open at a time (ZIP entries cannot interleave): commit a
 * sheet before adding the next. `[Content_Types].xml`, the workbook, styles
 * and shared strings are written last, once every sheet is known.
 */
export class WorkbookWriter {
  readonly readable: ReadableStream<Uint8Array>;
  /** @internal */
  readonly styles = StylesPart.create();
  /** @internal */
  readonly context: SheetContext;
  private readonly zip = new ZipWriter();
  /**
   * The workbook part, made here rather than at the close: the windows
   * the workbook opens in are said on it, and a sheet's own view names
   * one of them.
   */
  private readonly workbook = WorkbookPart.create();
  /** What the workbook says about itself, where it was told anything. */
  private coreProperties: CorePropertiesPart | undefined;
  /** The company and the manager, where it was told either. */
  private extendedProperties: ExtendedPropertiesPart | undefined;
  private readonly sheets: {
    name: string;
    state: SheetState;
    partName: string;
    /** The highest window this sheet's views name, to keep one for it. */
    window: number;
    /** Built-in names (autofilter, print area and titles) for `workbook.xml`. */
    names: Map<BuiltInName, string | undefined>;
  }[] = [];
  private open: SheetWriter | undefined;
  private state: 'open' | 'closing' | 'closed' | 'failed' = 'open';
  /** @internal Set when any formula is written: Excel must recalculate on open. */
  formulas = false;
  /** @internal Cells referring to the shared string table, for its `count`. */
  stringReferences = 0;
  /** Table names (lower-cased) and parts, across every sheet. */
  private readonly tableNames = new Set<string>();
  /** The names the workbook gives formulas, written when it is closed. */
  private readonly names: {
    name: string;
    sheet: string | undefined;
    formula: string;
    hidden: boolean | undefined;
  }[] = [];
  private readonly tableParts: string[] = [];
  /** Whether a dynamic array formula was written (`metadata.xml` is needed). */
  private dynamicArrays = false;
  /** Note parts written (name → content type) and counters for new ones. */
  private readonly noteParts = new Map<string, string>();
  private commentParts = 0;
  private vmlParts = 0;
  private shapeBlocks = 0;
  private drawingParts = 0;
  private mediaParts = 0;

  constructor(private readonly options: WorkbookWriterOptions = {}) {
    this.readable = this.zip.readable;
    this.context = {
      sharedStrings: options.sharedStrings
        ? SharedStringsPart.create()
        : undefined,
      styles: this.styles,
      dateSystem: 1900,
      // One block in a metadata part written at the end serves every
      // dynamic array formula.
      dynamicArray: () => {
        this.dynamicArrays = true;
        return 1;
      },
    };
  }

  /** The default font (see {@link Workbook.defaultFont}). Set it before the first row. */
  get defaultFont(): Font {
    return this.styles.defaultFont;
  }

  set defaultFont(font: Patch<Font>) {
    this.check();
    this.styles.setDefaultFont(mergeFont(this.styles.defaultFont, font));
  }

  /** The digit width columns are counted in (see {@link Workbook.digitWidth}). */
  get digitWidth(): number {
    return this.styles.digitWidth;
  }

  set digitWidth(pixels: number) {
    this.check();
    checkDigitWidth(pixels);
    this.styles.digitWidth = pixels;
  }

  /**
   * @internal Which built-in number format a date with a time of day is
   * given where its cell has none (`22`, the date and the time).
   */
  set dateTimeFormat(id: number) {
    this.styles.dateTimeFormat = id;
  }

  /**
   * What the workbook says about itself (see {@link Workbook.properties}).
   * `docProps/core.xml` and `docProps/app.xml` are written at the close,
   * and only where something was said for them — as
   * {@link Workbook.write} writes them.
   */
  get properties(): DocumentProperties {
    return {
      ...this.coreProperties?.read(),
      ...this.extendedProperties?.read(),
    };
  }

  set properties(patch: PropertiesPatch) {
    this.check();
    // Read once, and both parts decided from that reading.
    const told = toldProperties(patch);
    const touches = (names: readonly (keyof DocumentProperties)[]) =>
      names.some((name) => told[name] !== undefined);
    const core = touches(CORE_PROPERTY_NAMES)
      ? (this.coreProperties ?? CorePropertiesPart.create())
      : undefined;
    const extended = touches(EXTENDED_PROPERTY_NAMES)
      ? (this.extendedProperties ?? ExtendedPropertiesPart.create())
      : undefined;
    // Both read whole before either is written, as the document writer
    // does: one field neither part can take leaves the workbook as it was.
    const taken = core?.check(told);
    const extendedTaken = extended?.check(told);
    if (core && taken) {
      core.apply(taken);
      this.coreProperties = core;
    }
    if (extended && extendedTaken) {
      extended.apply(extendedTaken);
      this.extendedProperties = extended;
    }
  }

  /**
   * The windows the workbook opens in (see {@link Workbook.views}),
   * written with `workbook.xml` at the close. A sheet's own view names
   * one of these by number, so a window a sheet already named cannot be
   * taken away.
   */
  get views(): readonly WorkbookView[] {
    return this.workbook.views;
  }

  set views(views: readonly WorkbookViewLike[]) {
    this.check();
    const checked = checkWorkbookViews(views, this.workbook.views);
    const windows = Math.max(1, checked.length);
    if (this.windowAsked >= windows)
      throw new WriteError(
        `cannot open in ${windows} window${windows === 1 ? '' : 's'}: ` +
          `a sheet of this workbook is a view of window ${this.windowAsked}`,
      );
    this.workbook.setViews(checked);
  }

  /** @internal How many windows a sheet's view may name. */
  get windows(): number {
    return Math.max(1, this.workbook.views.length);
  }

  /**
   * @internal Said when the sheet being written says which window its
   * views are of: the highest it names now, not the highest it ever
   * named, since views written over say nothing any more. A sheet
   * already committed keeps what it was written with.
   */
  noteWindow(window: number): void {
    // The last one is the sheet being written: only that sheet says it.
    this.sheets[this.sheets.length - 1]!.window = window;
  }

  /** The highest window any sheet's views name. */
  private get windowAsked(): number {
    return this.sheets.reduce((most, sheet) => Math.max(most, sheet.window), 0);
  }

  /** Starts a sheet, hidden where asked. The previous sheet must have been committed. */
  addSheet(name: string, options: SheetWriterOptions = {}): SheetWriter {
    this.check();
    const state = options.state ?? 'visible';
    checkSheetState(state);
    if (this.open)
      throw new WriteError(
        `commit sheet "${this.open.name}" before adding another`,
      );
    validateSheetName(name);
    if (this.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase()))
      throw new WriteError(`a sheet named "${name}" already exists`);
    const partName = `/xl/worksheets/sheet${this.sheets.length + 1}.xml`;
    this.sheets.push({ name, state, partName, window: 0, names: new Map() });
    this.open = new SheetWriter(
      this,
      name,
      state,
      partName,
      this.options.zip64 === true,
    );
    return this.open;
  }

  /**
   * Gives a name a formula, as {@link Workbook.setName} does, for the
   * `<definedNames>` of the workbook being written. The formula is
   * written as it is given (without a leading `=`), and a name said
   * twice at the same place is the same name said again. The sheet a
   * name belongs to is looked up when the workbook is closed, so a name
   * may be given before the sheet it names is added.
   */
  setName(
    name: string,
    formula: string,
    options: { sheet?: string | undefined; hidden?: boolean | undefined } = {},
  ): void {
    this.check();
    checkExcelName(name, 'a defined name');
    if (this.tableNames.has(name.toLowerCase()))
      throw new WriteError(
        `"${name}" is a table's name; a defined name may not take it too`,
      );
    const written = formula.startsWith('=') ? formula.slice(1) : formula;
    if (written.trim() === '')
      throw new WriteError(
        `the name "${name}" needs a formula, like 'Data'!$A$1`,
      );
    assertXmlText(written);
    checkClosed(written);
    const { sheet, hidden } = options;
    const at = this.names.findIndex(
      (held) =>
        held.name.toLowerCase() === name.toLowerCase() && held.sheet === sheet,
    );
    const name_ = { name, sheet, formula: written, hidden };
    if (at === -1) this.names.push(name_);
    else this.names[at] = name_;
  }

  /** Commits the open sheet (if any), writes the remaining parts and ends {@link readable}. */
  async close(): Promise<void> {
    this.check();
    if (this.zip.outputFailed) return await this.reportFailure();
    if (this.sheets.length === 0)
      throw new WriteError('a workbook needs at least one sheet');
    if (this.sheets.every((sheet) => sheet.state !== 'visible'))
      throw new WriteError(
        'a workbook needs a sheet that is not hidden, and every sheet of this one is',
      );
    // Nothing more is taken from here on, and said here rather than
    // after the open sheet's commit: the closing is awaited work, so a
    // caller that does not wait for it would otherwise be let in — to
    // say a word no part would carry, or to start a sheet whose bytes
    // the closing is already writing past.
    this.state = 'closing';
    await this.open?.commitInside();
    await this.guard(async () => {
      for (const [name, text] of this.finalParts())
        await this.zip.add(name, utf8Encode(text));
      await this.zip.close();
    });
    this.state = 'closed';
  }

  /** Stops writing; {@link readable} errors instead of ending with a truncated file. */
  async abort(reason?: unknown): Promise<void> {
    if (this.state === 'closed' || this.state === 'failed') return;
    this.state = 'failed';
    await this.zip.abort(
      reason ?? new WriteError('the workbook writer was aborted'),
    );
  }

  /** @internal Called by the sheet when it is committed. */
  sheetCommitted(): void {
    this.open = undefined;
  }

  /** @internal The ZIP writer, for the open sheet's entry. */
  get output(): ZipWriter {
    return this.zip;
  }

  /** @internal A sheet's built-in names, written to `workbook.xml` at the end. */
  sheetNames(partName: string, sheetName: string): SheetNameWriter {
    const names = this.sheets.find((s) => s.partName === partName)!.names;
    return {
      sheetName,
      set: (name, value) => names.set(name, value),
    };
  }

  /**
   * @internal Names new tables may not take (lower-cased): every table's
   * names and every defined name given so far. Tables and defined names
   * share one namespace in formulas, and `setName` turns down a name a
   * table already holds — this is the same check the other way round,
   * for a name given before the table.
   */
  get takenTableNames(): ReadonlySet<string> {
    const taken = new Set(this.tableNames);
    for (const { name } of this.names) taken.add(name.toLowerCase());
    return taken;
  }

  /** @internal The id and part name the next table gets. */
  nextTable(): { id: number; partName: string } {
    const id = this.tableParts.length + 1;
    return { id, partName: `/xl/tables/table${id}.xml` };
  }

  /** @internal Records a table added with {@link nextTable}'s id and part. */
  claimTable(name: string, partName: string, attribute?: string): void {
    this.tableNames.add(name.toLowerCase());
    // A table whose two names differ takes both: either can be the one a
    // later table collides with.
    if (attribute !== undefined) this.tableNames.add(attribute.toLowerCase());
    this.tableParts.push(partName);
  }

  /** @internal What a sheet's notes need: part names and shape-id blocks. */
  noteContext(sheetPart: string): NoteContext {
    return {
      newPart: (kind) => {
        const partName =
          kind === 'comments'
            ? `/xl/comments${++this.commentParts}.xml`
            : `/xl/drawings/vmlDrawing${++this.vmlParts}.vml`;
        return { partName, target: relativeTarget(sheetPart, partName) };
      },
      allocateBlock: () => ++this.shapeBlocks,
    };
  }

  /** @internal What a sheet's pictures need: part names. */
  drawingContext(sheetPart: string): DrawingContext {
    return {
      newPart: (kind, extension) => {
        const partName =
          kind === 'drawing'
            ? `/xl/drawings/drawing${++this.drawingParts}.xml`
            : `/xl/media/image${++this.mediaParts}.${extension}`;
        return { partName, target: relativeTarget(sheetPart, partName) };
      },
    };
  }

  /** @internal Records a written note part, for its content type. */
  notePart(partName: string, contentType: string): void {
    this.noteParts.set(partName, contentType);
  }

  /** @internal What a part written to the package already holds. */
  partType(partName: string): string | undefined {
    return this.noteParts.get(partName);
  }

  /** @internal Throws unless the writer can still be used. */
  check(): void {
    if (this.state === 'closing')
      throw new WriteError('the workbook writer is closing');
    if (this.state === 'closed')
      throw new WriteError('the workbook writer is closed');
    if (this.state === 'failed')
      throw new WriteError('the workbook writer failed and was aborted');
  }

  /**
   * @internal Runs output work. Once bytes have left, an error cannot be undone,
   * so the stream is aborted: the consumer sees an error, never a truncated
   * file that looks complete.
   */
  async guard<T>(work: () => Promise<T>): Promise<T> {
    try {
      return await work();
    } catch (error) {
      // A reader may cancel without saying why.
      const reason =
        error ??
        new WriteError('the workbook stream was cancelled by its reader');
      await this.abort(reason);
      throw reason;
    }
  }

  /**
   * @internal Throws what the output failed with. Asked for at every call
   * that writes, because rows wait here until there are enough to send, and
   * one nobody will read was not written.
   */
  async reportFailure(): Promise<void> {
    await this.guard(() => this.zip.reportFailure());
  }

  private finalParts(): [string, string][] {
    const workbook = this.workbook;
    const relationships = this.sheets.map((sheet, i) => {
      workbook.addSheet(sheet.name, `rId${i + 1}`).state = sheet.state;
      return {
        id: `rId${i + 1}`,
        type: `${REL}worksheet`,
        target: sheet.partName.slice(4),
      };
    });
    this.sheets.forEach((sheet, i) => {
      for (const [name, value] of sheet.names)
        if (value !== undefined) workbook.setBuiltInName(name, i, value);
    });
    // Every sheet is here now, so a name of one can say which it is.
    for (const { name, sheet, formula, hidden } of this.names) {
      if (sheet !== undefined && !this.sheets.some((s) => s.name === sheet))
        throw new WriteError(
          `the name "${name}" belongs to sheet "${sheet}", which the workbook has not got`,
        );
      workbook.setDefinedName(name, sheet, formula, hidden);
    }
    if (this.formulas) workbook.requestFullCalculation();
    relationships.push({
      id: `rId${relationships.length + 1}`,
      type: `${REL}styles`,
      target: 'styles.xml',
    });

    const types = new ContentTypes();
    types.setDefault('rels', RELATIONSHIPS_CONTENT_TYPE);
    types.setDefault('xml', 'application/xml');
    types.set('/xl/workbook.xml', CONTENT_TYPE.workbook);
    for (const sheet of this.sheets)
      types.set(sheet.partName, CONTENT_TYPE.worksheet);
    types.set('/xl/styles.xml', CONTENT_TYPE.styles);
    for (const part of this.tableParts) types.set(part, TABLE_CONTENT_TYPE);
    for (const [part, type] of this.noteParts)
      if (part.startsWith('/xl/media/'))
        types.setDefault(part.slice(part.lastIndexOf('.') + 1), type);
      else types.set(part, type);

    const parts: [string, string][] = [
      ['xl/workbook.xml', workbook.serialize()!],
    ];
    parts.push(['xl/styles.xml', this.styles.text()]);
    const sst = this.context.sharedStrings;
    if (sst && sst.length > 0) {
      sst.setReferenceCount(this.stringReferences);
      parts.push(['xl/sharedStrings.xml', sst.serialize()!]);
      relationships.push({
        id: `rId${relationships.length + 1}`,
        type: `${REL}sharedStrings`,
        target: 'sharedStrings.xml',
      });
      types.set('/xl/sharedStrings.xml', CONTENT_TYPE.sharedStrings);
    }
    if (this.dynamicArrays) {
      parts.push(['xl/metadata.xml', MetadataPart.create().serialize()]);
      relationships.push({
        id: `rId${relationships.length + 1}`,
        type: METADATA_RELATIONSHIP,
        target: 'metadata.xml',
      });
      types.set('/xl/metadata.xml', METADATA_CONTENT_TYPE);
    }
    parts.push([
      'xl/_rels/workbook.xml.rels',
      serializeRelationships(relationships),
    ]);
    const packageRels = [
      { id: 'rId1', type: `${REL}officeDocument`, target: 'xl/workbook.xml' },
    ];
    // What the workbook says about itself, where it was told anything:
    // the part goes beside the workbook, as `Workbook.write` writes it.
    if (this.coreProperties?.isModified ?? false) {
      parts.push(['docProps/core.xml', this.coreProperties!.serialize()]);
      packageRels.push({
        id: `rId${packageRels.length + 1}`,
        type: CORE_PROPERTIES_RELATIONSHIP,
        target: 'docProps/core.xml',
      });
      types.set('/docProps/core.xml', CORE_PROPERTIES_CONTENT_TYPE);
    }
    if (this.extendedProperties?.isModified ?? false) {
      parts.push(['docProps/app.xml', this.extendedProperties!.serialize()]);
      packageRels.push({
        id: `rId${packageRels.length + 1}`,
        type: EXTENDED_PROPERTIES_RELATIONSHIP,
        target: 'docProps/app.xml',
      });
      types.set('/docProps/app.xml', EXTENDED_PROPERTIES_CONTENT_TYPE);
    }
    parts.push(['_rels/.rels', serializeRelationships(packageRels)]);
    // Last: only now is every sheet known.
    parts.push(['[Content_Types].xml', types.serialize()]);
    return parts;
  }
}

/**
 * Refuses a totals formula that keeps a reference against `#REF!`, which
 * Excel answers with the cached number alone — the formula is gone.
 */
function checkTotalsFormula(formula: string, table: string): void {
  if (!keepsRefAddress(formula)) return;
  throw new WriteError(
    `table "${table}": a totalsFormula cannot keep a reference against \`#REF!\`: ${formula}`,
  );
}

/**
 * One sheet being streamed. Set columns, sheet defaults and
 * {@link outlineLevelRow} before the first row: they are written ahead of the
 * rows. Rows must arrive in increasing order.
 */

export class SheetWriter {
  private readonly part = WorksheetPart.create();
  private readonly encoder: CellEncoder;
  /** Interned cell styles by base style and input content (inputs may be reused and changed). */
  /** Column default styles by column, once the layout is frozen. */
  private readonly columnStyles: number[] = [];
  private stream: ReadableStreamDefaultController<Uint8Array> | undefined;
  private entry: Promise<void> | undefined;
  /** Rows waiting for the output to take more: all of them are woken. */
  private readonly waiting: (() => void)[] = [];
  /** Whether the sheet's entry is closed: nothing is pulled from it again. */
  private closed = false;
  private failure: { error: unknown } | undefined;
  private pending = '';
  private lastRow = 0;
  private committed = false;
  /** Header rows of tables still to be written: row → each table's first column and names. */
  private readonly headers = new Map<
    number,
    { table: string; left: number; names: readonly string[] }[]
  >();
  /**
   * The array formulas of the rows written so far that reach further down:
   * a cell of one is written only from its anchor, so a header or totals
   * cell the writer fills may not be inside one.
   */
  private arrays: CellRange[] = [];
  /** Totals rows still to be written: row → each table's columns and cells. */
  private readonly totals = new Map<
    number,
    {
      table: string;
      left: number;
      right: number;
      writes: readonly { col: number; value: CellValue }[];
    }[]
  >();

  /** @internal */
  constructor(
    private readonly writer: WorkbookWriter,
    readonly name: string,
    /** Whether the sheet has a tab, as it was added (see {@link Worksheet.state}). */
    readonly state: SheetState,
    private readonly partName: string,
    private readonly zip64: boolean,
  ) {
    this.encoder = new CellEncoder(this.part.ns, writer.context);
    this.part.noteContext = writer.noteContext(partName);
    this.part.drawingContext = writer.drawingContext(partName);
    // Rows are not kept, so the level cannot be derived from them.
    this.part.declareRowOutline();
  }

  /**
   * A column's properties (width, hidden, style, outline level), before the
   * first row. Cells are written with {@link addRow} only: the handle's
   * `cell()` throws.
   */
  column(column: number | string): Column {
    return new SheetColumn(
      this.writer.styles,
      this.part,
      columnIndexOf(column),
    );
  }

  set defaultRowHeight(height: number) {
    setDefaultRowHeight(this.part, height);
  }

  /**
   * How far below the baseline the font of the sheet's rows reaches
   * (`sheetFormatPr/@x14ac:dyDescent`), before the first row.
   */
  set rowDescent(descent: number) {
    checkDescent(descent);
    this.part.setRowDescent(descent);
  }

  /**
   * Merges a range (`'A1:C2'`), at any time before the sheet is committed:
   * merges are written after the rows. Overlapping and single-cell ranges are
   * refused, as for {@link Worksheet.merge}.
   */
  merge(range: string): void {
    this.checkOpen();
    const parsed = rangeOf(range);
    checkOutsideTables(this.part, parsed, 'a merge');
    this.part.merges.add(parsed);
  }

  /**
   * Adds a table (see {@link Worksheet.addTable}), before its header row is
   * written: the column names must be given, and the header row is written
   * with them (cells left out of that row are filled in; others must hold
   * the names). A header row never written by the time a later row or the
   * commit comes is written then. A table without a header row may be added
   * any time before the commit, or before its totals row when it has one.
   * A row added without a number right where a
   * header row is due is that header row when its values in the table's
   * columns are the names; otherwise the header row is written first and
   * the row goes below it.
   *
   * A totals row is the table's last row, and the writer fills it in the
   * same way: its cells are left out of the row written there (Excel reads
   * them from the table part), one never written is written at the commit,
   * and a row added without a number goes below it.
   */
  addTable(input: TableInput): void {
    this.checkOpen();
    const { table, totalsWrites } = planTable(
      input,
      this.part,
      this.writer.takenTableNames,
    );
    // A totals formula is written from the table part, not from a row,
    // so it misses the check a cell's formula gets on its way into a
    // row — and a streaming sheet has no later moment at which the
    // whole workbook could be looked at. Measured 2026-12-22: it wrote
    // `#REF!A1+1` into the totals row without a word. The document
    // writer is not given this, because its save looks the workbook
    // over and takes `skip`. This runs after `planTable`, so what is
    // looked at is what will be written, and an input that is not a
    // formula at all is still that function's to refuse.
    for (const { value } of totalsWrites)
      if (value.kind === 'formula')
        checkTotalsFormula(value.formula, table.name);
    if (table.headerRow && table.ref.top <= this.lastRow)
      throw new WriteError(
        `table "${table.name}": add it before its header row (${table.ref.top}) is written`,
      );
    if (table.totalsRow && table.ref.bottom <= this.lastRow)
      throw new WriteError(
        `table "${table.name}": add it before its totals row (${table.ref.bottom}) is written`,
      );
    // An array formula already written may cover the cells this table
    // would have the writer fill.
    this.checkArrays(this.arrays, [
      ...(table.headerRow
        ? [
            {
              table: table.name,
              row: table.ref.top,
              left: table.ref.left,
              right: table.ref.right,
            },
          ]
        : []),
      ...(table.totalsRow
        ? [
            {
              table: table.name,
              row: table.ref.bottom,
              left: table.ref.left,
              right: table.ref.right,
            },
          ]
        : []),
    ]);
    const { id, partName } = this.writer.nextTable();
    this.part.tables.add(
      { id, ...table },
      partName,
      relativeTarget(this.partName, partName),
    );
    this.writer.claimTable(table.name, partName, table.nameAttribute);
    if (table.headerRow) {
      const row = this.headers.get(table.ref.top) ?? [];
      row.push({
        table: table.name,
        left: table.ref.left,
        names: table.columns,
      });
      this.headers.set(table.ref.top, row);
    }
    if (table.totalsRow) {
      const row = this.totals.get(table.ref.bottom) ?? [];
      row.push({
        table: table.name,
        left: table.ref.left,
        right: table.ref.right,
        writes: totalsWrites.map(({ col, value }) => ({ col, value })),
      });
      this.totals.set(table.ref.bottom, row);
    }
  }

  /** Frozen rows and columns (see {@link Worksheet.frozen}); before the first row. */
  set frozen(freeze: FreezeInput | undefined) {
    this.checkOpen();
    const views = frozenViews(
      readSheetViews(this.part.section('sheetViews'), this.part.ns),
      checkFreeze(freeze),
    );
    if (views !== undefined) this.views = views;
  }

  /** The sheet's views (see {@link Worksheet.views}); before the first row. */
  set views(views: readonly SheetViewLike[]) {
    this.checkOpen();
    const held = readSheetViews(this.part.section('sheetViews'), this.part.ns);
    // The windows the workbook has been told it opens in; one, where it
    // has been told nothing.
    const checked = checkSheetViews(views, held, this.writer.windows);
    // Only what was taken counts, and only what it says now: a view the
    // sheet turned down names no window, and these views are written
    // over the ones before them, which hold no window any more.
    this.writer.noteWindow(
      checked.reduce((most, view) => Math.max(most, view.workbookView ?? 0), 0),
    );
    this.part.replaceSection(
      'sheetViews',
      writeSheetViews(
        this.part.section('sheetViews'),
        this.part.ns,
        // A hidden sheet's tab cannot be picked (see `unpickedViews`).
        this.state === 'visible'
          ? checked
          : checked.map((view) => ({ ...view, selected: false })),
      ),
    );
  }

  /** The autofilter range (see {@link Worksheet.autoFilter}); until the sheet is committed. */
  set autoFilter(range: string | undefined) {
    this.checkOpen();
    if (range === undefined && this.part.section('autoFilter') === undefined)
      return;
    const parsed = setAutoFilter(this.part, range);
    this.names.set(
      '_FilterDatabase',
      parsed && `${quoteSheetName(this.name)}!${absoluteRange(parsed)}`,
    );
  }

  /**
   * Changes how the sheet prints (see {@link Worksheet.setPageSetup}), until
   * the sheet is committed; `fitToPage` lives before the rows, so it must be
   * set before the first row.
   */
  setPageSetup(changes: PageSetupInput): void {
    this.checkOpen();
    writePageSetup(this.part, this.names, changes);
  }

  /**
   * Adds a data validation rule (see {@link Worksheet.addDataValidation}),
   * until the sheet is committed: rules are written after the rows.
   */
  addDataValidation(
    ranges: string | readonly string[],
    rule: DataValidation,
  ): void {
    this.checkOpen();
    const parsed = toRanges(ranges);
    this.part.validations.add(
      parsed,
      toRule(rule, this.writer.context.dateSystem),
    );
  }

  /**
   * Adds conditional formatting (see {@link Worksheet.addConditionalFormat}),
   * until the sheet is committed: it is written after the rows.
   */
  addConditionalFormat(
    ranges: string | readonly string[],
    rule: ConditionalFormat | readonly ConditionalFormat[],
  ): void {
    this.checkOpen();
    addConditionalFormats(
      this.part.conditionalFormats,
      this.writer.styles,
      toRanges(ranges),
      rule,
    );
  }

  /** Protects the sheet (see {@link Worksheet.protect}), until the sheet is committed. */
  protect(options: ProtectOptions = {}): void {
    this.checkOpen();
    protect(this.part, options);
  }

  /** Changes headers and footers (see {@link Worksheet.setHeaderFooter}), until the sheet is committed. */
  setHeaderFooter(changes: HeaderFooterInput): void {
    this.checkOpen();
    writeHeaderFooterInput(this.part, changes);
  }

  private get names(): SheetNameWriter {
    return this.writer.sheetNames(this.partName, this.name);
  }

  /** Whether group summary rows sit below their details; before the first row. */
  set summaryRowsBelow(below: boolean) {
    this.checkOpen();
    setOutlineSummary(this.part, { below });
  }

  /** Whether group summary columns sit right of their details; before the first row. */
  set summaryColumnsRight(right: boolean) {
    this.checkOpen();
    setOutlineSummary(this.part, { right });
  }

  /**
   * How deep the sheet's row groups go (see {@link Worksheet.rowOutlineLevel});
   * before the first row. A streamed sheet keeps no rows, so it can only be
   * said outright.
   */
  set rowOutlineLevel(level: number) {
    this.checkOpen();
    checkOutlineLevel(level);
    this.part.declareOutlineLevel('row', level);
  }

  /** How deep the sheet's column groups go; before the first row. */
  set columnOutlineLevel(level: number) {
    this.checkOpen();
    checkOutlineLevel(level);
    this.part.declareOutlineLevel('column', level);
  }

  /** The colour Excel paints the sheet's tab; before the first row. */
  set tabColor(color: Color | undefined) {
    this.checkOpen();
    setTabColor(this.part, color);
  }

  /**
   * Sets (or removes) a cell's hyperlink (see {@link Cell.hyperlink}), until
   * the sheet is committed: hyperlinks are written after the rows.
   */
  hyperlink(address: string, link: string | Hyperlink | undefined): void {
    this.checkOpen();
    const cell = parseAddress(address);
    if (!cell) throw new XcellError(`invalid cell address: ${address}`);
    this.part.hyperlinks.set(cell.row, cell.col, toHyperlink(link));
  }

  /**
   * Adds a picture (see {@link Worksheet.addImage}) and returns its id. The
   * image is kept until the sheet is committed, then written after it.
   */
  addImage(input: ImageInput): number {
    this.checkOpen();
    const { image, anchor, name, description, hyperlink } = planImage(input);
    if (image.part !== undefined) this.checkImagePart(image.part);
    return this.part.drawing.add(
      image,
      anchor,
      name,
      description,
      this.part.drawingContext!,
      hyperlink,
    );
  }

  /**
   * Sets (or removes) a cell's note (see {@link Cell.note}), until the sheet
   * is committed: notes are written in their own parts after the sheet.
   */
  /**
   * Puts a picture behind the sheet's cells, before the first row. The
   * image is a part of the package like any other; the sheet names it
   * in a `<picture>` of its own, which is written after the rows.
   */
  setBackgroundImage(data: Uint8Array): void {
    this.checkOpen();
    if (!(data instanceof Uint8Array))
      throw new TypeError('image data must be a Uint8Array');
    const info = imageInfo(data);
    this.part.background.set(
      { data: new Uint8Array(data), type: info.type },
      this.part.drawingContext!,
      this.backgroundImage,
    );
    this.writeBackground();
  }

  /**
   * Shows the image already written at `part` behind the cells, with no
   * bytes of its own: a picture one sheet wrote is one part, however
   * many sheets show it.
   */
  setBackgroundImagePart(part: string): void {
    this.checkOpen();
    this.checkImagePart(part);
    this.part.background.show(
      part,
      relativeTarget(this.partName, part),
      this.backgroundImage,
    );
    this.writeBackground();
  }

  /**
   * A streamed package writes a part and forgets it, so the only ones that
   * can be shown are the images already out.
   */
  private checkImagePart(part: string): void {
    const type = this.writer.partType(part);
    if (type === undefined)
      throw new WriteError(`nothing has been written to ${part}`);
    if (!type.startsWith('image/'))
      throw new WriteError(`${part} holds ${type}, not an image`);
  }

  /**
   * The page breaks across the sheet's rows, before the sheet is
   * committed: `<rowBreaks>` is written after the rows, so they may be
   * said at any time until then. A row on its own is a manual break
   * reaching the whole sheet.
   */
  set rowPageBreaks(rows: readonly PageBreakInput[]) {
    this.checkOpen();
    this.part.replaceSection(
      'rowBreaks',
      breaksMarkup(
        'row',
        checkPageBreaks('row', rows, MAX_ROWS, MAX_COLUMNS),
        (name) => this.part.ns.qualify(name),
      ),
    );
    this.part.markModified();
  }

  /** The part the sheet's background is in, if it has one. */
  get backgroundImage(): string | undefined {
    const target = this.part.background.target;
    return target === undefined
      ? undefined
      : resolveTarget(this.partName, target);
  }

  private writeBackground(): void {
    this.part.replaceSection('picture', this.part.background.markup());
    this.part.markModified();
  }

  note(address: string, note: string | NoteInput | undefined): void {
    this.checkOpen();
    const cell = parseAddress(address);
    if (!cell) throw new XcellError(`invalid cell address: ${address}`);
    if (note === undefined) this.part.notes.remove(cell.row, cell.col);
    else this.part.setNote(cell.row, cell.col, toNote(note));
  }

  private checkOpen(): void {
    this.writer.check();
    if (this.committed)
      throw new WriteError(`sheet "${this.name}" is already committed`);
  }

  set defaultColumnWidth(width: number) {
    checkSize(
      'default column width',
      width,
      maxColumnWidth(this.writer.styles.digitWidth),
    );
    this.part.setSheetFormatAttribute('defaultColWidth', String(width));
  }

  /**
   * The highest row outline level this sheet will use (written ahead of the
   * rows). Excel groups the rows without it as well.
   */
  set outlineLevelRow(level: number) {
    checkOutlineLevel(level);
    this.part.setSheetFormatAttribute(
      'outlineLevelRow',
      level === 0 ? undefined : String(level),
    );
  }

  /**
   * Writes a row. `values[0]` is column A; `undefined` leaves a cell out.
   * The row is validated completely before anything is written, so a rejected
   * row leaves the sheet as it was. Resolves when the output can take more.
   */
  async addRow(
    values: readonly (CellSpec | undefined)[],
    options: RowOptions = {},
  ): Promise<void> {
    this.writer.check();
    if (this.writer.output.outputFailed)
      return await this.writer.reportFailure();
    await this.writeRow(values, options);
  }

  /** The row itself, written for a caller and by the sheet's own commit. */
  private async writeRow(
    values: readonly (CellSpec | undefined)[],
    options: RowOptions,
  ): Promise<void> {
    if (this.committed)
      throw new WriteError(`sheet "${this.name}" is already committed`);
    // A row without a number goes below the rows still due — a table's
    // header row, a table's totals row — unless it is that header row:
    // it gives its tables' names and nothing else.
    const index = options.row ?? this.nextFreeRow(values);
    if (!Number.isInteger(index) || index <= this.lastRow || index > MAX_ROWS) {
      throw new WriteError(
        `row ${index} cannot follow row ${this.lastRow}: rows must increase, up to ${MAX_ROWS}`,
      );
    }
    // Built and encoded before any row goes out, so a rejected row — this
    // one or a row due above it — changes nothing.
    const encoded = this.encodeRow(index, values, options);
    const due = this.dueRows()
      .filter((row) => row < index)
      .map((row) => [row, this.encodeRow(row, [], {})] as const);
    // Nothing waits from here on: a second `addRow` cannot take this row
    // number while this one is still writing.
    this.start();
    this.lastRow = index;
    for (const [row, row$] of due) this.emitRow(row, row$);
    this.emitRow(index, encoded);
    if (this.pending.length >= FLUSH_CHARS)
      await this.writer.guard(() => this.flush());
  }

  /** A row as XML, with what the workbook has to be told about it. */
  private encodeRow(
    index: number,
    values: readonly (CellSpec | undefined)[],
    options: RowOptions,
  ): {
    xml: string;
    formulas: boolean;
    strings: number;
    arrays: readonly CellRange[];
  } {
    try {
      const record = this.buildRow(index, values, options);
      const xml = this.encoder.row(index, record);
      let formulas = false;
      let strings = 0;
      for (const { value } of record.cells.values()) {
        // A formula's string result is stored in the cell (t="str"), not in the table.
        if (value.kind === 'formula') formulas = true;
        else if (value.kind === 'string' || value.kind === 'richText')
          strings++;
      }
      const arrays: CellRange[] = [];
      for (const [col, { value }] of record.cells)
        if (value.kind === 'formula' && value.array)
          arrays.push(checkCell(index, col, value)!);
      // Refused here, where the array formula comes in: a cell the writer
      // has yet to fill may not be inside one, and the row that brings it
      // is the one to turn away (the sheet goes on without it).
      this.checkArrays(arrays, [...this.dueCells()]);
      return { xml, formulas, strings, arrays };
    } finally {
      this.part.rows.delete(index); // nothing is kept per row
    }
  }

  /** Puts an encoded row in the output, and forgets what it was due for. */
  private emitRow(
    index: number,
    row: ReturnType<SheetWriter['encodeRow']>,
  ): void {
    if (row.formulas) this.writer.formulas = true;
    if (this.writer.context.sharedStrings)
      this.writer.stringReferences += row.strings;
    this.headers.delete(index);
    this.totals.delete(index);
    // Only the array formulas still reaching below this row can meet a
    // cell the writer has yet to fill.
    this.arrays = [...this.arrays, ...row.arrays].filter(
      (range) => range.bottom > index,
    );
    this.pending += row.xml;
  }

  /** Ends the sheet. Required before the next {@link WorkbookWriter.addSheet}. */
  async commit(): Promise<void> {
    if (this.committed) return;
    this.writer.check();
    if (this.writer.output.outputFailed)
      return await this.writer.reportFailure();
    await this.commitInside();
  }

  /**
   * @internal The commit the workbook's own closing does, which runs
   * past the refusal that closing puts on everything a caller says.
   */
  async commitInside(): Promise<void> {
    // No committed sheet reaches here: the workbook lets go of a sheet
    // as it commits, and only the sheet it still holds is committed by
    // the closing.
    for (const row of this.dueRows()) await this.writeRow([], { row });
    await this.writer.guard(async () => {
      // Writing the footer can still fail; the output is aborted then.
      this.start();
      this.pending += this.skeleton().footer;
      await this.flush(false);
      this.stream!.close();
      // A closed stream pulls nothing more, so a row still waiting for
      // room would wait for ever: its text is out with the footer.
      this.closed = true;
      this.wakeWaiting();
      await this.entry;
      // Hyperlink targets: the sheet's relationships, after the sheet itself.
      const changes = this.part.relationshipChanges();
      if (changes)
        await this.writer.output.add(
          relationshipsPartFor(this.partName).slice(1),
          utf8Encode(serializeRelationships(changes.added)),
        );
      for (const [name, text] of this.part.tableChanges()?.written ?? [])
        await this.writer.output.add(name.slice(1), utf8Encode(text));
      const drawing = this.part.drawingChanges();
      const background = this.part.backgroundChanges();
      for (const [name, data, type] of [
        ...(drawing?.images ?? []),
        ...(background?.images ?? []),
      ]) {
        // A picture shown from a part that is out already adds none.
        if (this.writer.partType(name) !== undefined) continue;
        this.writer.notePart(name, type);
        await this.writer.output.add(name.slice(1), data);
      }
      if (drawing?.drawing) {
        const { partName, text, relationships } = drawing.drawing;
        this.writer.notePart(partName, DRAWING_CONTENT_TYPE);
        await this.writer.output.add(partName.slice(1), utf8Encode(text));
        await this.writer.output.add(
          relationshipsPartFor(partName).slice(1),
          utf8Encode(serializeRelationships(relationships)),
        );
      }
      for (const [name, text, type] of this.part.noteChanges()?.written ?? []) {
        this.writer.notePart(name, type);
        await this.writer.output.add(name.slice(1), utf8Encode(text));
      }
    });
    this.committed = true;
    this.writer.sheetCommitted();
  }

  private buildRow(
    index: number,
    values: readonly (CellSpec | undefined)[],
    options: RowOptions,
  ): RowRecord {
    const row = new Row(this.writer.styles, this.part, index);
    if (options.height !== undefined) row.height = options.height;
    if (options.hidden !== undefined) row.hidden = options.hidden;
    if (options.outlineLevel !== undefined) {
      // The sheet may say how deep its rows go ahead of them, and need not:
      // Excel looks at the rows, and shows the groups of a sheet that says
      // nothing, or too little, all the same (Excel 16.118.1, 2027-01-02).
      checkOutlineLevel(options.outlineLevel);
      row.outlineLevel = options.outlineLevel;
    }
    if (options.style) row.style = options.style;
    const cells = new Map<number, { value: CellValue; style: number }>();
    const rowStyle = this.part.rowStyle(index);
    // Column styles are fixed once the first row is out (the layout is frozen).
    const columnStyles = this.stream ? this.columnStyles : [];
    values.forEach((spec, i) => {
      if (spec === undefined) return;
      const col = i + 1;
      // Inlined splitSpec(): no object per cell.
      const withStyle = isStyledSpec(spec);
      const value = withStyle ? spec.value : (spec as CellInput);
      const style = withStyle ? spec.style : undefined;
      const cellValue = toCellValue(value);
      // The one place a save's own look-over cannot reach: bytes leave
      // sheet by sheet, so there is no moment before the first one at
      // which the whole thing could be refused. A formula with a word
      // against `#REF!` loses that formula in Excel (16.118, macOS,
      // 2026-12-22), so it is turned down where it arrives. The
      // document writer takes the same workbook through
      // `Workbook.write`, which refuses it there and can be told to
      // write it anyway; here there is nothing to tell.
      if (cellValue.kind === 'formula' && keepsRefAddress(cellValue.formula))
        throw new WriteError(
          `a formula cannot keep a reference against \`#REF!\`: ${cellValue.formula}`,
        );
      checkCell(index, col, cellValue);
      const base =
        rowStyle ?? (columnStyles[col] ??= this.part.columnStyle(col));
      cells.set(col, {
        value: cellValue,
        style: style ? changeStyle(this.writer.styles, base, style) : base,
      });
    });
    /** The style a cell the writer fills takes from its row or column. */
    const filled = (col: number) =>
      rowStyle ?? (columnStyles[col] ??= this.part.columnStyle(col));
    for (const { table, left, right, writes } of this.totals.get(index) ?? []) {
      // Excel reads the totals row from the table part, so the row leaves
      // every cell of it out — a column totalling nothing too — and the
      // writer fills in what the part says (as `addTable` does in memory).
      for (const col of cells.keys())
        if (col >= left && col <= right)
          throw new WriteError(
            `${columnName(col)}${index} is in the totals row of table "${table}": Excel reads that cell from the table, so leave it out`,
          );
      for (const { col, value } of writes)
        cells.set(col, { value, style: filled(col) });
    }
    for (const { left, names } of this.headers.get(index) ?? []) {
      names.forEach((name, i) => {
        const col = left + i;
        const cell = cells.get(col);
        if (!cell) {
          cells.set(col, {
            value: { kind: 'string', value: name },
            style: filled(col),
          });
        } else if (cell.value.kind !== 'string' || cell.value.value !== name) {
          throw new WriteError(
            `${columnName(col)}${index} is a table header: it must hold the column name "${name}"`,
          );
        }
      });
    }
    return { attributes: [...this.part.rowAttributes(index)], cells };
  }

  /** The cells the writer fills for the tables added here: header, totals. */
  private *dueCells(): IterableIterator<{
    table: string;
    row: number;
    left: number;
    right: number;
  }> {
    for (const [row, tables] of this.headers)
      for (const { table, left, names } of tables)
        yield { table, row, left, right: left + names.length - 1 };
    for (const [row, tables] of this.totals)
      for (const { table, left, right } of tables)
        yield { table, row, left, right };
  }

  /** Refuses an array formula covering a cell the writer has to fill. */
  private checkArrays(
    ranges: readonly CellRange[],
    due: readonly { table: string; row: number; left: number; right: number }[],
  ): void {
    for (const range of ranges)
      for (const cell of due) {
        if (cell.row < range.top || cell.row > range.bottom) continue;
        if (cell.left > range.right || cell.right < range.left) continue;
        const col = Math.max(cell.left, range.left);
        throw new WriteError(
          `the array formula over ${formatRange(range)} covers ${columnName(col)}${cell.row}, ` +
            `which is written for table "${cell.table}"`,
        );
      }
  }

  /** The rows still to be written for tables added here, lowest first. */
  private dueRows(): number[] {
    return [...new Set([...this.headers.keys(), ...this.totals.keys()])].sort(
      (a, b) => a - b,
    );
  }

  /**
   * Where a row written without a number goes: the first row no table is
   * waiting for, unless this row is the header row due there.
   */
  private nextFreeRow(values: readonly (CellSpec | undefined)[]): number {
    let index = this.lastRow + 1;
    for (;;) {
      const due = this.headers.get(index);
      if (due !== undefined && isHeaderRow(values, due)) return index;
      if (due === undefined && !this.totals.has(index)) return index;
      index++;
    }
  }

  /** Opens the ZIP entry and writes everything that comes before the rows. */
  private start(): void {
    if (this.stream) return;
    this.part.markModified();
    const { header } = this.skeleton();
    this.part.freezeLayout(
      `sheet "${this.name}": columns, sheet defaults, frozen panes, outline settings and fit-to-page must be set before the first row`,
    );
    this.pending = header + this.pending;
    const source = new ReadableStream<Uint8Array>(
      {
        start: (controller) => {
          this.stream = controller;
        },
        pull: () => this.wakeWaiting(),
      },
      new CountQueuingStrategy({ highWaterMark: 1 }),
    );
    this.entry = this.writer.output.addStream(this.partName.slice(1), source, {
      zip64: this.zip64,
    });
    // If the output fails (the consumer cancelled, a ZIP limit was hit), wake a
    // waiting row so the failure surfaces through it instead of hanging.
    this.entry.catch((error: unknown) => {
      this.failure = { error };
      this.wakeWaiting();
    });
  }

  /**
   * The sheet's markup around its rows. What comes after `<sheetData>`
   * (merges, …) can change until the sheet is committed, so the footer is
   * taken at commit.
   */
  private skeleton(): { header: string; footer: string } {
    const empty = this.part.serialize(this.writer.context)!;
    const at = empty.indexOf('<sheetData/>');
    return {
      // <dimension> is optional and cannot be known until the end, so it is left out.
      header: `${empty.slice(0, at).replace(/<dimension[^>]*\/>/, '')}<sheetData>`,
      footer: `</sheetData>${empty.slice(at + '<sheetData/>'.length)}`,
    };
  }

  /** Wakes every row waiting for the output: one of them is not enough. */
  private wakeWaiting(): void {
    for (const resolve of this.waiting.splice(0)) resolve();
  }

  /** Hands buffered text to the ZIP entry, waiting while the consumer is behind. */
  private async flush(wait = true): Promise<void> {
    // Callers flush only with text pending (a full buffer, or the footer).
    this.stream!.enqueue(utf8Encode(this.pending));
    this.pending = '';
    // desiredSize is never null: this stream is never errored, only cancelled
    // by a failing entry, which sets `failure` and wakes the loop.
    while (
      wait &&
      !this.failure &&
      !this.closed &&
      this.stream!.desiredSize! <= 0
    ) {
      await new Promise<void>((resolve) => this.waiting.push(resolve));
    }
    if (this.failure) throw this.failure.error;
  }
}

/** A column handle for a streamed sheet: properties only, no cells. */
class SheetColumn extends Column {
  override cell(): never {
    throw new WriteError(
      'a streamed sheet takes cells through addRow only, not through a column',
    );
  }
}

function isStyledSpec(
  spec: CellSpec,
): spec is { readonly value?: CellInput; readonly style?: StyleInput } {
  return (
    spec !== null &&
    typeof spec === 'object' &&
    !(spec instanceof Date) &&
    !('kind' in spec)
  );
}

/** Whether a row's values in the tables' columns are their names (at least one given). */
function isHeaderRow(
  values: readonly (CellSpec | undefined)[],
  tables: readonly { left: number; names: readonly string[] }[],
): boolean {
  let given = false;
  for (const { left, names } of tables)
    for (let i = 0; i < names.length; i++) {
      const spec = values[left + i - 1];
      if (spec === undefined) continue;
      const value = isStyledSpec(spec) ? spec.value : spec;
      // A string given as text or as a { kind: 'string' } value.
      const text =
        typeof value === 'object' && value?.kind === 'string'
          ? value.value
          : value;
      if (text !== names[i]) return false;
      given = true;
    }
  return given;
}

function columnIndexOf(column: number | string): number {
  if (typeof column === 'number') return column;
  const index = columnIndex(column);
  if (index === undefined) throw new XcellError(`invalid column: ${column}`);
  return index;
}
