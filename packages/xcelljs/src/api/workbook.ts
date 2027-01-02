import type { DocumentProperties, PropertiesPatch } from '../codec/properties';
import type { SheetHandle } from '../codec/spreadsheet';
import type {
  DefinedName,
  WorkbookView,
  WorkbookViewLike,
} from '../codec/workbook';
import type { CsvReadOptions } from '../csv';
import type { DateSystem } from '../model/date';
import type { CellStyle, Font } from '../model/style';
import type { CellValue } from '../model/value';
import type { WriteOptions } from '../validate/rules';
import type { ZipInput, ZipReadLimits } from '../zip';
import type { Patch } from './input';

import { SpreadsheetDocument } from '../codec/spreadsheet';
import { checkExcelName } from '../codec/tables';
import { readCsvRows } from '../csv';
import { checkClosed } from '../model/formula';
import { OpcPackage } from '../opc';
import { XcellError } from '../util/errors';
import { assertXmlText } from '../xml';
import { checkDigitWidth, checkWorkbookViews, mergeFont } from './input';
import { Worksheet } from './worksheet';

export interface ReadOptions {
  /** What an untrusted file may ask for; see {@link ReadLimits}. */
  readonly limits?: Partial<ReadLimits>;
}

/** Safety limits: those of the archive, and of what is read out of it. */
export interface ReadLimits extends ZipReadLimits {
  /**
   * How many cells all the sheets of a workbook may hold together,
   * 16,777,216 unless said otherwise. An empty row counts as one, and
   * a row the file writes twice only as the one that is kept. Only
   * {@link Workbook.read} keeps them, so `WorkbookReader` does not
   * count: it holds one row at a time.
   */
  maxCells: number;
  /**
   * How many rows one sheet may hold, all an Excel sheet has unless said
   * otherwise. The rows the file writes are counted, not how far down
   * they reach. Kept by {@link Workbook.read} only, as `maxCells` is.
   */
  maxRows: number;
  /** How many cells one row may hold, counted and kept in the same way. */
  maxRowCells: number;
}

/**
 * An Excel workbook (.xlsx, .xlsm, .xltx, .xltm).
 *
 * Everything xcelljs does not model is preserved: an unmodified workbook is
 * written back byte-for-byte, and an edited one changes only the parts that
 * had to change.
 */
export class Workbook {
  private readonly worksheets = new Map<SheetHandle, Worksheet>();

  /** Creates an empty workbook. Add a sheet before writing it. */
  constructor();
  /** @internal */
  constructor(document: SpreadsheetDocument);
  constructor(
    /** @internal */
    readonly document: SpreadsheetDocument = SpreadsheetDocument.create(),
  ) {}

  /** Reads a workbook from bytes or a Blob/File. */
  static async read(
    input: ZipInput,
    options: ReadOptions = {},
  ): Promise<Workbook> {
    const pkg = await OpcPackage.open(
      input,
      options.limits ? { limits: options.limits } : {},
    );
    return new Workbook(await SpreadsheetDocument.open(pkg, options.limits));
  }

  /** Worksheets in tab order. Chartsheets and dialog sheets are preserved but not listed. */
  get sheets(): Worksheet[] {
    return this.document.sheets.flatMap((handle) => {
      const sheet = this.wrap(handle);
      return sheet ? [sheet] : [];
    });
  }

  /**
   * The id {@link addSheet} gives the next sheet: past the highest the
   * workbook has. Every sheet the file names holds an id, chart sheets
   * included, so this can be higher than the worksheets alone say.
   */
  get nextSheetId(): number {
    return this.document.nextSheetId;
  }

  /** A worksheet by name (case-insensitive, as in Excel). */
  sheet(name: string): Worksheet | undefined {
    const handle = this.document.sheet(name);
    return handle && this.wrap(handle);
  }

  addSheet(name: string): Worksheet {
    return this.wrap(this.document.addSheet(name))!;
  }

  /**
   * Reads a CSV file into a workbook of one sheet.
   * Bytes are decoded as {@link CsvReadOptions.encoding} says, or as their
   * byte-order mark does; text is taken as it is.
   *
   * Fields become numbers only where that loses nothing
   * ({@link CsvReadOptions.values}); everything else is a string, formulas
   * included, so a CSV holding `=1+1` gives that text and not a formula.
   *
   * A quote that is not closed properly is refused, naming the row it was
   * opened in, because the rows after it would run together into one field.
   *
   * The whole file is held here, and so is the workbook; {@link
   * readCsvStream} reads one a row at a time.
   */
  static readCsv(
    input: Uint8Array | string,
    options: CsvReadOptions = {},
  ): Workbook {
    const wb = new Workbook();
    const sheet = wb.addSheet(options.sheetName ?? 'Sheet1');
    let r = 0;
    const onRow = (row: readonly CellValue[]): void => {
      r++;
      row.forEach((value, c) => {
        if (value.kind !== 'empty') sheet.cell(r, c + 1).value = value;
      });
    };
    readCsvRows(input, options, onRow);
    return wb;
  }

  /**
   * Copies worksheet `name` (case-insensitive) as Excel's Move or Copy
   * does with "move to end": the copy is the last sheet, named `as` or as
   * Excel names a copy (`Data (2)`, `Data (3)`, …, the name cut to fit 31
   * characters). Its formulas name the copy where they named the sheet
   * (`Data!A1` reads `'Data (2)'!A1`), and it gets a copy of the sheet's
   * own defined names (the print area included) and its own copy of each
   * workbook name referring to the sheet, as in Excel. A sheet relating to
   * other parts (embedded objects, ActiveX controls) cannot be copied yet;
   * nothing changes then. Tables, notes, pictures, charts and form controls
   * come along (each control with properties of its own, naming the copy
   * where they named the sheet), linked hyperlinks with their targets, and
   * a copy of a copy counts on (`Data (2)` gives `Data (3)`).
   */
  copySheet(name: string, as?: string): Worksheet {
    const handle = this.document.sheet(name);
    if (!handle) throw new XcellError(`no sheet named "${name}"`);
    return this.wrap(this.document.copySheet(handle, as))!;
  }

  /**
   * Takes a sheet out of the workbook, with the parts only it used and
   * the names that belonged to it; the other names and the window's
   * chosen tab follow the sheets left.
   *
   * Only a sheet nothing points at can go: a formula, a defined name, a
   * rule, a link, a chart or a pivot table naming it refuses the
   * removal and nothing is changed — Excel leaves `#REF!` behind, which
   * xcelljs does not write yet (apps/docs/migration.md). A workbook needs a
   * sheet, so the last one cannot go either.
   */
  removeSheet(name: string): void {
    const handle = this.document.sheet(name);
    if (!handle) throw new XcellError(`no sheet named "${name}"`);
    this.document.removeSheet(handle);
  }

  /**
   * Puts worksheet `name` (case-insensitive) at `to`, counting from 0 as
   * {@link sheets} does; the others keep their order. What belongs to a
   * sheet goes with it, and the sheet a window opens on stays that one.
   *
   * A reference spanning sheets (`First:Last!A1`) reads the sheets that
   * stand between the two, as in Excel. A move that would put its last
   * sheet before its first is refused and nothing is changed.
   */
  moveSheet(name: string, to: number): void {
    const handle = this.document.sheet(name);
    if (!handle) throw new XcellError(`no sheet named "${name}"`);
    // A window saying nothing opens on the first sheet, and Excel writes
    // that sheet as picked. Once another comes first, the window has to
    // say so: Excel would open the two picked together, and what is typed
    // into the one would go into both.
    const first = this.document.sheets[0]!;
    this.document.moveSheet(handle, to);
    const activeTab = this.document.sheets.indexOf(first);
    if (activeTab === 0) return;
    if (!this.wrap(first)?.views.some((view) => view.selected)) return;
    const { workbook } = this.document;
    const views: readonly WorkbookViewLike[] =
      workbook.views.length === 0 ? [{}] : workbook.views;
    workbook.setViews(
      views.map((view) => ({
        ...view,
        activeTab: view.activeTab ?? activeTab,
      })),
    );
  }

  /**
   * What the workbook says about itself (`docProps/core.xml`): who wrote
   * it, what it is called, when it was made, changed and printed. Excel
   * shows these in File ▸ Properties.
   *
   * Assigning sets the fields named and leaves the rest as they are;
   * `null` takes one out. Nothing is written until a field is set — a
   * workbook nobody told anything about carries no properties part.
   */
  get properties(): DocumentProperties {
    return this.document.properties;
  }

  set properties(patch: PropertiesPatch) {
    this.document.setProperties(patch);
  }

  /**
   * The windows the workbook opens in (`<bookViews>`): where each sits on
   * screen, which tab it has picked, and what it draws. Excel writes one.
   *
   * Assigning says the whole list: a window already there is changed where
   * it stands, keeping whatever else that element holds, and a field left
   * out is written as the file's own default. An empty list takes the
   * windows off, which Excel reads as "put the window where you like".
   */
  get views(): readonly WorkbookView[] {
    return this.document.workbook.views;
  }

  set views(views: readonly WorkbookViewLike[]) {
    const checked = checkWorkbookViews(views, this.document.workbook.views);
    // A sheet's view says which of these windows it is for, so taking a
    // window away would leave one of them a view of nothing: Excel then
    // puts the file right as it opens it, which leaves it changed before
    // anybody has touched it (16.115 measured, `saved=false`).
    const windows = Math.max(1, checked.length);
    for (const sheet of this.sheets)
      for (const [at, view] of sheet.views.entries())
        if (view.workbookView >= windows)
          throw new XcellError(
            `cannot open in ${windows} window${windows === 1 ? '' : 's'}: ` +
              `view ${at} of ${sheet.name} is of window ${view.workbookView}`,
          );
    this.document.workbook.setViews(checked);
  }

  /**
   * The names the workbook gives formulas (`<definedNames>`): what each
   * name stands for, the sheet it belongs to (or nothing, for the whole
   * workbook) and whether Excel's Name Manager hides it. Excel's own
   * `_xlnm.` names are not here — the print area, the print titles and
   * the autofilter keep those themselves.
   */
  get names(): readonly DefinedName[] {
    return this.document.workbook.definedNameList;
  }

  /**
   * Gives a name a formula, as Excel's Name Manager does. The formula is
   * written as it is given, without a leading `=`: `'Data'!$A$1`,
   * `Data!$A$1:$B$2,Data!$D$1`, `0.07`. xcelljs reads no more of it than
   * whether its quotes, brackets and parentheses are closed.
   *
   * A name belongs to one sheet when `sheet` names one, and to the whole
   * workbook otherwise; the two are different names, as they are in
   * Excel. Setting a name the workbook already has at that place changes
   * it where it stands.
   */
  setName(
    name: string,
    formula: string,
    options: { sheet?: string; hidden?: boolean } = {},
  ): void {
    const { sheet, hidden } = options;
    this.checkName(name, sheet);
    const written = this.checkFormula(formula, name);
    this.document.workbook.setDefinedName(name, sheet, written, hidden);
  }

  /**
   * Says whether a formula may stand behind a name, throwing if not,
   * and gives it back as the file holds it: without the `=` Excel's box
   * shows. {@link setName} asks this too.
   */
  checkFormula(formula: string, name = 'a name'): string {
    if (typeof formula !== 'string')
      throw new TypeError('a name’s formula must be a string');
    // A file holds the formula without the `=` Excel's box shows.
    const written = formula.startsWith('=') ? formula.slice(1) : formula;
    if (written.trim() === '')
      throw new XcellError(
        `the name "${name}" needs a formula, like 'Data'!$A$1`,
      );
    assertXmlText(written);
    checkClosed(written);
    return written;
  }

  /**
   * Says whether a name may be given a formula here, throwing if not:
   * the name's own spelling, the sheet it would belong to, and the
   * tables it may not take the name of. {@link setName} asks this first,
   * and so may a caller setting several names at once.
   */
  checkName(name: string, sheet?: string): void {
    checkExcelName(name, 'a defined name');
    if (sheet !== undefined && !this.document.sheet(sheet))
      throw new XcellError(`no sheet named "${sheet}"`);
    // Tables and names share one namespace in formulas, and a table's
    // name is the workbook's whichever sheet holds it.
    if (this.document.tableNames().has(name.toLowerCase()))
      throw new XcellError(
        `"${name}" is a table's name; a defined name may not take it too`,
      );
  }

  /**
   * Takes a name out, by the sheet it belongs to. A name that is not
   * there is nothing to take out, and nothing is written.
   */
  removeName(name: string, sheet?: string): void {
    if (typeof name !== 'string')
      throw new TypeError('a name must be a string');
    if (
      !this.names.some(
        (held) =>
          held.name.toLowerCase() === name.toLowerCase() &&
          held.sheet === sheet,
      )
    )
      return;
    this.document.workbook.setDefinedName(name, sheet, undefined);
  }

  get dateSystem(): DateSystem {
    return this.document.workbook.dateSystem;
  }

  /**
   * Counts dates from 1900 or from 1904 (`workbookPr@date1904`). A file
   * holds a date as the number of days since that start, so changing it
   * would move every date already written by four years: it is refused
   * while the workbook holds one, and a workbook with dates is built the
   * other way round — say this first, then write them.
   */
  set dateSystem(system: DateSystem) {
    if (system !== 1900 && system !== 1904)
      throw new XcellError(
        `dates count from 1900 or 1904, not ${String(system)}`,
      );
    if (system === this.dateSystem) return;
    for (const sheet of this.sheets)
      for (const cell of sheet.cells()) {
        const value = cell.value;
        const holds =
          value.kind === 'date' ||
          (value.kind === 'formula' && value.result?.kind === 'date');
        if (holds)
          throw new XcellError(
            `cannot count dates from ${system} any more: ${sheet.name}!${cell.address} holds a date, ` +
              'and the file counts a date from the start the workbook names',
          );
      }
    this.document.workbook.setDateSystem(system);
  }

  /**
   * Whether Excel recalculates every formula as it opens the file
   * (`calcPr@fullCalcOnLoad`). xcelljs never calculates, so it turns this
   * on by itself when a changed value could have made a cached result
   * stale; saying `false` does not undo that.
   */
  get fullCalcOnLoad(): boolean {
    return this.document.workbook.fullCalcOnLoad;
  }

  set fullCalcOnLoad(on: boolean) {
    this.document.workbook.setFullCalculation(on);
  }

  /**
   * The default font: the Normal style's font, used by every cell without a
   * font of its own. Assigning merges field by field, like a cell's font.
   * Column widths are measured in this font's digit width, so changing it
   * changes how wide existing columns look; row heights are not recomputed.
   */
  /**
   * The style a cell with no format of its own shows: the first entry of
   * `cellXfs`, which every such cell points at. Reading it is how to tell
   * what a cell adds to the workbook's own defaults.
   */
  get defaultStyle(): CellStyle {
    return this.document.styles.resolve(0);
  }

  get defaultFont(): Font {
    return this.document.styles.defaultFont;
  }

  set defaultFont(font: Patch<Font>) {
    this.document.styles.setDefaultFont(
      mergeFont(this.document.styles.defaultFont, font),
    );
  }

  /**
   * How wide a digit of the default font is drawn, in pixels: the unit column
   * widths are counted in ({@link Column.characters}). It is not in the file,
   * because it depends on the reader's screen as well as the font, so this is
   * a setting; it defaults to the 7 pixels Calibri 11 is drawn at on a 96 DPI
   * screen, which is what ECMA-376 works its own example with.
   */
  get digitWidth(): number {
    return this.document.styles.digitWidth;
  }

  set digitWidth(pixels: number) {
    checkDigitWidth(pixels);
    this.document.styles.digitWidth = pixels;
  }

  /**
   * @internal Which built-in number format a date with a time of day is
   * given where its cell has none (`22`, the date and the time).
   */
  set dateTimeFormat(id: number) {
    this.document.styles.dateTimeFormat = id;
  }

  /** Whether anything changed since the workbook was read. */
  /**
   * The parts of the package, in the order it holds them. A reader meets
   * them in this order, which is how one numbers what it finds — the
   * pictures of `xl/media`, say, whose names need not be in step with it.
   */
  get partNames(): string[] {
    return this.document.partNames;
  }

  /**
   * Whether the workbook holds that part, or is about to write it: a
   * picture added a moment ago is not in the package yet.
   */
  holdsPart(partName: string): boolean {
    return this.document.holdsPart(partName);
  }

  /**
   * The bytes of a part the package holds, by its name as
   * {@link partNames} spells it, or `undefined` for a part it does not
   * hold. The bytes are the package's own — a picture, a theme, anything
   * the file carries — and come back as they are stored, whether or not
   * anything here understands them. A part this workbook is only about
   * to write is not in the package yet, so it has none to give. The
   * bytes are a copy: writing over them changes nothing stored.
   */
  async partData(partName: string): Promise<Uint8Array | undefined> {
    return this.document.partData(partName);
  }

  get isModified(): boolean {
    return this.document.isModified;
  }

  /**
   * Serializes the workbook. Throws instead of writing a file Excel
   * would have to repair.
   *
   * Four of the five patterns this looks for cannot be made through
   * the API at all — the core turns them down, or tidies them, as the
   * edit is made (measured 2026-12-22). What reaches this is a
   * workbook **read from somebody else's file**: everything xcelljs
   * does not model is carried through untouched, the broken parts
   * with it. {@link WriteOptions.check} says what to do about that —
   * by default it refuses, and names the rule to skip to write it
   * anyway; `'fix'` puts right what has one right answer.
   *
   * The fifth, a formula with a reference against `#REF!`, is refused
   * here like the rest. {@link WorkbookWriter} refuses it where the row
   * is given, because it puts bytes out sheet by sheet and has no
   * moment like this one.
   */
  async write(options: WriteOptions = {}): Promise<Uint8Array<ArrayBuffer>> {
    return this.document.write(options);
  }

  private wrap(handle: SheetHandle): Worksheet | undefined {
    if (!handle.worksheet) return undefined;
    let sheet = this.worksheets.get(handle);
    if (!sheet) {
      sheet = new Worksheet(this, handle, handle.worksheet);
      this.worksheets.set(handle, sheet);
    }
    return sheet;
  }
}
