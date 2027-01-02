import type { PageBreak, PageBreakInput } from '../codec/breaks';
import type { CfExtensionRule } from '../codec/cf-extensions';
import type { ExtendedRule } from '../codec/conditional-formats';
import type { Hyperlink } from '../codec/hyperlinks';
import type { Freeze, SheetView } from '../codec/sheet-views';
import type { SheetHandle } from '../codec/spreadsheet';
import type { TableModel } from '../codec/tables';
import type { SheetState } from '../codec/workbook';
import type { SharedAnchor, WorksheetPart } from '../codec/worksheet';
import type { CsvWriteOptions } from '../csv';
import type { Color } from '../model/style';
import type { CellValue, FormulaValue } from '../model/value';
import type {
  ConditionalFormat,
  ConditionalFormatEntry,
} from './conditional-format';
import type { ImageEntry, ImageInput } from './image';
import type { NoteEntry } from './note';
import type {
  HeaderFooter,
  HeaderFooterInput,
  PageSetup,
  PageSetupInput,
  SheetNames,
} from './page-setup';
import type { ProtectOptions, SheetProtection } from './protection';
import type { DataValidation, DataValidationEntry } from './validation';
import type { Workbook } from './workbook';

import {
  checkPageBreaks,
  readBreaks,
  unreadableBreaks,
  writeBreaks,
} from '../codec/breaks';
import { addCfExtensions } from '../codec/cf-extensions';
import { imageInfo } from '../codec/image-info';
import {
  readAutoFilter,
  readOutlineSummary,
  readTabColor,
} from '../codec/sheet-settings';
import {
  frozenOf,
  frozenViews,
  readSheetViews,
  writeSheetViews,
} from '../codec/sheet-views';
import { withoutTable } from '../codec/tables';
import { filterButtons } from '../codec/tables';
import { quoteSheetName } from '../codec/workbook';
import { writeCsvBytes, writeCsvText } from '../csv';
import {
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  formatAddress,
  formatRange,
  parseAddress,
} from '../model/address';
import { maxColumnWidth } from '../model/units';
import { EMPTY } from '../model/value';
import { relativeTarget, resolveTarget } from '../opc';
import { WriteError, XcellError } from '../util/errors';
import { Cell } from './cell';
import { Column } from './column';
import {
  addConditionalFormats,
  readConditionalFormats,
} from './conditional-format';
import { planImage, readImages } from './image';
import {
  type CellInput,
  type FreezeInput,
  type SheetViewLike,
  checkFreeze,
  checkOutlineLevel,
  checkSheetViews,
  checkSize,
  rangeOf,
  setAutoFilter,
  setOutlineSummary,
  setTabColor,
  toCellValue,
} from './input';
import { readNotes } from './note';
import {
  readHeaderFooter,
  readPageSetup,
  writeHeaderFooterInput,
  writePageSetup,
} from './page-setup';
import { protect, readProtection, unprotect } from './protection';
import { Row, checkDescent, setDefaultRowHeight } from './row';
import {
  type TableEntry,
  type TableInput,
  type TableStyleInput,
  type TableTotalInput,
  checkOutsideTables,
  planHeaderRow,
  planResize,
  planStyle,
  planTable,
  planTotal,
  planTotalsRow,
  readTables,
} from './table';
import {
  readHyperlinks,
  readValidations,
  readableRanges,
  toRanges,
  toRule,
} from './validation';

/**
 * The most fields a CSV is made of in one piece. One cell in the last
 * corner of a sheet makes a file of 2 KB one of 17 thousand million, and
 * a string of V8's ends at 2^29 characters.
 */
const MAX_CSV_FIELDS = 2 ** 28;

export class Worksheet {
  /** @internal */
  constructor(
    private readonly workbook: Workbook,
    private readonly handle: SheetHandle,
    private readonly part: WorksheetPart,
  ) {
    part.noteContext ??= workbook.document.noteContext(handle);
    part.drawingContext ??= workbook.document.drawingContext(handle);
  }

  get name(): string {
    return this.handle.entry.name;
  }

  /**
   * Calls the sheet something else, and points at it everything that
   * named it: the formulas of every sheet, their data validations,
   * conditional formats and links into the workbook, the defined names
   * (the print area and the print titles among them) and the charts.
   * The sheet keeps its place, so the tab the window has chosen and
   * every name's sheet stay as they were.
   *
   * Refused, changing nothing, when another sheet is called that
   * (Excel tells sheet names apart without case), when the name breaks
   * Excel's rules, or when something names the sheet that xcelljs does
   * not rewrite (see apps/docs/migration.md).
   */
  set name(to: string) {
    this.workbook.document.renameSheet(this.handle, to);
  }

  /**
   * The sheet's own id (`sheetId` in `workbook.xml`), which Excel keeps for
   * the life of the sheet. It is not the tab position: deleting a sheet
   * leaves a gap, so a workbook's ids need not start at 1 or be in order.
   */
  get id(): number {
    return this.handle.entry.sheetId;
  }

  /**
   * Whether the sheet has a tab: `'visible'`, `'hidden'`, or `'veryHidden'`,
   * which Excel leaves out of its Unhide list. Everything else about a
   * hidden sheet is as it was, and formulas go on reading it.
   *
   * A workbook needs a sheet that is shown, which is checked as it is
   * written, so sheets may be hidden in any order. Where a window has a
   * sheet hidden here picked, the file is written picking the nearest one
   * that is shown, as Excel would show the hidden one again.
   */
  get state(): SheetState {
    return this.handle.entry.state;
  }

  set state(state: SheetState) {
    this.workbook.document.setSheetState(this.handle, state);
  }

  /** A cell by address (`'B3'`) or by 1-based row and column. */
  cell(address: string): Cell;
  cell(row: number, col: number): Cell;
  cell(rowOrAddress: number | string, col?: number): Cell {
    if (typeof rowOrAddress === 'string') {
      const address = parseAddress(rowOrAddress);
      if (!address)
        throw new XcellError(`invalid cell address: ${rowOrAddress}`);
      return new Cell(
        this.workbook.document.styles,
        this.part,
        address.row,
        address.col,
      );
    }
    if (col === undefined)
      throw new XcellError('cell(row, col) needs a column');
    // Range checks happen on write so reading an out-of-range cell is harmless.
    return new Cell(
      this.workbook.document.styles,
      this.part,
      rowOrAddress,
      col,
    );
  }

  /** Every cell that has a value or a style, row by row, left to right. */
  *cells(): IterableIterator<Cell> {
    for (const row of [...this.part.rows.keys()].sort((a, b) => a - b)) {
      for (const col of [...this.part.rows.get(row)!.cells.keys()].sort(
        (a, b) => a - b,
      )) {
        yield new Cell(this.workbook.document.styles, this.part, row, col);
      }
    }
  }

  /**
   * The column numbers the sheet stores a cell for in one row, in order. As
   * with {@link cells}, a cell is stored because it holds a value **or** a
   * style of its own, so an empty cell carrying only a border is here.
   */
  rowCells(row: number): number[] {
    const record = this.part.rows.get(row);
    return record === undefined
      ? []
      : [...record.cells.keys()].sort((a, b) => a - b);
  }

  /** Whether the sheet stores a cell at this row and column. */
  hasCell(row: number, col: number): boolean {
    return this.part.cell(row, col) !== undefined;
  }

  /**
   * Whether the sheet stores a row. As with {@link rowNumbers}, a row is
   * stored because it holds a cell **or** properties of its own, so a row
   * given only a height is here and an untouched one is not.
   */
  hasRow(row: number): boolean {
    return this.part.rows.has(row);
  }

  /**
   * The row numbers the sheet stores, in order. A row counts when it holds
   * a cell **or** only properties of its own — a height, a hidden flag, an
   * outline level — which {@link dimension} does not see, since that is
   * the range the cells span.
   */
  rowNumbers(): number[] {
    return [...this.part.rows.keys()].sort((a, b) => a - b);
  }

  /**
   * The last row the sheet stores, or 0 where it stores none. The same
   * rows {@link rowNumbers} lists, without the list: this does not walk
   * the sheet, so it can be asked before every row that is added.
   */
  lastRowNumber(): number {
    return this.part.rows.last;
  }

  /**
   * The column ranges the sheet stores, in file order: one per `<col>`
   * element, each covering the columns from `min` to `max`. As with
   * {@link rowNumbers}, a column is here because the file gives it
   * properties, whether or not any cell sits in it.
   */
  columnRanges(): { readonly min: number; readonly max: number }[] {
    return this.part.columns.ranges.map(({ min, max }) => ({ min, max }));
  }

  /** The range spanning every stored cell (`A1:D20`), or `undefined` for an empty sheet. */
  get dimension(): string | undefined {
    const used = this.part.usedRange();
    return used && formatRange(used);
  }

  /**
   * Every row up to the last one holding a cell, as values, each row as
   * wide as the last column holding one. It starts at A1, not at the used
   * range's corner, so a field keeps the row and column it sits on: that
   * is what reading a CSV gives it. An empty sheet gives nothing. A row
   * with no cell is said as its width.
   */
  private *valueRows(): Generator<readonly CellValue[] | number> {
    const used = this.part.usedRange();
    if (!used) return;
    const { right, bottom } = used;
    if (right * bottom > MAX_CSV_FIELDS)
      throw new XcellError(
        `the sheet's cells reach ${formatAddress({ row: bottom, col: right })}, which is ${right * bottom} CSV fields; ` +
          `xcelljs makes a CSV of up to ${MAX_CSV_FIELDS} in one piece, and CsvWriter one of any size`,
      );
    for (let r = 1; r <= bottom; r++) {
      const cells = this.part.rows.get(r)?.cells;
      if (!cells?.size) {
        yield right;
        continue;
      }
      const row = new Array<CellValue>(right).fill(EMPTY);
      for (const [col, { value }] of cells) row[col - 1] = value;
      yield row;
    }
  }

  /**
   * The sheet's used range as CSV text. Values are
   * written as the file holds them, a formula as its cached result; dates
   * keep the spelling Excel reads back as a date.
   */
  toCsvText(options: CsvWriteOptions = {}): string {
    return writeCsvText(this.valueRows(), options);
  }

  /**
   * The sheet's used range as the bytes of a CSV file: {@link toCsvText}
   * encoded, with a byte-order mark unless told otherwise.
   */
  toCsv(options: CsvWriteOptions = {}): Uint8Array<ArrayBuffer> {
    return writeCsvBytes(this.valueRows(), options);
  }

  /**
   * How many edits the sheet has taken: cells, rows, columns and merges.
   * It only grows, so whatever is worked out from the sheet — where the
   * cells are, how far the rows reach — can be kept beside the number it
   * was read at and thrown away once the sheet says a later one. It
   * counts edits, not changes: writing a cell the value it already holds
   * counts. A write the sheet turns down does not: it never happened.
   */
  get edits(): number {
    return this.part.edits;
  }

  /**
   * @internal How often rows, columns or blocks of cells have moved, so that
   * what was read at a cell can tell whether that cell is there still.
   */
  get moves(): number {
    return this.part.moves;
  }

  /** Merged ranges (`'A1:C2'`), in file order. */
  get merges(): string[] {
    return readableRanges(this.part.merges.refs);
  }

  /**
   * Every hyperlink with the cell or range it is on, in file order. A link
   * over a range covers every cell in it, and those cells cannot be given
   * a link of their own.
   */
  get hyperlinks(): (Hyperlink & { readonly ref: string })[] {
    return readHyperlinks(this.part);
  }

  /**
   * Merges a range (`'A1:C2'`). Values in cells other than the top-left one
   * stay in the file; Excel shows only the top-left cell. Ranges that overlap
   * a merged range are refused, because Excel would drop them, and so are
   * single cells, which would merge nothing.
   */
  merge(range: string): void {
    const parsed = rangeOf(range);
    checkOutsideTables(this.part, parsed, 'a merge');
    this.part.merges.add(parsed);
  }

  /**
   * Lets the cells of `range` read the formula held at `anchor`, each
   * from where it is — the shared formula Excel's fill writes
   * (`<f t="shared">`): one cell holds the text and the others say which
   * group they belong to, so the file stays small and Excel moves the
   * references for them.
   *
   * The anchor may be outside `range` or inside it (where it is skipped,
   * since it already holds the text). Every other cell must be below and
   * to the right of the anchor. `results` gives the cells of `range`, in
   * row-major order, the value Excel last computed there — xcelljs does
   * not calculate — and the anchor's own entry is ignored. Nothing
   * changes unless every cell can be written.
   */
  /**
   * @internal Tells the sheet where a shared formula group's text was,
   * by the group's `si`, for a read that hands its rows over as it goes:
   * the cell holding the text is out of the sheet by the time the cells
   * below it are asked what they read, so without this they read as
   * nothing. An ordinary sheet holds its own anchors and needs none.
   */
  set sharedTold(
    told: ((index: number) => SharedAnchor | undefined) | undefined,
  ) {
    this.part.sharedTold = told;
  }

  shareFormula(
    anchor: string,
    range: string,
    results?: readonly CellInput[],
  ): void {
    const at = parseAddress(anchor);
    if (!at) throw new XcellError(`invalid address: ${anchor}`);
    const box = rangeOf(range);
    const cells: {
      row: number;
      col: number;
      result?: Exclude<CellValue, FormulaValue>;
    }[] = [];
    let n = 0;
    for (let row = box.top; row <= box.bottom; row++)
      for (let col = box.left; col <= box.right; col++) {
        const given = results?.[n++];
        const result = given === undefined ? undefined : toCellValue(given);
        if (result?.kind === 'formula')
          throw new XcellError(
            'a shared formula cell takes a result, not another formula',
          );
        cells.push({
          row,
          col,
          ...(result === undefined || result.kind === 'empty'
            ? {}
            : { result }),
        });
      }
    this.part.shareFormula({ row: at.row, col: at.col }, cells);
  }

  /** Unmerges exactly this range. Returns whether it was merged. */
  unmerge(range: string): boolean {
    return this.part.merges.remove(rangeOf(range));
  }

  /**
   * Changes a merged range's edges. `from` must name a merged range
   * exactly; the merge keeps its place in the file and anything else it
   * carries, so a block can grow or shrink without the file losing the
   * element it was written as. Returns whether `from` was merged, and
   * refuses the same ranges {@link merge} refuses.
   */
  resizeMerge(from: string, to: string): boolean {
    const parsed = rangeOf(to);
    checkOutsideTables(this.part, parsed, 'a merge');
    return this.part.merges.resize(rangeOf(from), parsed);
  }

  /**
   * Rows and columns kept in view while the rest scrolls (`{ rows: 1 }`
   * freezes the top row), or `undefined` when nothing is frozen. Setting
   * `undefined` (or zero rows and columns) unfreezes. Only the first sheet
   * view's pane and selections change.
   */
  get frozen(): Freeze | undefined {
    return frozenOf(this.views);
  }

  set frozen(freeze: FreezeInput | undefined) {
    const views = frozenViews(this.views, checkFreeze(freeze));
    if (views !== undefined) this.views = views;
  }

  /**
   * Every view of the sheet (`<sheetViews>`), in file order: one per
   * window the workbook opens in, each saying what is frozen or split,
   * where the sheet is scrolled to, its zoom and what is drawn. A sheet
   * Excel wrote has one; a sheet may have none.
   */
  get views(): SheetView[] {
    return readSheetViews(this.part.section('sheetViews'), this.part.ns);
  }

  /**
   * Says what the sheet's views say. A view it already has is edited
   * where it stands, so anything xcelljs does not model stays with it;
   * further views are added and the ones past the end go. What a view
   * leaves out is written as the file's own default — the whole view is
   * being said, not patched.
   */
  set views(views: readonly SheetViewLike[]) {
    const held = this.views;
    const windows = this.workbook.document.workbook.windows;
    this.part.replaceSection(
      'sheetViews',
      writeSheetViews(
        this.part.section('sheetViews'),
        this.part.ns,
        checkSheetViews(views, held, windows),
      ),
    );
  }

  /**
   * The range with filter buttons (`'A1:D20'`), or `undefined`. A new range
   * starts without filter criteria; `undefined` removes the autofilter.
   */
  get autoFilter(): string | undefined {
    return readAutoFilter(this.part.section('autoFilter'));
  }

  set autoFilter(range: string | undefined) {
    // Removing a filter that is not there changes nothing (and rewrites nothing).
    if (range === undefined && this.part.section('autoFilter') === undefined)
      return;
    const parsed = setAutoFilter(this.part, range);
    const workbook = this.workbook.document.workbook;
    workbook.setFilterDatabase(
      workbook.sheets.indexOf(this.handle.entry),
      parsed,
    );
  }

  /** Whether group (outline) summary rows sit below their detail rows (default `true`). */
  get summaryRowsBelow(): boolean {
    return readOutlineSummary(this.part.section('sheetPr'), this.part.ns).below;
  }

  set summaryRowsBelow(below: boolean) {
    setOutlineSummary(this.part, { below });
  }

  /** Whether group summary columns sit right of their detail columns (default `true`). */
  get summaryColumnsRight(): boolean {
    return readOutlineSummary(this.part.section('sheetPr'), this.part.ns).right;
  }

  set summaryColumnsRight(right: boolean) {
    setOutlineSummary(this.part, { right });
  }

  /**
   * How deep the sheet's row groups go (`sheetFormatPr/@outlineLevelRow`).
   * Reading it gives the number said outright, if any; otherwise the
   * deepest level the rows are in once any group has moved, and what the
   * file itself said until then. Setting it writes that number instead,
   * which is what a sheet built row by row needs before its rows exist.
   * The attribute is only a summary: Excel showed the same groups whether
   * the sheet said `2` or said nothing (16.115.2 measured, 2026-12-03).
   */
  get rowOutlineLevel(): number {
    return this.part.outlineLevel('row');
  }

  set rowOutlineLevel(level: number) {
    checkOutlineLevel(level);
    this.part.declareOutlineLevel('row', level);
  }

  /** @internal The depth said outright, 0 where none is; see {@link rowOutlineLevel}. */
  saidOutlineLevel(axis: 'row' | 'column'): number {
    return this.part.saidOutlineLevel(axis);
  }

  /** How deep the sheet's column groups go; see {@link rowOutlineLevel}. */
  get columnOutlineLevel(): number {
    return this.part.outlineLevel('column');
  }

  set columnOutlineLevel(level: number) {
    checkOutlineLevel(level);
    this.part.declareOutlineLevel('column', level);
  }

  /**
   * The colour Excel paints the sheet's tab (`<sheetPr><tabColor>`), or
   * `undefined` where the sheet names none and Excel picks its own.
   */
  get tabColor(): Color | undefined {
    return readTabColor(this.part.section('sheetPr'), this.part.ns);
  }

  set tabColor(color: Color | undefined) {
    setTabColor(this.part, color);
  }

  /** Data validation rules with the ranges they apply to, in file order. */
  get dataValidations(): DataValidationEntry[] {
    return readValidations(this.part);
  }

  /**
   * Adds a data validation rule over one or more ranges (`'B2:B100'`,
   * `['A1:A9', 'C1']`). The ranges may not overlap each other or another
   * rule: Excel applies one rule per cell (remove the old one first).
   * Relative references in formulas (`'ISEVEN(B2)'`) count from the top-left
   * corner of all the ranges together (their smallest row and column), as
   * Excel reads them.
   */
  addDataValidation(
    ranges: string | readonly string[],
    rule: DataValidation,
  ): void {
    const parsed = toRanges(ranges);
    this.part.validations.add(parsed, toRule(rule, this.workbook.dateSystem));
  }

  /**
   * Makes `rule` the validation over `ranges`, in place of any rule over
   * those cells — the one call for "this is the rule here now", where
   * {@link addDataValidation} refuses to overlap. Either all of it
   * happens or none of it does.
   */
  setDataValidation(
    ranges: string | readonly string[],
    rule: DataValidation,
  ): void {
    const parsed = toRanges(ranges);
    this.part.validations.replace(
      parsed,
      toRule(rule, this.workbook.dateSystem),
    );
  }

  /**
   * Checks a rule without applying it: throws exactly what {@link
   * addDataValidation} would throw for it, and changes nothing. Useful
   * before replacing a rule, so that a refused one leaves the old in
   * place.
   */
  checkDataValidation(rule: DataValidation): void {
    toRule(rule, this.workbook.dateSystem);
  }

  /**
   * Removes data validation from the cells of `range`; rules over other
   * cells too keep those. Returns whether anything changed.
   */
  removeDataValidation(range: string): boolean {
    return this.part.validations.remove(rangeOf(range));
  }

  /**
   * Removes data validation from the cells of every range, all of it or
   * none of it: where one range cannot be taken away (see {@link
   * removeDataValidation}), every rule is left as it was, down to the
   * parts of them xcelljs only passes through. Returns whether anything
   * changed.
   */
  removeDataValidations(ranges: readonly string[]): boolean {
    return this.part.validations.removeAll(toRanges(ranges));
  }

  /**
   * Inserts `count` empty rows before row `at`, as Excel's Insert does:
   * cells and row properties below move down, and formulas on every sheet,
   * merges, the autofilter, defined names, hyperlinks, data validations,
   * conditional formats, tables, notes and pictures (with charts and shapes)
   * follow. Unlike Excel, the new
   * rows do not take the row above's formatting. Refused, changing
   * nothing, when something that cannot follow yet is in the way (named in
   * the error) or a cell would be pushed past the last row.
   */
  insertRows(at: number, count = 1): void {
    checkRows(at, count, false);
    this.workbook.document.shiftAxis(this.handle, { axis: 'row', at, count });
  }

  /**
   * Deletes `count` rows from row `at` on, as Excel's Delete does: rows
   * below move up, references to deleted cells become `#REF!`, ranges
   * shrink. Refused like {@link insertRows}.
   */
  deleteRows(at: number, count = 1): void {
    checkRows(at, count, true);
    this.workbook.document.shiftAxis(this.handle, {
      axis: 'row',
      at,
      count: -count,
    });
  }

  /**
   * Inserts `count` empty columns before column `at` (a number, `3`, or
   * letters, `'C'`), as Excel's Insert does: cells and column properties to
   * the right move right, and everything {@link insertRows} moves follows.
   * Unlike Excel, the new columns do not take the left column's width or
   * formatting. Inside a table, the new columns are table columns named
   * `Column1`, … (their header cells hold the names). Refused, changing
   * nothing, like {@link insertRows}.
   */
  insertColumns(at: number | string, count = 1): void {
    const col = columnOf(at);
    checkColumns(col, count, false);
    this.workbook.document.shiftAxis(this.handle, {
      axis: 'col',
      at: col,
      count,
    });
  }

  /**
   * Deletes `count` columns from column `at` (a number or letters) on, as
   * Excel's Delete does: columns to the right move left, references to
   * deleted cells become `#REF!`, ranges shrink. Deleted table columns
   * leave their table, and structured references to them (`T[b]`) become
   * `#REF!` too. Refused like {@link insertColumns}.
   */
  deleteColumns(at: number | string, count = 1): void {
    const col = columnOf(at);
    checkColumns(col, count, true);
    this.workbook.document.shiftAxis(this.handle, {
      axis: 'col',
      at: col,
      count: -count,
    });
  }

  /**
   * Inserts copies of rows `from` to `from + count - 1` before row `at`, as
   * Excel's Insert Copied Cells does: the insert moves everything
   * {@link insertRows} moves, then the copies take the rows' cells, styles,
   * merges and properties (height, hidden, outline level), and their
   * formulas read from the new place (`=A5` copied four rows down reads
   * `=A9`; `$A$5` stays; a reference moved off the sheet becomes `#REF!`).
   * The originals move too when `at` is above them. Refused, changing
   * nothing, when the insert is, when `at` falls inside the copied rows
   * (Excel refuses too), or when the rows hold what copying does not carry
   * yet: hyperlinks, data validations, conditional formats, tables, notes,
   * pictures, charts or shapes, a pivot table (Excel makes the copies a
   * pivot table of their own), the autofilter, part of a merge or array
   * formula; or when the copies would land inside a table, a merge, a
   * range of data validations or conditional formats, or a chart's
   * reference, that the insert would grow over them.
   */
  insertCopiedRows(at: number, from: number, count = 1): void {
    checkRows(from, count, true);
    checkRows(at, count, false);
    checkCopyTarget(at, from, count, MAX_ROWS, 'rows');
    this.workbook.document.copyAxis(
      this.handle,
      { axis: 'row', at, count },
      from,
    );
  }

  /**
   * Inserts copies of columns `from` to `from + count - 1` (numbers or
   * letters) before column `at`, as {@link insertCopiedRows} does for rows.
   * The copies take the columns' widths, styles and outline levels, but
   * not their hidden state: a hidden column's copy is shown at the default
   * width (as in Excel). A column stored zero-wide is hidden too, so its copy
   * is shown as well. Refused like {@link insertCopiedRows}.
   */
  insertCopiedColumns(
    at: number | string,
    from: number | string,
    count = 1,
  ): void {
    const col = columnOf(at);
    const source = columnOf(from);
    checkColumns(source, count, true);
    checkColumns(col, count, false);
    checkCopyTarget(col, source, count, MAX_COLUMNS, 'columns');
    this.workbook.document.copyAxis(
      this.handle,
      { axis: 'col', at: col, count },
      source,
    );
  }

  /** The sheet's notes with their cells, in file order (see {@link Cell.note}). */
  get notes(): NoteEntry[] {
    return readNotes(this.part);
  }

  /**
   * The sheet's pictures, in drawing order, including those inside groups,
   * whose anchor gives the group's own and their place in it (charts and
   * shapes are not listed).
   */
  get images(): ImageEntry[] {
    return readImages(this.part);
  }

  /**
   * Adds a picture and returns its id: at a cell (its own size, or `width`
   * × `height` pixels at 96 DPI) or stretched over a range. The image is
   * stored as given; PNG, JPEG, GIF and BMP are taken. An `svg` is stored
   * beside it for Excel to show in its place, the way Excel writes a
   * picture inserted from an SVG — the raster image stays as what
   * everything else shows, and it is the one the size is taken from.
   */
  addImage(input: ImageInput): number {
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
   * Removes a picture; returns whether there was one with that id. A
   * picture inside a group is refused: taking one out would mean rewriting
   * the group's transform around the rest.
   */
  removeImage(id: number): boolean {
    return this.part.drawing.remove(id);
  }

  /**
   * The package part holding a picture's bytes, or `undefined` for no
   * such picture or one that is only linked. The same as the `part` of
   * {@link images}, without reading them all to find one.
   */
  imagePart(id: number): string | undefined {
    return this.part.drawing.imagePartOf(id);
  }

  /** A picture's image bytes, or `undefined` for no such picture or a missing part. */
  async imageData(id: number): Promise<Uint8Array | undefined> {
    return this.workbook.document.imageData(this.part.drawing.image(id));
  }

  /**
   * The part holding the picture Excel tiles behind the cells
   * (`/xl/media/image1.png`), or `undefined` where the sheet has none.
   * It is the sheet's own picture, not one of its {@link images}.
   */
  get backgroundImage(): string | undefined {
    const target = this.part.background.target;
    return target === undefined
      ? undefined
      : resolveTarget(this.handle.partName, target);
  }

  /** The background picture's bytes, or `undefined` for a missing part. */
  async backgroundImageData(): Promise<Uint8Array | undefined> {
    const added = this.part.background.addedData;
    if (added) return new Uint8Array(added);
    const part = this.backgroundImage;
    if (part === undefined) return undefined;
    // A part this sheet's own picture is about to write is not in the
    // package yet, so its bytes are asked of the picture.
    const picture = this.images.find((image) => image.part === part);
    return picture === undefined
      ? this.workbook.document.imageData(part)
      : this.imageData(picture.id);
  }

  /**
   * Puts a picture behind the cells, in place of the one there now
   * (PNG, JPEG, GIF or BMP bytes). Excel tiles it over the whole sheet
   * and does not print it.
   */
  setBackgroundImage(data: Uint8Array): void {
    if (!(data instanceof Uint8Array))
      throw new TypeError('image data must be a Uint8Array');
    const info = imageInfo(data);
    // A copy of its own, as a picture's bytes are copied.
    this.part.background.set(
      { data: new Uint8Array(data), type: info.type },
      this.part.drawingContext!,
      this.backgroundImage,
    );
    this.writeBackground();
  }

  /**
   * Shows the image the package already holds at `part` behind the
   * cells — the one a picture of this workbook is showing, say, so that
   * both read the same bytes rather than each carrying a copy.
   */
  setBackgroundImagePart(part: string): void {
    this.checkImagePart(part);
    if (this.workbook.document.partType(part) === '')
      throw new WriteError(`${part} does not say it holds an image`);
    this.part.background.show(
      part,
      relativeTarget(this.handle.partName, part),
      this.backgroundImage,
    );
    this.writeBackground();
  }

  /**
   * Refuses a part that is not a picture. One holding something else would
   * leave Excel with a relationship pointing at, say, XML — a file it has
   * to repair. The streaming writer refuses the same in the same words.
   */
  private checkImagePart(part: string): void {
    const { document } = this.workbook;
    // One the package does not hold yet is about to be written, by a sheet
    // that uses it: a picture where xcelljs puts them, or something else.
    const type = document.partType(part);
    if (
      !document.holdsPart(part) ||
      (type === undefined && !part.toLowerCase().startsWith('/xl/media/'))
    )
      throw new WriteError(`the workbook has no image part ${part}`);
    // One that does not say what it holds is told by whoever writes to it.
    if (type && !type.startsWith('image/'))
      throw new WriteError(`${part} holds ${type}, not an image`);
  }

  /** Takes the background picture away; `false` where there was none. */
  removeBackgroundImage(): boolean {
    if (!this.part.background.remove(this.backgroundImage)) return false;
    this.writeBackground();
    return true;
  }

  private writeBackground(): void {
    this.part.replaceSection('picture', this.part.background.markup());
    this.part.markModified();
  }

  /**
   * The page breaks across the sheet's rows (`<rowBreaks>`), in order:
   * Excel starts a new page below each of them when the sheet is
   * printed. Each says the row it falls after, counted the way
   * `row.addPageBreak()` counts it in ExcelJS — `0` is a break above the
   * first row, which is what the file says when a break names no row —
   * and how far across the columns it reaches.
   */
  get rowPageBreaks(): PageBreak[] {
    return this.breaksOf('rowBreaks');
  }

  /**
   * Writes them. A row on its own is a manual break reaching the whole
   * sheet, which is what Excel's own Insert Page Break writes; a break
   * already written exactly so is left as it stands, `pt` and all.
   *
   * A break reaching only part of the sheet stops the columns from being
   * inserted or deleted afterwards: Excel moves such a break's reach with
   * the edit, which xcelljs does not model.
   */
  set rowPageBreaks(rows: readonly PageBreakInput[]) {
    this.setBreaks('row', rows, MAX_ROWS, MAX_COLUMNS);
  }

  /** The page breaks across the sheet's columns (`<colBreaks>`), likewise. */
  get columnPageBreaks(): PageBreak[] {
    return this.breaksOf('colBreaks');
  }

  set columnPageBreaks(columns: readonly PageBreakInput[]) {
    this.setBreaks('column', columns, MAX_COLUMNS, MAX_ROWS);
  }

  /** The breaks of one axis, as the file holds them. */
  private breaksOf(name: 'rowBreaks' | 'colBreaks'): PageBreak[] {
    this.part.checkBreaksReachable(name);
    const written = this.part.section(name);
    return written === undefined
      ? []
      : readBreaks(written, this.part.ns.bindings);
  }

  /** Writes the breaks of one axis, keeping the ones already written. */
  private setBreaks(
    axis: 'row' | 'column',
    breaks: readonly PageBreakInput[],
    max: number,
    across: number,
  ): void {
    const name = axis === 'row' ? 'rowBreaks' : 'colBreaks';
    this.part.checkBreaksReachable(name);
    const written = this.part.section(name);
    const { bindings } = this.part.ns;
    // What the sheet already holds goes back as it stands, however the
    // writer before spelled it; only a break being added is looked over.
    // The ones xcelljs cannot read stay in the element, so they count
    // towards Excel's limit even though they are not in the list.
    const held = written === undefined ? [] : readBreaks(written, bindings);
    const others =
      written === undefined ? 0 : unreadableBreaks(written, bindings);
    this.part.replaceSection(
      name,
      writeBreaks(
        written,
        axis === 'row' ? 'row' : 'col',
        checkPageBreaks(axis, breaks, max, across, held, others),
        this.part.ns,
      ),
    );
    this.part.markModified();
  }

  /** The sheet's tables, in file order. */
  get tables(): TableEntry[] {
    return readTables(this.part);
  }

  /**
   * Adds a table over `ref` (header and totals rows included). With a header row, the
   * header cells hold the column names: names given in `columns` are written
   * to them; otherwise the cells give the names (text as is, numbers as
   * text, `ColumnN` for an empty cell, repeats numbered) and are rewritten as
   * text. Header cells then keep their names: other values are refused.
   * Tables may not overlap other tables, merged ranges or the autofilter
   * (Excel would drop them), and need a row below the header row. With
   * `totalsRow`, the last row of `ref` is the totals row: its cells must be
   * empty, and the columns' `totalsLabel` and `totalsFunction` fill them
   * (`SUBTOTAL`, as Excel writes it, with no cached result).
   */
  addTable(input: TableInput): void {
    const document = this.workbook.document;
    const { table, headerWrites, totalsWrites } = planTable(
      input,
      this.part,
      document.takenTableNames(),
      (row, col) => this.part.cell(row, col)?.value,
    );
    // Check every header and totals cell before changing any.
    for (const { row, col } of [...headerWrites, ...totalsWrites])
      this.part.checkEditable(row, col);
    for (const { row, col } of headerWrites)
      this.part.setCell(row, col, {
        kind: 'string',
        value: table.columns[col - table.ref.left]!,
      });
    for (const { row, col, value } of totalsWrites)
      this.part.setCell(row, col, value);
    const partName = document.newTablePartName();
    this.part.tables.add(
      { id: document.nextTableId(), ...table },
      partName,
      relativeTarget(this.handle.partName, partName),
    );
  }

  /**
   * Renames a table, and every structured reference to it: cell formulas on
   * every sheet, the column formulas of every table and defined names, as
   * renaming one in Excel does (measured 2026-11-22). Returns whether there
   * was a table by that name (ignoring case). The header cells keep their
   * column names. Refused, changing nothing, when the name breaks Excel's
   * rules or another table or defined name is called that, when a pivot
   * table or chart may name the table, or when a table formula that would
   * be rewritten holds markup xcelljs does not model.
   */
  renameTable(name: string, to: string): boolean {
    const table = this.part.tables.find(name);
    if (!table) return false;
    this.workbook.document.renameTable(table, to);
    return true;
  }

  /**
   * Writes what one column puts in the totals row of a table: its cell and
   * the table part, which Excel keeps saying the same thing. A table not
   * showing the row keeps it in the part, for {@link setTableTotalsRow}.
   * `total` is the column's `totalsLabel`, `totalsFunction` or
   * `totalsFormula`, as {@link addTable} takes them; `undefined` leaves the
   * column totalling nothing and empties its cell, as clearing the cell in
   * Excel does. `column` is a name or a place from 0. Returns whether there
   * was a table by that name (ignoring case). Refused, changing nothing,
   * when the label and the function are both given, when a custom total comes without a formula, or when the
   * formula the part holds now carries markup xcelljs does not model.
   */
  setTableTotal(
    name: string,
    column: string | number,
    total: TableTotalInput | undefined,
  ): boolean {
    const model = this.part.tables.find(name);
    if (!model) return false;
    const { index, total: planned, value } = planTotal(model, column, total);
    const why = this.part.tables.whyTotalIsStuck(model, index, planned);
    if (why)
      throw new WriteError(
        `cannot change the totals row of table "${model.name}": ${why}`,
      );
    if (!model.totalsRow) {
      this.part.tables.setTotal(model, index, planned);
      return true;
    }
    const row = model.ref.bottom;
    const col = model.ref.left + index;
    // Everything the write settles, before the part is touched.
    this.part.checkCellWrite(row, col, value ?? { kind: 'empty' }, true);
    this.part.checkEditable(row, col);
    this.part.tables.setTotal(model, index, planned);
    // The part says what the cell says, because this writes both.
    this.part.setCell(row, col, value ?? { kind: 'empty' }, undefined, true);
    return true;
  }

  /**
   * Why {@link setTableTotal} would be refused, or `undefined`; nothing is
   * changed either way, and `undefined` for a table that is not here.
   */
  whyTableTotalIsStuck(
    name: string,
    column: string | number,
    total: TableTotalInput | undefined,
  ): string | undefined {
    const model = this.part.tables.find(name);
    if (!model) return undefined;
    try {
      const { index, total: planned, value } = planTotal(model, column, total);
      const why = this.part.tables.whyTotalIsStuck(model, index, planned);
      if (why)
        return `cannot change the totals row of table "${model.name}": ${why}`;
      if (!model.totalsRow) return undefined;
      const row = model.ref.bottom;
      const col = model.ref.left + index;
      this.part.checkCellWrite(row, col, value ?? { kind: 'empty' }, true);
      this.part.checkEditable(row, col);
    } catch (error) {
      return (error as Error).message;
    }
    return undefined;
  }

  /**
   * Writes how a table is drawn: its style name and the four banding and
   * emphasis flags (`<tableStyleInfo>`). Only what `style` names is
   * changed — the rest stays as the table has it — and a change asking
   * for what the table already says writes nothing. `null`, or a `name`
   * of `null`, leaves the table naming no style. A part with no
   * `<tableStyleInfo>` gets one, spelled out in full: Excel bands the
   * rows of a table whose part says nothing, and an element leaving the
   * flag out would turn that off. Returns whether there was a table by
   * that name (ignoring case). Refused, changing nothing, when the style
   * name is not one of Excel's built-in ones, when the part is written
   * in Strict OOXML, when it says how the table is drawn inside an
   * `<mc:AlternateContent>` branch or more than once, or when it has no
   * `<tableColumns>` to put a new element after.
   */
  setTableStyle(name: string, style: string | TableStyleInput | null): boolean {
    const model = this.part.tables.find(name);
    if (!model) return false;
    const { style: now, attributes } = planStyle(model, style);
    if (attributes.length === 0) return true;
    const why = this.part.tables.whyStyleIsStuck(model, now, attributes);
    if (why)
      throw new WriteError(
        `cannot change how table "${model.name}" is drawn: ${why}`,
      );
    this.part.tables.setStyle(model, now, attributes);
    return true;
  }

  /**
   * Shows or hides a table's totals row, as Excel's Total Row checkbox
   * does. Showing it takes the row below the table in: its cells are
   * filled from what each column already says it totals. Hiding it
   * empties them and leaves the table a row shorter, keeping what the
   * columns say, so showing it again brings the totals back (as ExcelJS
   * keeps them, 4.4.0 measured 2026-12-15; Excel opens such a part
   * without repair, 16.115.2). Returns whether
   * there was a table by that name (ignoring case); a table already the
   * way it is asked for is left alone. Refused, changing nothing, when
   * the row it would take in is not empty across the table's columns or
   * overlaps a merge, another table or the sheet's autofilter, when the
   * table ends on the last row of the sheet, when an array formula
   * reaches into the row it would take in, when the workbook is written
   * in Strict OOXML, when a column totals with a formula the table part
   * does not hold (it is written in the cell alone, which hiding would
   * empty), when a cell it would write cannot be edited,
   * and, hiding it, when a formula or name reads the totals row by
   * structured reference, which would be left as `#REF!`.
   */
  setTableTotalsRow(name: string, on: boolean): boolean {
    checkToggle('totalsRow', on);
    const model = this.part.tables.find(name);
    if (!model) return false;
    if (model.totalsRow === on) return true;
    const { ref, writes, clears, guarded } = planTotalsRow(
      model,
      on,
      this.part,
      (row, col) => this.part.cell(row, col)?.value,
    );
    const why = this.whyTotalsRowStuck(model, writes, clears, guarded);
    if (why) throw new WriteError(why);
    this.part.tables.setTotalsRow(model, ref);
    // The part says what the cells say, because this writes both.
    for (const { row, col, value } of writes)
      this.part.setCell(row, col, value, undefined, true);
    for (const { row, col } of clears)
      this.part.setCell(row, col, { kind: 'empty' }, undefined, true);
    return true;
  }

  /**
   * Shows or hides the header row of the table called `name`; `false` when
   * there is no such table, `true` when it already reads that way.
   *
   * Hiding it empties the header cells — the names live on in the part —
   * and starts the table a row lower, letting the filter go with the row;
   * showing it takes the row above in and writes each column's name
   * there. Nothing is changed when the toggle is refused.
   */
  setTableHeaderRow(name: string, on: boolean): boolean {
    checkToggle('headerRow', on);
    const model = this.part.tables.find(name);
    if (!model) return false;
    if (model.headerRow === on) return true;
    const { ref, writes, clears, guarded } = planHeaderRow(
      model,
      on,
      this.part,
      (row, col) => this.part.cell(row, col)?.value,
    );
    const why = this.whyHeaderRowStuck(model, writes, clears, guarded);
    if (why) throw new WriteError(why);
    this.part.tables.setHeaderRow(model, ref);
    // The part says what the cells say, because this writes both.
    for (const { row, col, value } of writes)
      this.part.setCell(row, col, value, undefined, true);
    for (const { row, col } of clears)
      this.part.setCell(row, col, { kind: 'empty' }, undefined, true);
    return true;
  }

  /**
   * Why {@link setTableHeaderRow} would be refused, or `undefined`; nothing
   * is changed either way, and `undefined` for a table that is not here.
   */
  whyTableHeaderRowIsStuck(name: string, on: boolean): string | undefined {
    checkToggle('headerRow', on);
    const model = this.part.tables.find(name);
    if (!model || model.headerRow === on) return undefined;
    try {
      const { writes, clears, guarded } = planHeaderRow(
        model,
        on,
        this.part,
        (r, c) => this.part.cell(r, c)?.value,
      );
      const why = this.whyHeaderRowStuck(model, writes, clears, guarded);
      if (why) return why;
    } catch (error) {
      return (error as Error).message;
    }
    return undefined;
  }

  /** What stands in the way of the row a header row toggle takes or gives back. */
  private whyHeaderRowStuck(
    model: TableModel,
    writes: readonly { row: number; col: number; value: CellValue }[],
    clears: readonly { row: number; col: number }[],
    guarded: readonly { row: number; col: number }[],
  ): string | undefined {
    // The sheet is written again whole, so a toggle on a Strict sheet is
    // turned down here rather than when the file is saved.
    if (this.part.ns.strict)
      return 'editing Strict OOXML workbooks is not supported';
    // Every cell of the row, written or not: a cell the table takes in
    // is the table's from then on, so an array formula reaching into it
    // would be left reaching into the table.
    for (const { row, col } of guarded) this.part.checkEditable(row, col);
    for (const { row, col, value } of writes)
      this.part.checkCellWrite(row, col, value, true);
    for (const { row, col } of clears)
      this.part.checkCellWrite(row, col, { kind: 'empty' }, true);
    if (clears.length === 0) return undefined;
    return (
      this.part.tables.whyHeaderRowIsStuck(model) ??
      this.workbook.document.headersReference(model, this.part)
    );
  }

  /**
   * Why {@link setTableTotalsRow} would be refused, or `undefined`; nothing
   * is changed either way, and `undefined` for a table that is not here.
   */
  whyTableTotalsRowIsStuck(name: string, on: boolean): string | undefined {
    checkToggle('totalsRow', on);
    const model = this.part.tables.find(name);
    if (!model || model.totalsRow === on) return undefined;
    try {
      const { writes, clears, guarded } = planTotalsRow(
        model,
        on,
        this.part,
        (r, c) => this.part.cell(r, c)?.value,
      );
      const why = this.whyTotalsRowStuck(model, writes, clears, guarded);
      if (why) return why;
    } catch (error) {
      return (error as Error).message;
    }
    return undefined;
  }

  /** What stands in the way of the row a totals row toggle takes or gives back. */
  private whyTotalsRowStuck(
    model: TableModel,
    writes: readonly { row: number; col: number; value: CellValue }[],
    clears: readonly { row: number; col: number }[],
    guarded: readonly { row: number; col: number }[],
  ): string | undefined {
    // The sheet is written again whole, so a toggle on a Strict sheet is
    // turned down here rather than when the file is saved.
    if (this.part.ns.strict)
      return 'editing Strict OOXML workbooks is not supported';
    // Every cell of the row, written or not: a cell the table takes in
    // is the table's from then on, so an array formula reaching into it
    // would be left reaching into the table.
    for (const { row, col } of guarded) this.part.checkEditable(row, col);
    for (const { row, col, value } of writes)
      this.part.checkCellWrite(row, col, value, true);
    for (const { row, col } of clears)
      this.part.checkCellWrite(row, col, { kind: 'empty' }, true);
    return clears.length > 0
      ? this.workbook.document.totalsReference(model, this.part)
      : undefined;
  }

  /**
   * Why {@link setTableStyle} would be refused, or `undefined`; nothing is
   * changed either way, and `undefined` for a table that is not here.
   */
  whyTableStyleIsStuck(
    name: string,
    style: string | TableStyleInput | null,
  ): string | undefined {
    const model = this.part.tables.find(name);
    if (!model) return undefined;
    try {
      const { style: now, attributes } = planStyle(model, style);
      if (attributes.length === 0) return undefined;
      const why = this.part.tables.whyStyleIsStuck(model, now, attributes);
      if (why)
        return `cannot change how table "${model.name}" is drawn: ${why}`;
    } catch (error) {
      return (error as Error).message;
    }
    return undefined;
  }

  /**
   * Shows or hides one column's filter button, as Excel's own table does
   * when a column is left out of the filter. The button is drawn in the
   * header cell, so a table showing one needs a header row; a table whose
   * part says no filter at all gets an `<autoFilter>` when a button is
   * shown. What the columns filter by stays as the part says it. Returns
   * whether there was a table by that name (ignoring case) with that
   * column; a button already the way it is asked for is left alone.
   * Refused, changing nothing, when a button is shown on a table with no
   * header row, when the part holds markup xcelljs does not model (which
   * may hold a filter of its own), or when a part with no filter yet is
   * written in Strict OOXML, which xcelljs reads but does not write into.
   */
  setTableFilterButton(name: string, column: number, on: boolean): boolean {
    checkToggle('filterButton', on);
    const model = this.part.tables.find(name);
    if (!model) return false;
    if (
      !Number.isInteger(column) ||
      column < 0 ||
      column >= model.columns.length
    )
      return false;
    if (filterButtons(model)[column] === on) return true;
    const why = this.part.tables.whyFilterButtonIsStuck(model, column, on);
    if (why)
      throw new WriteError(
        `cannot ${on ? 'show' : 'hide'} the filter button of column "${model.columns[column]}" of table "${model.name}": ${why}`,
      );
    this.part.tables.setFilterButton(model, column, on);
    return true;
  }

  /**
   * Why no column's filter button of table `name` can be written, or
   * `undefined`; `undefined` too for a table that is not here. Only what
   * the part itself refuses — a caller about to move the table's columns
   * asks this, since the column it means to write is not one yet.
   */
  whyTableFilterIsStuck(name: string): string | undefined {
    const model = this.part.tables.find(name);
    return model && this.part.tables.whyFilterIsStuck(model);
  }

  /**
   * Why {@link setTableFilterButton} would be refused, or `undefined`;
   * nothing is changed either way, and `undefined` for a table or a
   * column that is not here.
   */
  whyTableFilterButtonIsStuck(
    name: string,
    column: number,
    on: boolean,
  ): string | undefined {
    const model = this.part.tables.find(name);
    if (!model) return undefined;
    if (
      !Number.isInteger(column) ||
      column < 0 ||
      column >= model.columns.length
    )
      return undefined;
    if (filterButtons(model)[column] === on) return undefined;
    const why = this.part.tables.whyFilterButtonIsStuck(model, column, on);
    return why
      ? `cannot ${on ? 'show' : 'hide'} the filter button of column "${model.columns[column]}" of table "${model.name}": ${why}`
      : undefined;
  }

  /**
   * Why {@link renameTable} would be refused, or `undefined`; nothing is
   * changed either way, and `undefined` for a table that is not here.
   * Renaming a table and its columns is several steps, and one of them
   * being refused halfway leaves the ones before it standing — so this
   * says what each would do before the first one goes in.
   */
  whyTableRenameIsStuck(name: string, to: string): string | undefined {
    const table = this.part.tables.find(name);
    if (!table) return undefined;
    return this.workbook.document.whyTableRenameIsStuck(table, to);
  }

  /**
   * Why renaming this table's columns to `names` — one per column, in
   * order — would be refused, or `undefined`; nothing is changed either
   * way, and `undefined` for a table that is not here. The companion of
   * {@link whyTableRenameIsStuck} for {@link renameTableColumn}.
   */
  whyTableColumnsAreStuck(
    table: string,
    names: readonly string[],
  ): string | undefined {
    const model = this.part.tables.find(table);
    if (!model) return undefined;
    return this.workbook.document.whyTableColumnsAreStuck(model, names);
  }

  /**
   * Names a table's column `to`, and every structured reference to it:
   * cell formulas on every sheet, the column formulas of every table and
   * defined names, as renaming one in Excel does (measured 2026-11-22).
   * The header cell is written with the new name. Returns whether the
   * table and the column were there (ignoring case). Refused, changing
   * nothing, when the name is empty or too long, when another column of
   * the table is called that, when a pivot table or chart may read the
   * table, or when a formula that would be rewritten holds markup xcelljs
   * does not model.
   */
  renameTableColumn(table: string, name: string, to: string): boolean {
    const model = this.part.tables.find(table);
    if (!model) return false;
    const key = String(name).toLowerCase();
    const index = model.columns.findIndex((c) => c.toLowerCase() === key);
    if (index < 0) return false;
    const from = model.columns[index]!;
    if (to === from) return true;
    const header = model.headerRow
      ? { row: model.ref.top, col: model.ref.left + index }
      : undefined;
    if (header) this.part.checkEditable(header.row, header.col);
    this.workbook.document.renameTableColumn(model, this.handle, from, to);
    if (header)
      this.part.setCell(header.row, header.col, { kind: 'string', value: to });
    return true;
  }

  /**
   * Resizes a table to `ref` (header and totals rows included), as Excel's
   * Resize does (measured 2026-11-22, 2026-11-23): the cells it lets go
   * keep their values, structured references to a column it takes off
   * become `#REF!`, a calculated column fills the rows it takes in, and a
   * totals row goes to the new last row, taking the cells between it one
   * row the other way — references to the cells it moves follow them.
   * Returns whether there was a table by that name (ignoring case). A
   * column it takes in is named by its header cell (`ColumnN` for an
   * empty one, written there). Refused, changing nothing, when the
   * top-left cell would move, when no row would be left below the header
   * row or above the totals row, when the new range overlaps another
   * table, a merge or the sheet's autofilter, when a totals cell it would
   * take in is not empty, when a pivot table or chart may read a column it
   * would take off, and, for a totals row that moves, when the width
   * changes with it, when a chart or pivot table reads the sheet, or when
   * anything else over the cells it moves cannot follow them.
   */
  resizeTable(name: string, ref: string): boolean {
    const table = this.part.tables.find(name);
    if (!table) return false;
    // The table part is written again with a new `ref`, and the sheet
    // with the cells the resize moves — so a Strict workbook is turned
    // down here rather than when the file is saved, as a row toggle is.
    if (this.part.ns.strict)
      throw new WriteError('editing Strict OOXML workbooks is not supported');
    const {
      ref: range,
      names,
      headerWrites,
    } = planResize(
      table,
      ref,
      this.part,
      (row, col) => this.part.cell(row, col)?.value,
    );
    // Check every header cell before changing any.
    for (const { row, col } of headerWrites) this.part.checkEditable(row, col);
    this.workbook.document.resizeTable(table, this.handle, range, names);
    for (const { row, col, name: text } of headerWrites)
      this.part.setCell(row, col, { kind: 'string', value: text });
    return true;
  }

  /**
   * Removes a table (its cells stay). Returns whether there was one by that
   * name (ignoring case). Its totals row goes on adding up the same cells,
   * by their addresses, as after Excel's Convert to Range. Refused while
   * any other formula or a defined name refers to the table (`Sales[Q1]`):
   * Excel would turn the reference into `#REF!`.
   */
  removeTable(name: string): boolean {
    const table = this.part.tables.find(name);
    if (!table) return false;
    const { ref, totalsRow } = table;
    const totals = new Map<number, CellValue>();
    if (totalsRow && !this.part.ns.strict)
      for (let col = ref.left; col <= ref.right; col++) {
        const value = this.part.cell(ref.bottom, col)?.value;
        // One of a group, or the cell an array stands in, is more than
        // its text; such a formula is left to be refused below.
        if (value?.kind !== 'formula' || value.shared || value.array) continue;
        const formula = withoutTable(
          value.formula,
          table,
          quoteSheetName(this.name),
        );
        if (formula !== undefined && formula !== value.formula)
          totals.set(col, { ...value, formula });
      }
    const where = this.workbook.document.tableReference(
      table,
      this.part,
      (row, col) => row === ref.bottom && totals.has(col),
    );
    if (where)
      throw new WriteError(
        `cannot remove table "${table.name}": ${where} refers to it, and Excel would turn the reference into #REF!`,
      );
    for (const col of totals.keys()) this.part.checkEditable(ref.bottom, col);
    this.part.tables.remove(name);
    for (const [col, value] of totals)
      this.part.setCell(ref.bottom, col, value);
    return true;
  }

  /** Conditional formatting rules with their ranges, in file order. */
  get conditionalFormats(): ConditionalFormatEntry[] {
    return readConditionalFormats(
      this.part.conditionalFormats,
      this.workbook.document.styles,
    );
  }

  /**
   * The Excel 2010 conditional formats this sheet holds that
   * {@link conditionalFormats} cannot show: rules Excel 2007 cannot
   * spell, such as an icon set of its own icons. Each one's cells come
   * with what its rules say, as far as the markup is modelled — an icon
   * set and a data bar are read, anything else says only its type. The
   * `<extLst>` is written back as it stands either way.
   */
  get extendedConditionalFormats(): {
    ranges: string;
    rules: readonly CfExtensionRule[];
  }[] {
    return this.part.conditionalFormats.extendedList();
  }

  /**
   * What the Excel 2010 half of a 2007 rule says, by the `id` that rule
   * names in its `<x14:id>`: a data bar's negative fill and the rest of
   * what the 2007 markup has no room for.
   */
  get extendedConditionalFormatTwins(): ReadonlyMap<string, CfExtensionRule> {
    return this.part.conditionalFormats.extendedTwins();
  }

  /**
   * Adds conditional formatting over one or more ranges: one rule or several
   * (applied in the order given, after rules already on the sheet). Relative
   * references in formulas count from the top-left corner of all the ranges
   * together (their smallest row and column), as Excel reads them.
   */
  addConditionalFormat(
    ranges: string | readonly string[],
    rule: ConditionalFormat | readonly ConditionalFormat[],
  ): void {
    this.part.checkConditionalFormatEdit();
    const cells = toRanges(ranges);
    const extended = addConditionalFormats(
      this.part.conditionalFormats,
      this.workbook.document.styles,
      cells,
      rule,
    );
    // A rule Excel 2007 cannot spell lives in the sheet's `<extLst>`.
    if (extended.length > 0)
      this.part.replaceSection(
        'extLst',
        addCfExtensions(this.part.section('extLst'), extended, this.part.ns),
      );
  }

  /**
   * Removes conditional formatting from the cells of `range`; rules over
   * other cells too keep those. The Excel 2010 rules a sheet keeps in its
   * `<extLst>` (`x14`) go with them, a rule written beside a 2007 one
   * following it. Returns whether anything changed. Refused, changing
   * nothing, when a rule's thresholds are read from a top-left cell the
   * removal would move, or when it holds markup xcelljs does not model.
   */
  removeConditionalFormat(range: string): boolean {
    return this.part.removeConditionalFormat(rangeOf(range));
  }

  /**
   * Removes whole conditional formatting elements — the ones
   * {@link conditionalFormats} numbers in `element`, counted in file
   * order — with every rule they hold. Cells are not touched, so a rule
   * of another element over the same cells stays. Returns whether
   * anything changed. `extended` names Excel 2010 formats (`x14`) of
   * their own to take as well — the ones
   * {@link extendedConditionalFormats} numbers, which no 2007 element
   * holds — and both lists are planned before either goes. Refused,
   * changing nothing, when a number names no element or format of the
   * sheet, when an Excel 2010 rule (`x14`) written beside an element
   * cannot go with it, when one named here is named by rules that stay,
   * or when one holds markup xcelljs does not model.
   */
  removeConditionalFormats(
    elements: readonly number[],
    extended: readonly number[] = [],
    rules: readonly ExtendedRule[] = [],
  ): boolean {
    return this.part.removeConditionalFormatElements(elements, extended, rules);
  }

  /** The sheet's protection, or `undefined` when it is not protected. */
  get protection(): SheetProtection | undefined {
    return readProtection(this.part);
  }

  /**
   * Protects the sheet: locked cells (all cells, unless their style says
   * otherwise) cannot be edited in Excel. Options allow further actions and
   * set a password, stored as Excel's salted SHA-512 hash. Protection is not
   * encryption: the file's contents stay readable.
   */
  protect(options: ProtectOptions = {}): void {
    protect(this.part, options);
  }

  /** Removes the sheet's protection, password included. */
  unprotect(): void {
    unprotect(this.part);
  }

  /** How the sheet prints: page setup, print options, margins, print area and titles. */
  get pageSetup(): PageSetup {
    return readPageSetup(this.part, this.names);
  }

  /**
   * Changes how the sheet prints. A key set to a value changes that
   * setting, a key set to `undefined` returns it to Excel's default, and
   * absent keys stay as they are: `setPageSetup({ orientation: 'landscape',
   * fitToPage: true, fitToHeight: 0 })`.
   */
  setPageSetup(changes: PageSetupInput): void {
    writePageSetup(this.part, this.names, changes);
  }

  /** Headers and footers. */
  get headerFooter(): HeaderFooter {
    return readHeaderFooter(this.part);
  }

  /**
   * Changes headers and footers, as {@link setPageSetup} does page setup:
   * `setHeaderFooter({ oddFooter: '&CPage &P of &N' })`.
   */
  setHeaderFooter(changes: HeaderFooterInput): void {
    writeHeaderFooterInput(this.part, changes);
  }

  /** The sheet's built-in names in the workbook (print area, titles, filter). */
  private get names(): SheetNames {
    const workbook = this.workbook.document.workbook;
    const index = workbook.sheets.indexOf(this.handle.entry);
    return {
      sheetName: this.name,
      get: (name) => workbook.builtInName(name, index),
      set: (name, value) => {
        // Rewrite workbook.xml only for a real change.
        if (value !== workbook.builtInName(name, index))
          workbook.setBuiltInName(name, index, value);
      },
    };
  }

  /** A row's properties (height, hidden, outline level, default style). */
  row(index: number): Row {
    return new Row(this.workbook.document.styles, this.part, index);
  }

  /** A column's properties, by number (`3`) or letters (`'C'`). */
  column(column: number | string): Column {
    if (typeof column === 'number')
      return new Column(this.workbook.document.styles, this.part, column);
    const index = columnIndex(column);
    if (index === undefined) throw new XcellError(`invalid column: ${column}`);
    return new Column(this.workbook.document.styles, this.part, index);
  }

  /** Height of rows without their own height, in points (`sheetFormatPr/@defaultRowHeight`). */
  get defaultRowHeight(): number | undefined {
    const value = this.part.sheetFormatAttribute('defaultRowHeight');
    return value === undefined ? undefined : Number(value);
  }

  set defaultRowHeight(height: number) {
    setDefaultRowHeight(this.part, height);
  }

  /**
   * How far the font of the sheet's rows reaches below its baseline
   * (`sheetFormatPr/@x14ac:dyDescent`): the distance in pixels from the
   * bottom of a cell to the baseline of the text in it, at 100% zoom
   * and bottom-aligned (MS-XLSX). Excel writes it beside the default
   * row height and reads it back; nothing of the sheet's layout follows
   * from it here. Setting it on a sheet whose file binds no prefix for
   * that namespace declares one on `<sheetFormatPr>`.
   */
  get rowDescent(): number | undefined {
    return this.part.rowDescent;
  }

  set rowDescent(descent: number | undefined) {
    if (descent !== undefined) checkDescent(descent);
    this.part.setRowDescent(descent);
  }

  /**
   * Width of columns without their own width (`sheetFormatPr/@defaultColWidth`),
   * in the same stored unit as {@link Column.width}.
   */
  get defaultColumnWidth(): number | undefined {
    const value = this.part.sheetFormatAttribute('defaultColWidth');
    return value === undefined ? undefined : Number(value);
  }

  set defaultColumnWidth(width: number | undefined) {
    if (width !== undefined)
      checkSize(
        'default column width',
        width,
        maxColumnWidth(this.workbook.document.styles.digitWidth),
      );
    this.part.setSheetFormatAttribute(
      'defaultColWidth',
      width === undefined ? undefined : String(width),
    );
  }
}

function checkRows(at: number, count: number, deleting: boolean): void {
  if (!Number.isInteger(at) || at < 1 || at > MAX_ROWS)
    throw new XcellError(`row must be a whole number from 1 to ${MAX_ROWS}`);
  if (!Number.isInteger(count) || count < 1)
    throw new XcellError('count must be a whole number of at least 1');
  if (deleting && at + count - 1 > MAX_ROWS)
    throw new XcellError(
      `rows ${at} to ${at + count - 1} go past the last row`,
    );
}

/**
 * Refuses copies inserted inside the rows or columns they copy (Excel
 * refuses too), and originals the insert would push past the sheet's end.
 */
function checkCopyTarget(
  at: number,
  from: number,
  count: number,
  max: number,
  noun: string,
): void {
  if (at + count - 1 > max)
    throw new XcellError(
      `cannot insert copied ${noun}: the copies would go past the sheet's end`,
    );
  if (from < at && at < from + count)
    throw new XcellError(
      `cannot insert copied ${noun} inside the ${noun} they copy`,
    );
  if (at <= from && from + 2 * count - 1 > max)
    throw new XcellError(
      `cannot insert copied ${noun}: the insert would push the copied ${noun} past the sheet's end`,
    );
}

/**
 * Checks a table toggle is a boolean. JavaScript would take `1` for the
 * call and then find it is neither what the table says nor what it is
 * asked to say, writing the row and leaving the flag the other way.
 */
function checkToggle(name: string, on: boolean): void {
  if (typeof on !== 'boolean')
    throw new TypeError(`${name} must be true or false`);
}

function columnOf(at: number | string): number {
  if (typeof at === 'number') return at;
  const index = columnIndex(at);
  if (index === undefined) throw new XcellError(`invalid column: ${at}`);
  return index;
}

function checkColumns(at: number, count: number, deleting: boolean): void {
  if (!Number.isInteger(at) || at < 1 || at > MAX_COLUMNS)
    throw new XcellError(
      `column must be a whole number from 1 to ${MAX_COLUMNS}, or letters`,
    );
  if (!Number.isInteger(count) || count < 1)
    throw new XcellError('count must be a whole number of at least 1');
  if (deleting && at + count - 1 > MAX_COLUMNS)
    throw new XcellError(
      `columns ${at} to ${at + count - 1} go past the last column`,
    );
}
