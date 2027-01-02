import type {
  CellRange,
  CellStyle,
  CellValue,
  Cell as CoreCell,
  CellState as CoreCellState,
  Column as CoreColumn,
  Row as CoreRow,
  Worksheet as CoreWorksheet,
  DateSystem,
  StyleInput,
  TableEntry,
} from '@xcelljs/core';
import type { DefinedName, ProtectOptions } from '@xcelljs/core';

import type { ColumnDefinition } from './column';
import type {
  ConditionalFormattingLike,
  ConditionalFormattingModel,
} from './conditional-format';
import type { CompatColor } from './font';
import type { DeepReadonly } from './frozen';
import type { ImageModel, ImageRangeLike, SheetMetrics } from './image';
import type { AutoFilter, RangeArgs } from './merge';
import type {
  HeaderFooterLike,
  PageSetupHandle,
  PageSetupLike,
} from './page-setup';
import type { CompatProtectOptions } from './protection';
import type { EachCellOptions, RowInput, RowValues } from './row';
import type { SheetPropertiesLike } from './sheet-properties';
import type { CompatSheetProtection } from './sheet-protection';
import type { StylePart } from './style';
import type {
  TableButtonEdit,
  TableColumnEdit,
  TableColumnMove,
  TableColumnRename,
  TableModel,
  TableResultEdit,
  TableRowEdit,
  TableStyleEdit,
  TableTotalEdit,
} from './table';
import type { TableLike } from './table';
import type { CompatCellValue, CompatResult } from './value';
import type { ViewLike, ViewModel } from './view';
import type { Workbook } from './workbook';
import type { CompatWorksheetModel } from './worksheet-model';

import {
  Workbook as CoreWorkbook,
  MAX_COLUMNS,
  MAX_ROWS,
  SPIN_COUNT,
  XcellError,
  columnIndex,
  columnName,
  formatRange,
  parseAddress,
  parseRange,
} from '@xcelljs/core';

import { Cell } from './cell';
import { Column } from './column';
import {
  coreElementsOf,
  fromCoreConditionalFormats,
  groupConditionalFormats,
  planConditionalFormatting,
  spliceAt,
} from './conditional-format';
import { DataValidations } from './data-validations';
import { DefinedNames } from './defined-names';
import { fromCoreImage, listedImage, planPlacement } from './image';
import { Place, type Writable, plainCopy } from './live';
import { isSingle, toFilterRange, toRange } from './merge';
import { CompatHeaderFooter, CompatPageSetup } from './page-setup';
import { definePending } from './pending';
import { Range } from './range';
import { Row, leaves } from './row';
import {
  type CompatWorksheetModelInput,
  writeSheetModel,
} from './sheet-model-write';
import { SheetProperties } from './sheet-properties';
import { handleFor, writeProtection } from './sheet-protection';
import { fullPatch, mergedStyle, toCoreStyle } from './style';
import {
  Table,
  type TablePlan,
  findTable,
  fromCoreTable,
  planTable,
  tableName,
  toCoreStyleEdit,
} from './table';
import { fromCoreValue, isSharedFormulaValue, partOf } from './value';
import { fromCoreView, toCoreView } from './view';
import { modelOfSheet } from './worksheet-model';

type EachRow = (row: Row, rowNumber: number) => void;

/** A merge this call has taken apart, and what putting it back needs. */
interface Undone {
  ref: string;
  before: CellSnapshot;
  /** The cells that shared a format, as they stood; `undefined` for none. */
  shared: Share | undefined;
}

/** The cells showing one format object, and the rectangle they sit in. */
interface Share {
  readonly cells: Set<string>;
  readonly range: CellRange;
}

function add<K, V>(index: Map<K, Set<V>>, key: K, value: V): void {
  let set = index.get(key);
  if (!set) {
    set = new Set();
    index.set(key, set);
  }
  set.add(value);
}

function drop<K, V>(index: Map<K, Set<V>>, key: K, value: V): void {
  // Every row and column of the group's own range was put in when it was
  // made, so there is always a set here.
  const set = index.get(key)!;
  set.delete(value);
  if (set.size === 0) index.delete(key);
}

/** Where each of these columns' values would go. */
function* columnPlaces(
  first: number,
  columns: readonly CompatCellValue[][],
): Generator<[number, number, CompatCellValue]> {
  for (const [i, values] of columns.entries())
    for (const [index, value] of values.entries())
      if (value !== undefined) yield [index + 1, first + i, value];
}

/** The link a compat value carries, if it carries one. */
function linkOf(value: CompatCellValue): boolean {
  return (
    typeof value === 'object' &&
    value !== null &&
    'hyperlink' in value &&
    value.hyperlink !== undefined
  );
}

/** A cell's place, as the share groups key it. */
function at(row: number, col: number): string {
  return `${row}:${col}`;
}

/**
 * The hash count as ExcelJS reads one: a whole number, never below zero,
 * and anything that is no number at all is Excel's own 100,000
 * (`lib/doc/worksheet.js`).
 */
function spins(count: number): number {
  return Number.isFinite(count) ? Math.round(Math.max(0, count)) : SPIN_COUNT;
}

/**
 * The protection options ExcelJS takes: its README's own table, and the
 * two its writer also reads out of the model it builds — `objects` and
 * `scenarios`, which it writes as `objects="1"`/`scenarios="1"` when
 * they are `false` (4.4.0 source and measured, 2026-12-07).
 */
const PROTECT_OPTIONS: readonly string[] = [
  'objects',
  'scenarios',
  'selectLockedCells',
  'selectUnlockedCells',
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertRows',
  'insertColumns',
  'insertHyperlinks',
  'deleteRows',
  'deleteColumns',
  'sort',
  'autoFilter',
  'pivotTables',
  'spinCount',
];

/** A merged range as the file spells it. */
function readRange(ref: string): CellRange {
  // Every ref comes from the core's own list, so it always parses.
  return parseRange(ref)!;
}

/** A row or column that was never given a format names no part of one. */
const EMPTY_PARTS: ReadonlySet<StylePart> = new Set();

function name(
  parts: Map<number, Set<StylePart>>,
  at: number,
  part: StylePart,
  given: boolean,
): void {
  let named = parts.get(at);
  if (!named) {
    if (!given) return;
    named = new Set();
    parts.set(at, named);
  }
  if (given) named.add(part);
  else named.delete(part);
}

/** What a column's own properties held, as the core holds them. */
interface ColumnState {
  width: number | undefined;
  hidden: boolean;
  outlineLevel: number;
  style: CellStyle;
}

/**
 * What one cell held, as the core holds it. A cell the sheet stores
 * nothing for has nothing held: it goes back to not being stored, and
 * reading a value and a style it does not have would only cost time.
 */
interface CellState {
  row: number;
  col: number;
  held: CoreCellState;
}

/** What a set of cells held, as the core holds it. */
type CellSnapshot = CellState[];

/**
 * What the sheet keeps about the rows a write touches, as it stands: a
 * refused write puts this back. Only what writing can change is here — the
 * parts those rows name, how far the rows reach, and which of their cells
 * show a shared format object, since writing a cell takes it out of its
 * group.
 */
interface RowState {
  readonly touched: number;
  readonly parts: [number, Set<StylePart> | undefined][];
  readonly shared: { row: number; col: number; group: Share }[];
}

/** What {@link Worksheet.columnSnapshot} keeps about one column. */
export interface ColumnSnapshot {
  readonly column: ReturnType<CoreColumn['snapshot']>;
  /**
   * Every definition the sheet holds, not only this column's: giving a
   * column a key takes that key off whichever column had it, so putting
   * one column back is not enough.
   */
  readonly definitions: [number, Definition][];
  readonly keys: [string, number][];
}

/** How far the cells of a sheet reach to the right. */
interface Extent {
  /** Over every row. */
  readonly maxColumn: number;
  /** Over the rows that hold a value. */
  readonly widest: number;
}

/** Where the cells holding a value are, by row. */
interface CellIndex {
  readonly rows: Map<number, Set<number>>;
  /**
   * How far each row's cells reach: the last column the sheet stores a
   * cell in, whether it holds a value or only a format of its own, and a
   * merge counts to its right edge. ExcelJS counts a row's cells the same
   * way — `_cells` holds the formatted ones too — so a row holding only
   * formats has a `cellCount` and no values (4.4.0 measured, 2026-12-06).
   */
  readonly reach: Map<number, number>;
  /**
   * The rows whose {@link reach} is to be worked out again when asked for,
   * as the cell at their end went. While there are any, `extent` is unset.
   */
  readonly shrunk: Set<number>;
  /** The furthest of {@link reach}, worked out when asked for. */
  extent: Extent | undefined;
  /** The rows in order with their columns, worked out when asked for. */
  order: [number, Set<number>][] | undefined;
}

/** What a column definition may hold; `style` and the rest are not here yet. */
const COLUMN_KEYS = [
  'header',
  'key',
  'width',
  'hidden',
  'outlineLevel',
  'style',
];

function checkColumnDefinition(definition: ColumnDefinition): void {
  for (const name of Object.keys(definition))
    if (!COLUMN_KEYS.includes(name))
      throw new XcellError(
        `@xcelljs/compat does not support \`${name}\` in a column definition yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
}

export function checkWhole(what: string, value: number, least: number): void {
  if (!Number.isInteger(value) || value < least)
    throw new XcellError(
      `${what} must be a whole number${least > 0 ? ` from ${least}` : ' from 0'}, not ${value}`,
    );
}

/** Where a new row takes its format from, and whether from empty cells too. */
interface RowStyleSource {
  readonly from: 'above' | 'below';
  readonly empty: boolean;
}

/**
 * ExcelJS's word for the format of a new row: `'i'` takes it from the row
 * above and `'o'` from the one below, with a `+` from their empty cells
 * too; `'n'`, and saying nothing, takes none. ExcelJS reads the first
 * letter and lets any other word pass for `'n'`, which is refused here.
 */
function rowStyleSource(style: string | undefined): RowStyleSource | undefined {
  switch (style) {
    case undefined:
    case 'n':
      return undefined;
    case 'i':
    case 'i+':
      return { from: 'above', empty: style === 'i+' };
    case 'o':
    case 'o+':
      return { from: 'below', empty: style === 'o+' };
    default:
      throw new XcellError(
        `a row style is 'i', 'i+', 'o', 'o+' or 'n', not ${JSON.stringify(style)}`,
      );
  }
}

export interface Definition {
  header?: string | string[] | undefined;
  key?: string | undefined;
}

/**
 * A worksheet, with the surface ExcelJS code uses.
 *
 * ExcelJS keeps rows and cells as arrays it creates on demand, so a row it
 * has handed out counts as part of the sheet even while empty. Compat keeps
 * the same reckoning with a high-water mark, so `addRow` after `getRow(5)`
 * writes row 6 as it does in ExcelJS, while everything else is read from the
 * file through the core.
 */
/**
 * One page break, as ExcelJS holds it: `id` is the row it falls after,
 * `max` the last column it reaches, `man` 1 for a break a person put
 * there, and `min` the first column it reaches where that is not the
 * first one — ExcelJS leaves `min` out there, so this does too.
 */
export interface RowBreak {
  readonly id: number;
  readonly max: number;
  readonly man: number;
  readonly min?: number;
}

export class Worksheet {
  private readonly definitions = new Map<number, Definition>();
  private readonly keys = new Map<string, number>();
  /** The highest row handed out, which `addRow` appends after. */
  private touched = 0;
  /** One `Table` per name, so pending row changes survive a second lookup. */
  private readonly tableObjects = new Map<string, Table>();
  /** Where each shared formula group's own text is, by `si` index. */
  private anchors: Map<number, string> | undefined;
  /** Whether a group may have been made since {@link anchors} was read. */
  private anchorsStale = false;
  /** Where the filled cells are; reading it walks every cell of the sheet. */
  private cells: CellIndex | undefined;
  /** What `core.edits` said when what is kept here was last in step. */
  private known = 0;
  /** The merged ranges and their lowest row, read when asked for. */
  private spans: Spans | undefined;
  /** How far the row and column properties reach, kept between writes. */
  private layout: { rows: number; columns: number } | undefined;
  /**
   * Which parts of a row's and a column's format were named here. ExcelJS
   * keeps a row's style as the object it was given, so a part set to what
   * the default already shows still counts; the file cannot say that, so
   * compat remembers it for as long as the workbook is open, as ExcelJS
   * does (it forgets the same thing when the workbook is read back).
   */
  private readonly rowParts = new Map<number, Set<StylePart>>();
  /**
   * Which cells show the same format object, by `row:col`. ExcelJS hands
   * every cell of a merge the master's own `style` object, so writing one
   * part into any of them shows on all; `mergeCellsWithoutStyle` leaves
   * each cell its own, assigning a whole `style` puts the cell out of the
   * group, and a workbook read back from a file has no groups at all —
   * `set model` puts its merges back without the styles (ExcelJS
   * `worksheet.js`, measured 4.4.0, 2026-11-26).
   */
  private readonly shares = new Map<string, Share>();
  /** The printing handles, made when they are first asked for. */
  private printing: CompatPageSetup | undefined;
  /** The filter as it was given, which ExcelJS hands back unchanged. */
  private filter: AutoFilter | undefined;
  private headers: CompatHeaderFooter | undefined;
  /** The properties view, made when it is first asked for. */
  private props: SheetProperties | undefined;
  /**
   * The groups each row and each column touches, so that a format put on
   * one is carried to every cell of every group it reaches — including
   * the cells of a merge the sheet stores nothing for — and each group is
   * walked once however many of its cells the row holds.
   */
  private readonly shareRows = new Map<number, Set<Share>>();
  private readonly shareColumns = new Map<number, Set<Share>>();

  /**
   * @internal Where a committed row goes, when a streaming writer is
   * holding its rows here (`src/stream.ts`). A workbook kept in memory
   * has nothing to write yet, so a row committed on one does nothing —
   * as in ExcelJS.
   */
  streamed: ((row: number) => Promise<void>) | undefined;

  /** The id a streaming read has told this sheet it carries. */
  private told: number | undefined;

  /**
   * @internal Refuses what the file says **before** the rows once a row
   * of a streaming sheet has gone out. The writer turns these down on
   * its own sheet; a caller reaching this one through `cell.worksheet`
   * would otherwise change a buffer the file never sees.
   */
  private ahead(what: string): void {
    if (this.streamedRows)
      throw new XcellError(
        `a sheet's ${what} is written before its rows, so it cannot be set once a row of "${this.name}" is committed`,
      );
  }

  /**
   * @internal Says which sheet of the file this one is holding rows for,
   * so a cell of it names the sheet it is really in. A streaming read
   * holds the rows in a sheet of the buffer workbook, which hands its
   * own ids out in the order sheets are read.
   */
  tellId(id: number): void {
    this.told = id;
  }

  /**
   * @internal The last row a streaming writer has written out and let go
   * of. Rows up to it are no longer here, so reaching for one is refused
   * rather than changing a row nobody will write.
   */
  streamedUpTo = 0;

  /**
   * @internal Whether a streaming writer has written a row of this sheet.
   * What the file says ahead of the rows — the columns — is settled by
   * then, so changing it afterwards is refused rather than lost.
   */
  streamedRows = false;

  /**
   * @internal Whether a streaming writer has written the sheet out and
   * closed it. What the file says *after* the rows — the page breaks —
   * is settled then, so saying it afterwards is refused rather than
   * taken and dropped.
   */
  streamedDone = false;

  /** The handle `sheetProtection` hands over, made when first asked for. */
  private protection?: ReturnType<typeof handleFor>;

  /** @internal Refuses what a committed streaming sheet would not write. */
  beforeCommit(what: string): void {
    if (this.streamedDone)
      throw new XcellError(
        `sheet "${this.name}" is already committed, so ${what} would not be written`,
      );
  }

  /**
   * @internal Where a streaming read has seen each shared formula group's
   * own text (`src/stream-reader.ts`). The cell that holds it is written
   * here as a formula of its own and let go of with its row, so the cells
   * below it — which say only which group they are in — are answered from
   * what the read remembers rather than from a cell kept for the purpose.
   */
  sharedFrom: ((index: number) => string | undefined) | undefined;

  /** @internal */
  constructor(
    readonly core: CoreWorksheet,
    private readonly book: CoreWorkbook,
    /** The compat workbook that holds the pictures. */
    private readonly owner: ImageHolder,
  ) {}

  /**
   * @internal The workbook's defined names, which a cell's `name` and
   * `names` are a way of saying (`src/cell.ts`). It holds nothing of its
   * own — every answer is worked out from the names the core holds — so
   * this and `wb.definedNames` always say the same thing.
   */
  readonly definedNames = new DefinedNames(() => this.book);

  /**
   * The rules saying what may be typed in the sheet's cells, as
   * ExcelJS's `ws.dataValidations`. ExcelJS holds a plain object of its
   * own; this one reads and writes the sheet itself, so it and
   * `cell.dataValidation` always say the same thing.
   */
  readonly dataValidations = new DataValidations(this);

  /**
   * @internal Empties a row a streaming sheet has finished with: nothing
   * of it is kept, down to the cell a shared formula is written in terms
   * of — a streaming read hands that one over as a formula of its own and
   * remembers where it was ({@link sharedFrom}), so the rows below it
   * still read as sharing it.
   */
  releaseRow(row: number): void {
    // A note or a link is the sheet's, not the row's — a cell with
    // nothing else in it is not one of the row's cells at all — and the
    // writer has taken them already, so they go here: a sheet of noted
    // rows would otherwise hold every note twice.
    for (const note of this.core.notes)
      if (rowOf(note.address) === row)
        this.core.cell(note.address).note = undefined;
    for (const link of this.core.hyperlinks)
      if (rowOf(link.ref) === row)
        this.core.cell(link.ref).hyperlink = undefined;
    this.clearRow(row, true);
    // Last, what the row says of itself: the record stays while any of
    // it is set, and a sheet of rows with heights would keep them all.
    const held = this.core.row(row);
    held.clearStyle();
    held.height = undefined;
    held.hidden = false;
    held.outlineLevel = 0;
    this.streamedUpTo = Math.max(this.streamedUpTo, row);
  }

  /**
   * @internal Refuses a row a streaming writer has already written out.
   * Everything that reads or writes a row comes here first, so this is
   * also where a write made through the core is noticed: compat's own
   * writes count what they did into what is kept here, and one of them
   * would otherwise pass off an index already out of date as still true.
   */
  stillHere(row: number): void {
    this.fresh();
    if (this.streamed !== undefined && row <= this.streamedUpTo)
      throw new XcellError(
        `row ${row} of "${this.name}" is not here any more: a streaming sheet keeps only the rows it has not finished with`,
      );
  }

  /**
   * Throws away what is worked out from the core sheet once the core has
   * taken an edit compat did not make.
   *
   * The index of where the cells are, how far the rows and columns reach
   * and where each shared formula is written are all read off the core
   * and then kept, and compat keeps them in step as it writes. The core
   * is the user's to write to as well (`ws.core`), and it says nothing
   * when it is written to, so the count of edits it has taken is read
   * before each of them is used: a number compat has not seen means
   * something was written past it, and what was kept is no longer true.
   */
  private fresh(): void {
    const edits = this.core.edits;
    if (edits === this.known) return;
    this.known = edits;
    this.forget();
  }

  /** Throws away everything read off the core sheet and kept here. */
  private forget(): void {
    this.cells = undefined;
    this.layout = undefined;
    this.spans = undefined;
    this.anchors = undefined;
  }

  /**
   * @internal The style a cell with no format of its own shows. ExcelJS
   * reads such a cell's `font`, `fill` and the rest as `null`, so compat
   * compares against this to tell "nothing of its own" from a format that
   * happens to look like the default.
   */
  get defaultStyle(): CellStyle {
    return this.book.defaultStyle;
  }

  /** @internal The workbook's date system, which dates in rules count in. */
  get dateSystem(): DateSystem {
    return this.book.dateSystem;
  }

  get name(): string {
    return this.core.name;
  }

  /**
   * Calling the sheet something else points at it everything that named
   * it — the formulas of every sheet, the defined names, the charts —
   * which ExcelJS leaves naming a sheet that is not there any more
   * (4.4.0 measured, apps/docs/migration.md).
   */
  set name(name: string) {
    this.core.name = name;
  }

  /** Takes this sheet out of the workbook (`wb.removeWorksheet`). */
  destroy(): void {
    this.owner.removeSheet(this);
  }

  /**
   * The block of cells the sheet holds something in (`B2:D5`), as
   * ExcelJS's `Range`. A sheet with nothing in it gives the empty
   * range, which reads as `A1:A1`. A cell with only a format is left out,
   * as it is there.
   */
  get dimensions(): Range {
    return Range.of(this.valueBlock());
  }

  /** The block the cells holding a value span; none on an empty sheet. */
  private valueBlock(): CellRange | undefined {
    const rows = this.filled;
    if (rows.length === 0) return undefined;
    let left = Infinity;
    let right = 0;
    for (const [, columns] of rows)
      for (const column of columns) {
        left = Math.min(left, column);
        right = Math.max(right, column);
      }
    return { top: rows[0]![0], left, bottom: rows.at(-1)![0], right };
  }

  /** The sheet's own id, which is not its position (see the core's `id`). */
  get id(): number {
    return this.told ?? this.core.id;
  }

  /**
   * What the sheets of a workbook are ordered by: `wb.worksheets` and the
   * tabs in the file go from the lowest to the highest, and two that say
   * the same stand as they were added. As in ExcelJS, a file's sheets
   * count from 0 and one added is one past the highest.
   */
  get orderNo(): number {
    return this.owner.orderNo(this.core);
  }

  set orderNo(to: number) {
    this.owner.setOrderNo(this.core, to);
  }

  get state(): 'visible' | 'hidden' | 'veryHidden' {
    return this.core.state;
  }

  /**
   * Shows the sheet or hides it. ExcelJS writes a workbook whose every
   * sheet is hidden and leaves a hidden sheet's tab picked; the core
   * refuses the one and sees to the other as the workbook is written.
   */
  set state(state: 'visible' | 'hidden' | 'veryHidden') {
    this.core.state = state;
  }

  // ===== cells =============================================================

  /** A cell by address (`'B3'`), or by row and column number, letter or key. */
  getCell(r: number | string, c?: number | string): Cell {
    if (typeof r === 'number') this.stillHere(r);
    const { row, col } = this.addressOf(r, c);
    this.stillHere(row);
    this.touch(row);
    return new Cell(this.core.cell(row, col), this);
  }

  /**
   * The cell, where the sheet holds one — a cell with a value or a format
   * of its own, or one a merge covers. Nothing is made: an address the
   * sheet knows nothing of gives `undefined`, where {@link getCell} hands
   * a cell out and counts its row as reached.
   */
  findCell(r: number | string, c?: number | string): Cell | undefined {
    const { row, col } = this.addressOf(r, c);
    if (!this.holdsRow(row)) return undefined;
    return this.core.hasCell(row, col) || this.covers(row, col)
      ? this.cellAt(row, col)
      : undefined;
  }

  /** The row and column an address or a row-and-column pair stands for. */
  private addressOf(
    r: number | string,
    c?: number | string,
  ): { row: number; col: number } {
    if (c === undefined) {
      if (typeof r !== 'string')
        throw new XcellError('a cell address or a row and a column is needed');
      const cell = this.core.cell(r);
      return { row: cell.row, col: cell.col };
    }
    if (typeof r !== 'number')
      throw new XcellError(`invalid row: ${JSON.stringify(r)}`);
    return { row: r, col: this.columnNumber(c) };
  }

  /** A column number from a number, a column letter or a column key. */
  private columnNumber(c: number | string): number {
    if (typeof c === 'number') return c;
    const keyed = this.keys.get(c);
    if (keyed !== undefined) return keyed;
    const index = columnIndex(c);
    if (index === undefined) throw new XcellError(`invalid column: ${c}`);
    return index;
  }

  /**
   * @internal Where the cell holding a shared formula group's own text is,
   * by the group's `si` index. ExcelJS reads a cell that only shares a
   * formula as `{sharedFormula: <that address>}`, so compat has to find it.
   *
   * The map is built from the sheet's cells the first time one is asked
   * for, which walks every cell of the sheet. The core refuses a write over
   * the cell holding a group's text, so what the map says stays true as
   * cells are written, and it is built again only for a group it lacks.
   */
  sharedAnchor(index: number): string | undefined {
    const told = this.sharedFrom?.(index);
    if (told !== undefined) return told;
    this.fresh();
    const held = this.anchors?.get(index);
    if (held !== undefined) return held;
    if (this.anchors === undefined || this.anchorsStale) {
      this.anchors = new Map();
      this.anchorsStale = false;
      for (const cell of this.core.cells()) {
        const value = cell.value;
        if (value.kind === 'formula' && value.shared?.ref !== undefined)
          this.anchors.set(value.shared.index, cell.address);
      }
    }
    return this.anchors.get(index);
  }

  private touch(row: number): void {
    if (row > this.touched) this.touched = row;
  }

  /**
   * Where the cells that hold a value are: the column numbers of each row
   * that has any, with the furthest row and column.
   *
   * Reading it walks every cell of the sheet, and a walk of the rows would
   * otherwise ask once per row, so it is built once and then kept: a cell
   * given a value is added to it, and only clearing one throws it away.
   * The walks go over what is in here, so a sheet holding one cell costs
   * one step however far down the sheet that cell sits.
   *
   * A cell with neither a value nor a format of its own is not counted:
   * LibreOffice fills a row with them out to column 1024, and ExcelJS
   * leaves them out as it reads (4.4.0 measured, 2027-01-02).
   */
  private get cellIndex(): CellIndex {
    this.fresh();
    if (this.cells === undefined) {
      const rows = new Map<number, Set<number>>();
      const reach = new Map<number, number>();
      for (const cell of this.core.cells()) {
        const empty = cell.value.kind === 'empty';
        if (empty && !cell.formatted) continue;
        reach.set(cell.row, Math.max(reach.get(cell.row) ?? 0, cell.col));
        if (empty) continue;
        let row = rows.get(cell.row);
        if (!row) {
          row = new Set();
          rows.set(cell.row, row);
        }
        row.add(cell.col);
      }
      // A cell a merge covers is not empty to ExcelJS — it reads as the
      // merge, with the top-left cell's value — so the rows and columns a
      // merge spans count even where the file stores no cell for them
      // (`rowCount` was 5 for a sheet holding only `A1:B5`, measured with
      // ExcelJS 4.4.0, 2026-11-26).
      for (const ref of this.core.merges) {
        const merged = readRange(ref);
        for (let r = merged.top; r <= merged.bottom; r++) {
          const row = rows.get(r) ?? new Set();
          for (let c = merged.left; c <= merged.right; c++)
            // The top-left cell is no covered one: where it holds nothing
            // ExcelJS calls it empty, and its walks pass it by (4.4.0
            // measured, 2027-01-02).
            if (r !== merged.top || c !== merged.left) row.add(c);
          if (row.size > 0) rows.set(r, row);
          reach.set(r, Math.max(reach.get(r) ?? 0, merged.right));
        }
      }
      this.cells = {
        rows,
        reach,
        shrunk: new Set(),
        extent: undefined,
        order: undefined,
      };
    }
    return this.cells;
  }

  /** How far the sheet's cells reach to the right. */
  private get extent(): Extent {
    const index = this.cellIndex;
    if (index.extent === undefined) {
      for (const row of index.shrunk) this.measure(index, row);
      let maxColumn = 0;
      // ExcelJS walks the rows holding a value and takes the widest, so a
      // row of nothing but formats is not in this, however far it reaches
      // (4.4.0 measured, 2026-12-06).
      let widest = 0;
      for (const [row, far] of index.reach) {
        maxColumn = Math.max(maxColumn, far);
        if (index.rows.has(row)) widest = Math.max(widest, far);
      }
      index.extent = { maxColumn, widest };
    }
    return index.extent;
  }

  /**
   * Works out again how far a row's cells reach. What is left in it may be
   * a cell the sheet stores or one a merge covers, and the columns kept
   * for the row have the second kind.
   */
  private measure(index: CellIndex, row: number): void {
    let far = 0;
    for (const col of this.core.rowCells(row))
      if (col > far && this.holds(row, col)) far = col;
    for (const col of index.rows.get(row) ?? []) far = Math.max(far, col);
    for (const col of this.coveredColumns(row)) far = Math.max(far, col);
    if (far === 0) index.reach.delete(row);
    else index.reach.set(row, far);
    index.shrunk.delete(row);
  }

  /** Whether the sheet stores a cell there that says something. */
  private holds(row: number, column: number): boolean {
    const cell = this.core.cell(row, column);
    return cell.formatted || cell.value.kind !== 'empty';
  }

  /** Says that the cells of a row now reach this column, or further. */
  private reached(index: CellIndex, row: number, column: number): void {
    if (index.shrunk.has(row)) return; // measured when it is asked for
    const reach = Math.max(index.reach.get(row) ?? 0, column);
    index.reach.set(row, reach);
    if (index.extent !== undefined)
      index.extent = {
        maxColumn: Math.max(index.extent.maxColumn, reach),
        widest: index.rows.has(row)
          ? Math.max(index.extent.widest, reach)
          : index.extent.widest,
      };
  }

  /** The rows holding a value, in order, each with its column numbers. */
  private get filled(): [number, Set<number>][] {
    const index = this.cellIndex;
    return (index.order ??= [...index.rows.entries()].sort(
      (a, b) => a[0] - b[0],
    ));
  }

  /**
   * @internal Lets the cell at (`row`, `column`) read the formula of the
   * cell at `anchor`, as `{sharedFormula}` asks. ExcelJS works the group
   * out when it writes the file; here the cells join one as they are
   * written, so a cell naming an anchor that holds no formula is refused
   * now instead of when the file is saved.
   */
  shareFormula(
    anchor: string,
    row: number,
    column: number,
    result?: CompatResult,
  ): void {
    this.core.shareFormula(
      anchor,
      `${columnName(column)}${row}`,
      result === undefined ? undefined : [partOf(result)],
    );
  }

  /**
   * Writes `formula` across `range` the way Excel's fill does: the
   * range's top-left cell holds the text and the others read it from
   * there (one `<f t="shared">` group). `results` gives the cells, in
   * row-major order, what Excel last computed there — a list, or a
   * function of the row and column (ExcelJS calls it that way, 4.4.0
   * measured 2026-12-11) — and a list shorter than the range leaves the
   * rest without a cached value, as ExcelJS does. `shareType: 'array'`
   * writes one array formula over the range instead.
   */
  fillFormula(
    range: string,
    formula: string,
    results?:
      | readonly (CompatResult | readonly CompatResult[])[]
      | ((row: number, column: number) => CompatResult),
    shareType?: 'shared' | 'array',
  ): void {
    const box = toRange([range]);
    const wide = box.right - box.left + 1;
    const cells = (box.bottom - box.top + 1) * wide;
    // Each cell is asked for once, in the order ExcelJS asks: row by row.
    // A list of lists is read as ExcelJS reads it — a row of results per
    // row of the range (4.4.0 measured, 2026-12-11).
    const rows = Array.isArray(results) && Array.isArray(results[0]);
    const given: (CompatResult | undefined)[] = [];
    for (let n = 0; n < cells; n++) {
      const row = Math.floor(n / wide);
      const col = n % wide;
      given.push(
        results === undefined
          ? undefined
          : typeof results === 'function'
            ? results(box.top + row, box.left + col)
            : rows
              ? (results[row] as readonly CompatResult[] | undefined)?.[col]
              : (results[n] as CompatResult | undefined),
      );
    }
    const address = (n: number) =>
      `${columnName(box.left + (n % wide))}${box.top + Math.floor(n / wide)}`;
    // A fill reaches every cell of the range, and a refused one leaves
    // none of them written.
    const reach: [number, number][] = [];
    for (let row = box.top; row <= box.bottom; row++)
      for (let col = box.left; col <= box.right; col++) reach.push([row, col]);
    const before = this.snapshotCells(reach, true);
    const head = this.getCell(address(0));
    try {
      if (shareType === 'array') {
        // The cells an array formula fills hold the values Excel last
        // computed in them, and nothing else; they go in first, since
        // the core lets nothing be written into them once the formula
        // is there (ExcelJS writes the same cells, 4.4.0 measured).
        for (let n = 1; n < cells; n++)
          this.getCell(address(n)).value = given[n] ?? null;
        head.value = {
          formula,
          shareType: 'array',
          ref: formatRange(box),
          ...(given[0] === undefined ? {} : { result: given[0] }),
        };
        return;
      }
      head.value = {
        formula,
        ...(given[0] === undefined ? {} : { result: given[0] }),
      };
      this.core.shareFormula(
        head.address,
        formatRange(box),
        given.map((value) => (value === undefined ? undefined : partOf(value))),
      );
      for (const [row, col] of reach) this.cellWritten(row, col, false);
    } catch (error) {
      this.restoreCells(before);
      throw error;
    }
  }

  /**
   * @internal Said when a cell is written. A cell given a value only adds
   * to what is known; clearing one can take a row or column away, so that
   * throws the index out.
   */
  cellWritten(row: number, column: number, cleared: boolean): void {
    if (cleared) this.anchors = undefined;
    else this.anchorsStale = true;
    this.known = this.core.edits;
    // A cell makes the sheet store its row, so the rows reach at least
    // this far; a cell taken away can pull the reach back, so that reads
    // the rows again. `rowCount` is worked out from this and not from
    // the index of where the cells are, so it has to move here.
    if (cleared) this.layout = undefined;
    else if (this.layout !== undefined)
      this.layout = {
        rows: Math.max(this.layout.rows, row),
        columns: this.layout.columns,
      };
    if (cleared || this.cells === undefined) {
      this.cells = undefined;
      return;
    }
    const index = this.cells;
    let columns = index.rows.get(row);
    if (!columns) {
      columns = new Set();
      index.rows.set(row, columns);
      index.order = undefined;
    }
    columns.add(column);
    this.reached(index, row, column);
  }

  /**
   * @internal Said when `null` is written into a cell. {@link cellWritten}
   * throws the index out for a cell that is cleared, and the next read
   * walks the whole sheet to build it again; a row handed to `addRow` may
   * hold a `null` or two, and every row after it would pay for that walk.
   * So the one cell is looked at again and nothing else is touched. The
   * index has to be true of the sheet up to this write.
   */
  cellEmptied(row: number, column: number): void {
    this.anchorsStale = true;
    this.known = this.core.edits;
    if (this.layout?.rows === row && !this.core.hasRow(row))
      this.layout = undefined;
    const index = this.cells;
    if (index === undefined) return;
    // A cell a merge covers counts for as long as the merge is there.
    const merge = this.core.cell(row, column).merge;
    if (merge !== undefined) {
      const { top, left } = readRange(merge);
      if (top !== row || left !== column) return;
    }
    const columns = index.rows.get(row);
    if (columns?.delete(column) && columns.size === 0) {
      index.rows.delete(row);
      index.order = undefined;
      index.extent = undefined;
    }
    if (this.holds(row, column) || merge !== undefined) {
      // Empty, and still there for its format, or as the corner of a merge.
      this.reached(index, row, column);
      return;
    }
    if (index.reach.get(row) !== column) return;
    // The end of the row went. How far the rest reaches is worked out when
    // it is asked for: a row emptied from its end loses it every time.
    index.shrunk.add(row);
    index.extent = undefined;
  }

  /**
   * Said of each cell a table was written over, once all of it is: the
   * core writes some of them itself, and moves or empties others, so what
   * the cell holds now decides whether it was written or emptied.
   */
  private cellSettled(row: number, column: number): void {
    if (this.core.cell(row, column).value.kind === 'empty')
      this.cellEmptied(row, column);
    else this.cellWritten(row, column, false);
  }

  /**
   * @internal Said when a cell's own format is written. A format makes
   * the sheet store the cell even where it holds no value, so how far the
   * row's cells reach can move; what holds a value does not change, which
   * is why this is not {@link cellWritten}.
   */
  cellStyled(row: number, column: number): void {
    this.known = this.core.edits;
    // A cell given the format its row or column already shows is not stored.
    if (!this.core.hasCell(row, column)) return;
    if (this.layout !== undefined && this.layout.rows < row)
      this.layout = { rows: row, columns: this.layout.columns };
    const index = this.cells;
    if (index === undefined) return;
    // A cell whose format was taken off is stored still, and says nothing.
    if (!this.holds(row, column)) {
      index.shrunk.add(row);
      index.extent = undefined;
      return;
    }
    this.reached(index, row, column);
  }

  /**
   * @internal Said when a row's or a column's own properties are written,
   * since a sheet counts a row it only gives a height to. Giving a row or
   * a column properties can only push the reach further out, so it grows;
   * taking them off can pull it back, so that reads it again.
   */
  layoutWritten(row: number, column: number, cleared: boolean): void {
    this.known = this.core.edits;
    if (cleared || this.layout === undefined) {
      this.layout = undefined;
      return;
    }
    this.layout = {
      rows: Math.max(this.layout.rows, row),
      columns: Math.max(this.layout.columns, column),
    };
  }

  /**
   * How far the sheet's own row and column properties reach — a row with
   * only a height, a column with only a width. ExcelJS counts such a row
   * in `rowCount` and lists such a column in `columns` (measured with
   * ExcelJS 4.4.0, 2026-11-26), because it keeps them beside the cells.
   */
  private get layoutReach(): { rows: number; columns: number } {
    this.fresh();
    if (this.layout === undefined) {
      // The rows are asked for their last number and not listed: the
      // list is as long as the sheet is, and ordering it to read the end
      // is work the answer does not need. The column ranges are one per
      // `<col>` element, which is a short list, but they are walked
      // rather than spread into `Math.max` all the same.
      let columns = 0;
      for (const range of this.core.columnRanges())
        columns = Math.max(columns, range.max);
      this.layout = { rows: this.core.lastRowNumber(), columns };
    }
    return this.layout;
  }

  /**
   * @internal A handle on a cell without counting its row as handed out.
   * `getCell` is what ExcelJS code calls, and ExcelJS makes the row then,
   * so that one counts; looking a cell up to put it back afterwards, or to
   * find the top-left of a merge, must not move where `addRow` writes.
   */
  cellAt(row: number, col: number): Cell {
    return new Cell(this.core.cell(row, col), this);
  }

  /** @internal The cells of one row that hold a value, by column number. */
  *rowCells(row: number): Generator<[number, Cell]> {
    this.stillHere(row);
    const columns = this.cellIndex.rows.get(row);
    if (!columns) return;
    for (const col of [...columns].sort((a, b) => a - b))
      yield [col, new Cell(this.core.cell(row, col), this)];
  }

  /** @internal The cells of one column that hold a value, by row number. */
  *columnCells(column: number): Generator<[number, Cell]> {
    for (const [row, columns] of this.filled)
      if (columns.has(column))
        yield [row, new Cell(this.core.cell(row, column), this)];
  }

  /**
   * @internal The cells of one column on every row that holds a value, be
   * it in this column or another: the rows ExcelJS's `column.eachCell`
   * goes down.
   */
  *columnDown(column: number): Generator<[number, Cell]> {
    for (const [row] of this.filled) yield [row, this.cellAt(row, column)];
  }

  // ===== printing ==========================================================

  /**
   * The page breaks of the sheet's rows, as ExcelJS models one:
   * `{ id, max, man }`, where `id` is the row the page breaks after and
   * `max` the last column it reaches, with `min` where it starts past
   * the first column. ExcelJS loses them when it reads a file back
   * (4.4.0, 2026-12-04); compat reads what the file says.
   *
   * ExcelJS holds a plain array and writes it out at the end, so pushing
   * to it adds a break; here it is read from the sheet afresh, so what is
   * handed out is frozen — `ws.rowBreaks.push(…)` throws rather than
   * being dropped. Use `row.addPageBreak()`, or `ws.core.rowPageBreaks`.
   */
  get rowBreaks(): readonly RowBreak[] {
    return Object.freeze(
      this.core.rowPageBreaks.map((brk) =>
        Object.freeze({
          id: brk.after,
          max: brk.to,
          man: brk.manual ? 1 : 0,
          ...(brk.from === 0 ? {} : { min: brk.from }),
        }),
      ),
    );
  }

  /**
   * How the sheet prints. It is a handle on the sheet, as in ExcelJS, so
   * `ws.pageSetup.orientation = 'landscape'` and
   * `ws.pageSetup.margins.left = 0.5` both reach the file.
   */
  get pageSetup(): PageSetupHandle {
    // The handle's fields are installed one by one, so what a field
    // takes is said in the interface rather than on the class.
    return (this.printing ??= new CompatPageSetup(this.core, () =>
      // The whole of it but `fitToPage` is written after the rows, so a
      // change is taken until the sheet is committed and refused after.
      this.beforeCommit('its page setup'),
    )) as unknown as PageSetupHandle;
  }

  set pageSetup(setup: PageSetupLike | null | undefined) {
    this.ahead('page setup');
    void this.pageSetup; // make the handle, if it is not there yet
    this.printing!.replace(setup);
  }

  /**
   * The workbook the sheet is in. A streaming writer's sheet holds its
   * rows in a buffer sheet, and that is the sheet a cell or a row of it
   * names, so this is the buffer workbook there — ExcelJS names the
   * writer itself (4.4.0 measured, 2026-12-14), which is a different
   * class with different members (apps/docs/migration.md).
   */
  get workbook(): Workbook {
    return this.owner.book;
  }

  /**
   * The sheet's tab colour. ExcelJS deprecated this in favour of
   * `ws.properties.tabColor` and warns on every read and write (4.4.0
   * measured, 2026-12-14); it is the same colour either way, so this one
   * reads and writes the properties and says nothing.
   */
  get tabColor(): CompatColor | undefined {
    return this.properties.tabColor;
  }

  set tabColor(color: CompatColor | undefined) {
    this.properties.tabColor = color;
  }

  /**
   * The sheet's own properties (`ws.properties.tabColor`, …). ExcelJS
   * holds a plain object and writes it out at the end; here every name
   * reads and writes the sheet as it is asked, so the bucket cannot be
   * replaced wholesale — set the names one by one, or hand them to
   * `addWorksheet`.
   */
  get properties(): SheetProperties {
    // The bucket outlives the first row of a streamed sheet, which has
    // already written these out, so a change made through a bucket kept
    // from before is refused rather than dropped.
    return (this.props ??= new SheetProperties(this.core, () => {
      if (this.streamedRows)
        throw new XcellError(
          `a sheet's properties are written before its rows, so they cannot be changed once a row of "${this.name}" is committed`,
        );
    }));
  }

  set properties(_properties: SheetPropertiesLike) {
    throw new XcellError(
      'set the names of `ws.properties` one by one, or give them to `addWorksheet`: replacing the bucket would put back what ExcelJS left out of it',
    );
  }

  /** The headers and footers, the same way. */
  get headerFooter(): CompatHeaderFooter {
    return (this.headers ??= new CompatHeaderFooter(this.core));
  }

  set headerFooter(headerFooter: HeaderFooterLike | null | undefined) {
    this.ahead('header and footer');
    this.headerFooter.replace(headerFooter);
  }

  // ===== protection and filtering ==========================================

  /**
   * Protects the sheet, as ExcelJS does. The promise is ExcelJS's shape —
   * its own hashing runs on the main thread too — and awaiting it is what
   * its README writes.
   */
  async protect(
    password?: string,
    options?: CompatProtectOptions,
  ): Promise<void> {
    const given = options ?? {};
    this.core.protect(protectOptions(password, given));
  }

  unprotect(): void {
    this.core.unprotect();
  }

  /**
   * The sheet's protection, as ExcelJS holds it — a handle on the
   * sheet, so `ws.sheetProtection.formatCells = true` reaches the file.
   * `undefined` where the sheet is not protected (ExcelJS says `null`
   * there, see apps/docs/migration.md).
   */
  get sheetProtection(): CompatSheetProtection | undefined {
    if (this.core.protection === undefined) return undefined;
    return (this.protection ??= handleFor(this.core, () =>
      // `<sheetProtection>` is written after the rows, so a change is
      // taken until the sheet is committed and refused after.
      this.beforeCommit('its protection'),
    )) as unknown as CompatSheetProtection;
  }

  set sheetProtection(value: CompatSheetProtection | null | undefined) {
    this.beforeCommit('its protection');
    writeProtection(this.core, value);
  }

  /**
   * The range with filter buttons. ExcelJS takes a reference, a pair of
   * corners, or a pair of `{row, column}` positions, and hands back what
   * it was given until the workbook is read again (4.4.0 measured,
   * 2026-11-26), so compat keeps the same answer.
   */
  get autoFilter(): AutoFilter | undefined {
    const ref = this.core.autoFilter;
    if (ref === undefined) return undefined;
    const { filter } = this;
    if (filter === undefined || formatRange(toFilterRange(filter)) !== ref)
      return ref;
    return typeof filter === 'string'
      ? filter
      : this.filters.give(() => filter);
  }

  private readonly filters = new Place<Exclude<AutoFilter, string>>({
    mark: () => `${this.core.moves} ${String(this.core.autoFilter)}`,
    write: (changed) => this.putFilter(changed),
    name: () => `the filter of "${this.name}"`,
  });

  set autoFilter(filter: AutoFilter | null | undefined) {
    this.putFilter(filter);
    this.filters.assigned(filter);
  }

  private putFilter(filter: AutoFilter | null | undefined): void {
    if (filter === null || filter === undefined) {
      this.core.autoFilter = undefined;
      this.filter = undefined;
      return;
    }
    this.core.autoFilter = formatRange(toFilterRange(filter));
    this.filter =
      typeof filter === 'string'
        ? filter
        : (plainCopy({ from: filter.from, to: filter.to }) as AutoFilter);
  }

  // ===== merges ============================================================

  /**
   * Merges a range (`'A1:B2'`, `'A1', 'B2'` or `1, 1, 2, 2`). Excel keeps
   * only the top-left cell's value, and ExcelJS does the same: the cells
   * the merge covers are emptied and take the top-left cell's format.
   */
  mergeCells(...cells: RangeArgs): void {
    this.applyMerge(toRange(cells), false);
  }

  /** The same, leaving each covered cell's format as it is. */
  mergeCellsWithoutStyle(...cells: RangeArgs): void {
    this.applyMerge(toRange(cells), true);
  }

  /**
   * What every merge passes first. A sheet being written out has its
   * `<mergeCells>` settled with it, so a merge handed over after the
   * commit has begun lands in the file or not depending on how far the
   * writing has got — it is refused instead. And a merge spreads the
   * top-left cell's format over the cells it covers, which a row
   * already written out cannot take; ExcelJS refuses that too ("this
   * row has been committed", 4.4.0).
   */
  private beforeMerge(range: CellRange): void {
    this.beforeCommit('merging');
    this.stillHere(range.top);
  }

  private applyMerge(range: CellRange, keepStyle: boolean): void {
    this.beforeMerge(range);
    // One cell is no merge. ExcelJS records it and then writes nothing
    // (4.4.0 measured, 2026-11-26), and Excel would make a file holding
    // one a repair, so nothing happens here either.
    if (isSingle(range)) return;
    const covered: [number, number][] = [];
    for (let row = range.top; row <= range.bottom; row++)
      for (let col = range.left; col <= range.right; col++)
        if (row !== range.top || col !== range.left) covered.push([row, col]);
    // Taken while each cell is still its own, and before the core is
    // asked, since what follows can still be turned down: a cell inside an
    // array formula cannot be emptied, and a link laid over a range cannot
    // be taken off one of its cells.
    // The top-left cell is taken down with them: giving it the format its
    // row and column make can leave an empty cell behind in a file the
    // merge never reached.
    const before = this.snapshotCells(
      [[range.top, range.left], ...covered],
      true,
    );
    const ref = formatRange(range);
    this.core.merge(ref);
    // One more merge is all that changes, and `addRow` asks how far they
    // reach: reading every one of them again would make a sheet that
    // merges cells on each row it adds read them once for each.
    if (this.spans !== undefined) {
      this.spans.ranges.push(range);
      this.spans.bottom = Math.max(this.spans.bottom, range.bottom);
      delete this.spans.covered;
    }
    try {
      const master = this.core.cell(range.top, range.left);
      this.materialize(master);
      const style = this.effectiveStyle(master);
      for (const [row, col] of covered) {
        const cell = this.core.cell(row, col);
        const kept = keepStyle ? this.effectiveStyle(cell) : style;
        // The covered cells hold nothing of their own any more: Excel
        // shows the top-left cell's value, and ExcelJS writes the covered
        // ones out empty, link and all (4.4.0 measured, 2026-11-26).
        if (cell.hasOwnHyperlink) cell.hyperlink = undefined;
        cell.clear();
        cell.style = fullPatch(kept);
        // A covered cell is not empty to ExcelJS — it reads as the merge —
        // so the rows and columns it spans count: `rowCount` was 5 for a
        // sheet holding only `A1:B5`, and `addRow` went to row 6.
        this.cellWritten(row, col, false);
      }
      // The top-left cell may have been given a format just now, so it is
      // looked at again. It counts only where it holds a value, which is
      // how a file that is read answers too.
      this.cellSettled(range.top, range.left);
      // The covered cells took the master's own format object, so from
      // here one part written into any of them shows on all. Keeping each
      // cell's format leaves them apart, as it does in ExcelJS.
      if (!keepStyle) this.share(range);
    } catch (error) {
      this.core.unmerge(ref);
      this.spans = undefined;
      this.restoreCells(before);
      throw error;
    }
  }

  /**
   * @internal `cell.merge`: the block the master cell holds grows to take
   * the cell in. ExcelJS writes the box around the master and everything
   * merged to it, so that box is what is merged here; a block already
   * there comes apart first, since a file holds one merge per range.
   */
  mergeInto(master: CoreCell, cell: CoreCell, keepStyle: boolean): void {
    const held = master.merge;
    const block = held === undefined ? undefined : readRange(held);
    // The cell holding what the merge shows: the block's top-left cell
    // where the master is itself covered, and the master otherwise. A
    // covered cell shows the block's format and value, so giving the new
    // cell the top-left cell's is giving it the same thing — and it is
    // that cell's format group the new one has to join, not the covered
    // cell's own.
    const anchor =
      block === undefined ? master : this.core.cell(block.top, block.left);
    const kept = block ?? {
      top: master.row,
      left: master.col,
      bottom: master.row,
      right: master.col,
    };
    const box = {
      top: Math.min(kept.top, cell.row),
      left: Math.min(kept.left, cell.col),
      bottom: Math.max(kept.bottom, cell.row),
      right: Math.max(kept.right, cell.col),
    };
    // The guards come before anything is touched, so a refused call
    // leaves the sheet as it stands.
    this.beforeMerge(box);
    // One cell is no merge: ExcelJS records `A1:A1` and writes nothing,
    // and a cell merged into the block it is in changes nothing either
    // (4.4.0 measured, 2026-12-06).
    if (
      box.top === kept.top &&
      box.left === kept.left &&
      box.bottom === kept.bottom &&
      box.right === kept.right
    )
      return;
    this.growMerge(held, kept, box, anchor, keepStyle);
  }

  /**
   * The block the anchor cell holds — or the cell itself, where it holds
   * none — grows to the box around it and the new cell. Only the cells
   * outside it are taken in: the anchor and anything it already covered
   * keep the value and the format they carry, as ExcelJS leaves them
   * (4.4.0 measured, 2026-12-06 — a cell merged with
   * `mergeCellsWithoutStyle` still read as italic once the block grew,
   * and the cell `cell.merge` was given kept its value).
   */
  private growMerge(
    held: string | undefined,
    kept: CellRange,
    box: CellRange,
    anchor: CoreCell,
    keepStyle: boolean,
  ): void {
    const taken: [number, number][] = [];
    for (let row = box.top; row <= box.bottom; row++)
      for (let col = box.left; col <= box.right; col++) {
        const inside =
          row >= kept.top &&
          row <= kept.bottom &&
          col >= kept.left &&
          col <= kept.right;
        if (!inside) taken.push([row, col]);
      }
    // The anchor is in it as well: where the box starts outside the
    // block, giving the cells around it a format can leave it behind.
    const before = this.snapshotCells(
      [...taken, [anchor.row, anchor.col]],
      true,
    );
    const ref = formatRange(box);
    // The block keeps its element in the file, and with it everything
    // the file wrote around it: only its `ref` changes. A merge that is
    // not there yet is new markup either way.
    if (held === undefined) this.core.merge(ref);
    else this.core.resizeMerge(held, ref);
    this.spans = undefined;
    try {
      this.materialize(anchor);
      const style = this.effectiveStyle(anchor);
      for (const [row, col] of taken) {
        const cell = this.core.cell(row, col);
        const own = keepStyle ? this.effectiveStyle(cell) : style;
        if (cell.hasOwnHyperlink) cell.hyperlink = undefined;
        cell.clear();
        cell.style = fullPatch(own);
        this.cellWritten(row, col, false);
      }
      // A block that grew up or to the left has another corner now, and
      // covers the one it had, which then counts whatever it holds.
      this.cellWritten(anchor.row, anchor.col, false);
      this.cellSettled(box.top, box.left);
    } catch (error) {
      if (held === undefined) this.core.unmerge(ref);
      else this.core.resizeMerge(ref, held);
      this.spans = undefined;
      this.restoreCells(before);
      throw error;
    }
    // The cells taken in took the anchor's own format object, so a part
    // written into any of them shows on all — the group the block
    // already had grows with it.
    if (!keepStyle) this.joinShare(anchor, taken);
  }

  /**
   * Unmerges every merge any cell of the range belongs to, whole. ExcelJS
   * works the same way: a merge comes apart as a block, even when only one
   * of its cells is named. The cells it covered go back to holding nothing
   * of their own — the top-left cell's format comes off them, as the
   * ExcelJS README puts it ("unmerging the cells breaks the style links").
   */
  unMergeCells(...cells: RangeArgs): void {
    const range = toRange(cells);
    // The merges are found through the cells, as ExcelJS finds them, so
    // the cost is the range's and not the sheet's whole list of merges.
    const refs = new Set<string>();
    for (let row = range.top; row <= range.bottom; row++)
      for (let col = range.left; col <= range.right; col++) {
        const ref = this.core.cell(row, col).merge;
        if (ref !== undefined) refs.add(ref);
      }
    // A refused unmerge puts back every merge this call has already taken
    // apart, so the sheet is either all of them or none.
    const undone: Undone[] = [];
    try {
      for (const ref of refs) undone.push(this.unmergeOne(ref));
    } catch (error) {
      for (const { ref, before, shared } of undone.reverse()) {
        this.restoreCells(before);
        this.core.merge(ref);
        if (shared !== undefined) this.install(shared);
      }
      throw error;
    }
  }

  private unmergeOne(ref: string): Undone {
    const merged = readRange(ref);
    const covered: [number, number][] = [];
    for (let row = merged.top; row <= merged.bottom; row++)
      for (let col = merged.left; col <= merged.right; col++)
        if (row !== merged.top || col !== merged.left) covered.push([row, col]);
    // Taken as it stands, not as the range: a cell handed a format of its
    // own has already left, and putting it back in would make a later
    // write to one cell show on it.
    const group = this.groupOf(merged);
    const shared: Share | undefined = group && {
      cells: new Set(group.cells),
      range: group.range,
    };
    this.core.unmerge(ref);
    this.spans = undefined;
    const before = this.snapshotCells(covered, true);
    try {
      for (const [row, col] of covered) {
        const cell = this.core.cell(row, col);
        cell.clear();
        // What the row and the column say still reaches it, and that is
        // what ExcelJS leaves on a cell it has unmerged.
        this.materialize(cell);
        this.cellWritten(row, col, true);
      }
    } catch (error) {
      this.restoreCells(before);
      this.core.merge(ref);
      throw error;
    }
    // Only once every cell is its own again, so a refused unmerge leaves
    // the group as it was.
    for (const [row, col] of covered) this.unshare(row, col);
    this.unshare(merged.top, merged.left);
    return { ref, before, shared };
  }

  /**
   * @internal The first merged range lying over those cells of a row, as
   * the file writes it, or `undefined` for none.
   */
  mergeOver(row: number, first: number, last: number): string | undefined {
    return this.core.merges.find((ref) => {
      const range = parseRange(ref)!;
      return (
        range.top <= row &&
        row <= range.bottom &&
        range.left <= last &&
        first <= range.right
      );
    });
  }

  get hasMerges(): boolean {
    return this.core.merges.length > 0;
  }

  /**
   * @internal Every merged block of the sheet, as the file writes it
   * (`A4:B4`), in file order — what a sheet's model lists under
   * `merges`.
   */
  mergeRanges(): string[] {
    return [...this.core.merges];
  }

  /**
   * @internal The rows that could have a model: the ones the sheet
   * stores (a cell or a height of their own) and the ones a merge
   * reaches, which hold a covered cell without being stored. Walking
   * these rather than every row up to the last costs what the sheet
   * holds and not how far down it reaches. A streaming sheet is not
   * asked — a sheet being written has no model (`PENDING_STREAM_WORKSHEET`).
   */
  modelRows(): number[] {
    const numbers = new Set(this.core.rowNumbers());
    for (const row of this.coverage.keys()) numbers.add(row);
    return [...numbers].sort((a, b) => a - b);
  }

  /**
   * @internal A handle on a row without counting it as reached, as
   * {@link cellAt} is for a cell: a read must not move where the next
   * `addRow` lands.
   */
  rowAt(number: number): Row {
    return new Row(this, number);
  }

  /**
   * Everything the sheet holds, as ExcelJS reads it (`ws.model`): a
   * fresh object whose parts are what the sheet's own properties
   * answer, so the rows carry the cells' own handles.
   */
  get model(): CompatWorksheetModel {
    return modelOfSheet(this);
  }

  /**
   * Fills a new sheet with what another reads as. ExcelJS loses the
   * merges unless they come as `mergeCells` too, and the page breaks
   * always; both are taken here. Like ExcelJS it leaves `state` alone
   * (4.4.0 measured, 2027-01-02).
   */
  set model(model: CompatWorksheetModelInput) {
    writeSheetModel(this, model, {
      image: (id) => this.owner.imageBytes(id),
      scratch: () => this.owner.scratch(),
    });
  }

  // ===== rows ==============================================================

  /**
   * @internal What these cells hold, as the core holds it, so that a write
   * the core turns down halfway can be undone. It is taken and put back
   * through the core, since a compat value is not always writable back —
   * a cell sharing another's formula reads as `{sharedFormula}`, which
   * compat refuses to write.
   */
  snapshotCells(cells: Iterable<[number, number]>, raw = false): CellSnapshot {
    const taken: CellSnapshot = [];
    const seen = new Set<string>();
    for (const [row, col] of cells) {
      // A merged block is written on its top-left cell, so that is the one
      // whose value a write can change, wherever it was aimed. Making or
      // undoing a merge is the exception: there each cell is its own.
      const found = raw ? this.cellAt(row, col) : this.cellAt(row, col).master;
      const key = found.address;
      if (seen.has(key)) continue;
      seen.add(key);
      const cell = this.core.cell(found.row, found.col);
      taken.push({
        row: found.row,
        col: found.col,
        // What the sheet holds for the cell, which is more than its value
        // and its format: the markup xcelljs does not model goes with it,
        // and a cell the sheet stores nothing for goes back to that.
        // The cell's own link goes with it, markup and relationship and
        // all: one written again from its url alone would come back as
        // new markup under a new relationship id.
        held: cell.snapshot(),
      });
    }
    return taken;
  }

  /** @internal Puts back what {@link snapshotCells} took. */
  restoreCells(cells: CellSnapshot): void {
    for (const { row, col, held } of cells) {
      this.cellWritten(row, col, true); // what was known of it is gone
      this.core.cell(row, col).restore(held);
    }
  }

  /**
   * @internal Puts a format on a row and on the cells it already holds.
   * ExcelJS does both: the row carries it for the cells typed into it
   * later, and the cells that are there take it now.
   */
  styleRow(
    row: number,
    input: StyleInput,
    only?: (style: CellStyle) => boolean,
  ): void {
    this.stillHere(row);
    this.ownRowStyle(row, input);
    // Every cell the sheet stores for the row, not only the ones holding
    // a value: ExcelJS puts a row's format on an empty cell that carries
    // a border too (measured with ExcelJS 4.4.0, 2026-11-26).
    const reached = new Set<string>();
    for (const col of this.core.rowCells(row)) reached.add(at(row, col));
    for (const group of this.shareRows.get(row) ?? [])
      for (const key of group.cells) reached.add(key);
    this.styleCells(reached, input, only);
  }

  /**
   * Puts a format on these cells, and says so of each: a write that goes
   * unsaid reads as one made past compat, and the next read walks the
   * whole sheet again.
   */
  private styleCells(
    keys: ReadonlySet<string>,
    input: StyleInput,
    only?: (style: CellStyle) => boolean,
  ): void {
    for (const cell of this.cellsAt(keys)) {
      if (only?.(cell.style) === false) continue;
      cell.style = input;
      this.cellStyled(cell.row, cell.col);
    }
  }

  /** @internal The same for a column and the cells it already holds. */
  styleColumn(
    column: number,
    input: StyleInput,
    only?: (style: CellStyle) => boolean,
  ): void {
    this.changeColumn(column);
    this.ownColumnStyle(column, input);
    const reached = new Set<string>();
    for (const row of this.core.rowNumbers())
      if (this.core.hasCell(row, column)) reached.add(at(row, column));
    for (const group of this.shareColumns.get(column) ?? [])
      for (const key of group.cells) reached.add(key);
    this.styleCells(reached, input, only);
  }

  /**
   * @internal The row's own format, without touching the cells in it. That
   * is what assigning `row.style` does in ExcelJS, where the row's `style`
   * is a plain property and only the one-part setters reach the cells.
   */
  ownRowStyle(row: number, input: StyleInput): void {
    this.stillHere(row);
    const core = this.core.row(row);
    core.style = input;
    // A row counts in the sheet because it has a format, so the reach of
    // the sheet's own row properties moves out with it.
    this.layoutWritten(row, 0, !core.hasOwnStyle);
  }

  /**
   * @internal Takes a row's own format away altogether. Writing the default
   * over it is not the same: the row would still be one carrying a format,
   * which a file says and a splice must not leave behind.
   */
  clearRowStyle(row: number): void {
    this.fresh(); // before what this writes counts as all there was
    this.core.row(row).clearStyle();
    this.layoutWritten(row, 0, true);
  }

  /** @internal The same for a column. */
  ownColumnStyle(column: number, input: StyleInput): void {
    this.changeColumn(column);
    const core = this.core.column(column);
    core.style = input;
    this.layoutWritten(0, column, !core.hasOwnStyle);
  }

  /** @internal Says that a row was given, or had taken off, one part. */
  nameRowPart(row: number, part: StylePart, given: boolean): void {
    name(this.rowParts, row, part, given);
  }

  /** @internal Says that a row's whole format is now exactly these parts. */
  nameRowParts(row: number, parts: Iterable<StylePart>): void {
    this.rowParts.set(row, new Set(parts));
  }

  /** @internal Says that these cells now show one format object. */
  share(range: CellRange): void {
    const group: Share = { cells: new Set(), range };
    for (let row = range.top; row <= range.bottom; row++)
      for (let col = range.left; col <= range.right; col++)
        group.cells.add(at(row, col));
    this.install(group);
  }

  /**
   * @internal Takes these cells into the group the master cell shows its
   * format through, making one where it has none yet. The group it had
   * is replaced rather than widened, since a group holds the rectangle
   * it was made over and the new cells lie outside it.
   */
  private joinShare(master: CoreCell, taken: [number, number][]): void {
    const cells = new Set<string>([at(master.row, master.col)]);
    const group = this.shares.get(at(master.row, master.col));
    for (const key of group === undefined ? [] : [...group.cells]) {
      cells.add(key);
      const [row, col] = key.split(':').map(Number) as [number, number];
      this.unshare(row, col);
    }
    for (const [row, col] of taken) cells.add(at(row, col));
    let range: CellRange = {
      top: master.row,
      left: master.col,
      bottom: master.row,
      right: master.col,
    };
    for (const key of cells) {
      const [row, col] = key.split(':').map(Number) as [number, number];
      range = {
        top: Math.min(range.top, row),
        left: Math.min(range.left, col),
        bottom: Math.max(range.bottom, row),
        right: Math.max(range.right, col),
      };
    }
    this.install({ cells, range });
  }

  /**
   * Puts a group back exactly as it was, which is not the same as making
   * one over its range: cells given a format of their own had left it,
   * and an undone unmerge must not take them in again.
   */
  private install(group: Share): void {
    const { top, left, bottom, right } = group.range;
    for (let row = top; row <= bottom; row++)
      for (let col = left; col <= right; col++) {
        if (!group.cells.has(at(row, col))) continue;
        this.shares.set(at(row, col), group);
        add(this.shareRows, row, group);
        add(this.shareColumns, col, group);
      }
  }

  /** The group the cells of this range share, if they still share one. */
  private groupOf(range: CellRange): Share | undefined {
    for (let row = range.top; row <= range.bottom; row++)
      for (let col = range.left; col <= range.right; col++) {
        const group = this.shares.get(at(row, col));
        if (group !== undefined) return group;
      }
    return undefined;
  }

  /** @internal Says that a cell has a format object of its own again. */
  unshare(row: number, col: number): void {
    const key = at(row, col);
    const group = this.shares.get(key);
    if (group === undefined) return;
    group.cells.delete(key);
    this.shares.delete(key);
    // A row carries the group only while one of the group's cells is
    // still in that row: once the cells of row 2 have formats of their
    // own, a format put on row 2 must not reach row 1's any more. The
    // group holds the rectangle it was made from, so looking is the
    // group's own size and not the sheet's.
    const { top, left, bottom, right } = group.range;
    let inRow = false;
    for (let c = left; c <= right && !inRow; c++)
      inRow = group.cells.has(at(row, c));
    if (!inRow) drop(this.shareRows, row, group);
    let inColumn = false;
    for (let r = top; r <= bottom && !inColumn; r++)
      inColumn = group.cells.has(at(r, col));
    if (!inColumn) drop(this.shareColumns, col, group);
  }

  /**
   * @internal The cells this one shares a format object with, itself among
   * them, which one part written into it reaches. `undefined` for a cell
   * that shares with none, which is every cell of a sheet with no merges.
   */
  sharedWith(row: number, col: number): ReadonlySet<string> | undefined {
    return this.shares.size === 0
      ? undefined
      : this.shares.get(at(row, col))?.cells;
  }

  /** @internal The cells these keys stand for. */
  *cellsAt(keys: Iterable<string>): Generator<CoreCell> {
    for (const key of keys) {
      const [row, col] = key.split(':').map(Number) as [number, number];
      yield this.core.cell(row, col);
    }
  }

  /**
   * @internal The format a cell shows, as ExcelJS reads one. A cell with a
   * format of its own shows that; otherwise ExcelJS puts the row's format
   * and the column's together one part at a time, while Excel — and so the
   * core — takes whichever of the two is set, whole.
   */
  effectiveStyle(cell: CoreCell, owned = cell.hasOwnStyle): CellStyle {
    if (owned || !this.mixes(cell.row, cell.col)) return cell.style;
    return mergedStyle(
      this.core.row(cell.row).style,
      this.core.column(cell.col).style,
      this.defaultStyle,
      this.rowParts.get(cell.row) ?? EMPTY_PARTS,
    );
  }

  /**
   * @internal Writes onto the cell the format ExcelJS would have given it,
   * when its row and its column each set one. ExcelJS works the two out as
   * it makes the cell, so the cell carries the result from then on; the
   * core would show the row's alone, so the column's part would be lost.
   */
  materialize(cell: CoreCell, owned = cell.hasOwnStyle): void {
    if (owned || !this.mixes(cell.row, cell.col)) return;
    cell.style = fullPatch(this.effectiveStyle(cell, false));
  }

  /** Whether a row's format and a column's both reach this cell. */
  private mixes(row: number, column: number): boolean {
    return (
      this.core.row(row).hasOwnStyle && this.core.column(column).hasOwnStyle
    );
  }

  /** @internal The core row, which holds the row's own properties. */
  coreRow(row: number): CoreRow {
    this.stillHere(row);
    return this.core.row(row);
  }

  getRow(index: number): Row {
    this.touch(index);
    return new Row(this, index);
  }

  /**
   * The sheet's merged ranges. Reading them asks the core, which spells
   * each one out, so they are kept until the sheet is written to.
   */
  private get merged(): Spans {
    this.fresh();
    if (this.spans === undefined) {
      const ranges = this.core.merges.map(readRange);
      let bottom = 0;
      for (const range of ranges) bottom = Math.max(bottom, range.bottom);
      this.spans = { ranges, bottom };
    }
    return this.spans;
  }

  /**
   * The columns a merge covers, by row. Built once beside the ranges
   * themselves and thrown away with them, since a walk of the rows
   * would otherwise go over every merge of the sheet once per row.
   */
  private get coverage(): Map<number, number[]> {
    const spans = this.merged;
    if (spans.covered === undefined) {
      const covered = new Map<number, number[]>();
      for (const range of spans.ranges)
        for (let row = range.top; row <= range.bottom; row++) {
          const columns = covered.get(row) ?? [];
          for (let col = range.left; col <= range.right; col++)
            columns.push(col);
          covered.set(row, columns);
        }
      spans.covered = covered;
    }
    return spans.covered;
  }

  /** @internal The columns a merge covers on this row; none for most. */
  coveredColumns(row: number): readonly number[] {
    return this.coverage.get(row) ?? [];
  }

  /** @internal How far the cells of one row reach; 0 where none does. */
  rowReach(row: number): number {
    const index = this.cellIndex;
    if (index.shrunk.has(row)) this.measure(index, row);
    return index.reach.get(row) ?? 0;
  }

  /**
   * @internal Whether the sheet holds a row: one storing a cell — with a
   * value or only a format of its own — one the file gives properties to,
   * or one a merge spans. A row merely handed out is not one: compat
   * writes nothing for `getRow(11)`, so there is nothing to find, where
   * ExcelJS keeps the row object it made. A streaming sheet no longer
   * holds a row it has written out, which is what ExcelJS's streaming
   * `findRow` says too (4.4.0, 2026-12-06).
   */
  private holdsRow(row: number): boolean {
    if (!Number.isInteger(row) || row < 1) return false;
    if (this.streamed !== undefined && row <= this.streamedUpTo) return false;
    // The core's own rows, not the index of where the cells are: asking
    // the core costs one lookup, where the index is a walk of the sheet.
    if (this.core.hasRow(row)) return true;
    return this.merged.ranges.some(
      (span) => span.top <= row && row <= span.bottom,
    );
  }

  /** Whether a merge covers the cell, which makes it one to ExcelJS. */
  private covers(row: number, col: number): boolean {
    return this.merged.ranges.some(
      (span) =>
        span.top <= row &&
        row <= span.bottom &&
        span.left <= col &&
        col <= span.right,
    );
  }

  /**
   * The row, where the sheet holds one. Nothing is made, so a row the
   * sheet knows nothing of gives `undefined`, where {@link getRow} hands
   * one out and counts it as reached.
   */
  findRow(row: number): Row | undefined {
    return this.holdsRow(row) ? new Row(this, row) : undefined;
  }

  /**
   * `length` rows from `start`, as a sparse array: a row the sheet does
   * not hold leaves a hole, so read it with `in` rather than by length.
   * ExcelJS slices its own array of rows, so the window is cut to the
   * sheet — `findRows(8, 3)` gives two entries on a nine-row sheet — and
   * a `start` under 1 counts back from the last row, which leaves nothing
   * unless the sheet is shorter than the step back (4.4.0 measured,
   * 2026-12-06).
   */
  findRows(start: number, length: number): Row[] {
    const reach = this.rowCount;
    // Each bound is cut on its own, the way `slice` reads its arguments:
    // `findRows(1, 1.5)` ends at 1.5 cut to 1, not at a length of 1.5.
    const from = sliceIndex(start - 1, reach);
    const upTo = sliceIndex(start - 1 + length, reach);
    const rows: Row[] = [];
    for (let i = from; i < upTo; i++)
      if (this.holdsRow(i + 1)) rows[i - from] = new Row(this, i + 1);
    rows.length = Math.max(upTo - from, 0);
    return rows;
  }

  getRows(start: number, length: number): Row[] | undefined {
    if (length < 1) return undefined;
    const rows: Row[] = [];
    for (let i = start; i < start + length; i++) rows.push(this.getRow(i));
    return rows;
  }

  /**
   * Writes the values after the last row, and gives that row back. With
   * the style `'i'` it takes the format of the row above, as in {@link
   * insertRow}; `'o'` finds no row below the last one and takes none.
   */
  addRow(values: RowInput, style?: string): Row {
    const source = rowStyleSource(style);
    // Asking for the row counts it as handed out, which is where the next
    // `addRow` goes; a row the write turns down must not move that.
    const before = this.touched;
    const row = this.getRow(this.rowCount + 1);
    try {
      row.values = values as RowValues;
    } catch (error) {
      this.touched = before;
      throw error;
    }
    if (source?.from === 'above')
      this.copyRowFormat(row.number - 1, row.number, source.empty);
    return row;
  }

  addRows(rows: readonly RowInput[], style?: string): Row[] {
    rowStyleSource(style); // before the first of them is written
    return rows.map((values) => this.addRow(values, style));
  }

  /**
   * Gives row `to` the format of row `from`: the row's own, its height,
   * and that of each cell it holds — one holding a value or under a merge,
   * and with `empty` one holding only a format too. Where the sheet has no
   * row `from` there is nothing to take, and the row stays as it is.
   */
  private copyRowFormat(from: number, to: number, empty: boolean): void {
    if (!this.holdsRow(from)) return;
    const source = this.core.row(from);
    const taken = new Map<number, CellStyle>();
    const take = (col: number): void => {
      taken.set(col, this.effectiveStyle(this.core.cell(from, col)));
    };
    for (const [col] of this.rowCells(from)) take(col);
    if (empty) for (const col of this.core.rowCells(from)) take(col);
    if (source.hasOwnStyle) {
      this.ownRowStyle(to, fullPatch(source.style));
      this.nameRowParts(to, this.rowParts.get(from) ?? EMPTY_PARTS);
    }
    if (source.height !== undefined) this.getRow(to).height = source.height;
    for (const [col, style] of taken) {
      this.core.cell(to, col).style = fullPatch(style);
      this.cellStyled(to, col);
    }
  }

  /**
   * Removes `count` rows from row `start` on and puts the rows given in
   * their place, as `Array.prototype.splice` does — and as ExcelJS does,
   * except that everything reading the rows that move follows them
   * (apps/docs/migration.md).
   */
  spliceRows(start: number, count: number, ...inserts: RowInput[]): void {
    this.spliceRowsThen(start, count, inserts as RowValues[]);
  }

  /**
   * @internal The same, with a say in what happens once the rows have
   * moved and before the values are written — the one moment at which a
   * merge the move grew over holds what the move made of it.
   */
  private spliceRowsThen(
    start: number,
    count: number,
    inserts: readonly RowValues[],
    moved?: () => void,
  ): void {
    checkWhole('start', start, 1);
    checkWhole('count', count, 0);
    // ExcelJS never moves a conditional formatting's cells and never
    // drops one, so a move that takes a formatting away or folds two
    // into one parts the two lists for good, just as an add does: from
    // then on the same number names a different thing. Watched here,
    // around the move, because afterwards nothing can tell.
    const was = this.cfSignature();
    this.cfBasis ??= was;
    const holding = this.core.extendedConditionalFormats.length > 0;
    const last = start + Math.max(inserts.length, 1) - 1;
    if (last > MAX_ROWS)
      throw new XcellError(
        `a sheet ends at row ${MAX_ROWS}, so row ${last} is no row of it`,
      );
    const delta = inserts.length - count;
    const at = delta > 0 ? start + count : start + inserts.length;
    if (delta !== 0) {
      // The whole write is asked before the move, because a move cannot
      // be taken back: nothing brings deleted rows back, and taking an
      // insert back leaves a reference pushed off the end of the sheet
      // reading `#REF!`. Three asks cover it. The rows that stay where
      // they are are written over and put back. The values that will go
      // through a merge the move grows over are written on that merge's
      // own cell, which sits above the move. What is left lands on rows
      // that are empty once the move has run, so it is written on a
      // sheet of its own.
      //
      // That is the whole of what a write to a new row can turn on: a
      // merge over the move (asked here), a table over it (the new row
      // becomes one of its data rows, which takes anything), an array
      // formula (the move itself refuses to break one) and the value.
      // Anything the core learns to turn a write down for has to be
      // askable before the move for this to hold.
      const staying = Math.min(count, inserts.length);
      if (staying > 0) this.writeRows(start, inserts.slice(0, staying), true);
      this.checkGrownLinks(
        this.placed(start + staying, inserts.slice(staying)),
        at,
        'row',
      );
      this.tryMasters(start + staying, inserts.slice(staying), at);
      // Every row, not only the ones the move makes room for: two of them
      // can each agree with the sheet and not with each other, as an
      // array formula reaching into the row below does.
      this.tryElsewhere(start, inserts);
      if (delta > 0) this.core.insertRows(at, delta);
      else this.core.deleteRows(at, -delta);
      this.shifted(at, delta);
      moved?.();
      // Asked here, right after the move: nothing later can tell, and a
      // write that throws must not leave the sheet moved but unmarked.
      if (holding && this.cfSignature() !== was) this.cfSplicedOver = true;
    }
    // The values are written after the move, so a formula among them
    // reads the cells it names — the move rewrites what was on the sheet
    // already, not what is being put on it, which is ExcelJS's own
    // answer too.
    this.writeRows(start, inserts, false);
  }

  /**
   * Writes, on the sheet itself, the values of the rows the move makes
   * room for that will not land on those rows at all: a merge the move
   * grows over is written on its own top-left cell, which is above the
   * move and stays where it is. The sheet standing in for the new rows
   * knows nothing of that cell, so it is asked here and put back.
   */
  private tryMasters(
    first: number,
    rows: readonly RowValues[],
    at: number,
  ): void {
    const grown = this.core.merges
      .map((ref) => parseRange(ref)!)
      .filter((range) => range.top < at && at <= range.bottom);
    if (grown.length === 0) return;
    const targets: [number, number, CompatCellValue][] = [];
    rows.forEach((values, i) => {
      for (const [col, value] of new Row(this, first + i).plan(values)) {
        const range = grown.find((r) => col >= r.left && col <= r.right);
        if (range) targets.push([range.top, range.left, value]);
      }
    });
    if (targets.length === 0) return;
    const places: [number, number][] = targets.map(([row, col]) => [row, col]);
    const cells = this.snapshotCells(places);
    const state = this.rowState([...new Set(places.map(([row]) => row))]);
    try {
      for (const [row, col, value] of targets)
        this.getCell(row, col).value = value;
    } finally {
      this.restoreCells(cells);
      this.restoreRowState(state);
    }
  }

  /**
   * Writes these rows on a sheet of its own, to see whether they can be
   * written at all. The rows a move makes room for are empty, so the only
   * thing that can turn them down is the values themselves — and asking
   * another sheet asks the write itself, not a list of what it checks.
   */
  private tryElsewhere(first: number, rows: readonly RowValues[]): void {
    if (rows.length === 0) return;
    const spread = rows.map((values, i) =>
      new Row(this, first + i).spread(values),
    );
    const book = new CoreWorkbook();
    const elsewhere = new Worksheet(book.addSheet('S'), book, this.owner);
    // A cell that reads another's formula is only a cell to write where
    // that other cell holds one, so the sheet asked is given the
    // formulas this one holds at those addresses. The group itself is
    // this sheet's: it is made when the row is really written.
    for (const values of spread)
      for (const value of Object.values(values))
        if (
          value !== null &&
          value !== undefined &&
          isSharedFormulaValue(value)
        ) {
          const anchor = this.getCell(value.sharedFormula);
          const formula = anchor.formula;
          if (formula !== undefined)
            elsewhere.getCell(anchor.address).value = { formula };
        }
    spread.forEach((values, i) => {
      elsewhere.getRow(first + i).values = values;
    });
  }

  /**
   * Writes the rows a splice puts in, each starting with no format of its
   * own and no formats on its cells — that is what ExcelJS's splice leaves
   * behind, unlike its plain `row.values` (4.4.0 measured, 2026-11-26).
   * A write the core turns down leaves nothing of any of them, and a
   * trial puts everything back either way.
   */
  private writeRows(
    start: number,
    rows: readonly RowValues[],
    trial: boolean,
  ): void {
    // Emptying the row takes each cell it holds as it stands, even one a
    // merge covers; writing the values goes through the merges' own
    // cells, which can sit in another row. Both are taken down.
    const held: [number, number][] = [];
    const written: [number, number][] = [];
    rows.forEach((values, i) => {
      const row = start + i;
      for (const col of this.core.rowCells(row)) held.push([row, col]);
      for (const [col] of new Row(this, row).plan(values))
        written.push([row, col]);
    });
    const cells = [
      ...this.snapshotCells(held, true),
      ...this.snapshotCells(written),
    ];
    const formats = rows.map((_values, i) => {
      const core = this.core.row(start + i);
      return { own: core.hasOwnStyle, style: core.style };
    });
    const state = this.rowState(rows.map((_values, i) => start + i));
    const undo = (): void => {
      this.restoreCells(cells);
      formats.forEach(({ own, style }, i) => {
        if (own) this.ownRowStyle(start + i, fullPatch(style));
        else this.clearRowStyle(start + i);
      });
      this.restoreRowState(state);
    };
    try {
      rows.forEach((values, i) => {
        this.clearRow(start + i);
        this.getRow(start + i).values = values;
      });
    } catch (error) {
      undo();
      throw error;
    }
    if (trial) undo();
  }

  /**
   * @internal The columns a table owns in this row: a header row's or a
   * totals row's. Excel reads both from the table, and the core only lets
   * the table write them, so emptying a row leaves them where they are.
   */
  /** The rows a table owns in this column: its header's and its totals'. */
  private tableRows(col: number): ReadonlySet<number> {
    const owned = new Set<number>();
    for (const table of this.core.tables) {
      const range = parseRange(table.ref)!;
      if (col < range.left || col > range.right) continue;
      if (table.headerRow) owned.add(range.top);
      if (table.totalsRow) owned.add(range.bottom);
    }
    return owned;
  }

  tableColumns(row: number): ReadonlySet<number> {
    const owned = new Set<number>();
    for (const table of this.core.tables) {
      const range = parseRange(table.ref)!;
      if (
        (table.headerRow && row === range.top) ||
        (table.totalsRow && row === range.bottom)
      )
        for (let col = range.left; col <= range.right; col++) owned.add(col);
    }
    return owned;
  }

  /**
   * Empties a row: its own format goes, and the cells it holds stop being
   * stored at all. ExcelJS's splice builds the row's cells afresh, so they
   * show the column's format and nothing of their own, and a cell the new
   * values do not write is gone with its link (4.4.0 measured,
   * 2026-11-26).
   */
  private clearRow(row: number, written = false): void {
    this.clearRowStyle(row);
    this.rowParts.delete(row);
    this.clearRowCells(row, new Set(), written);
  }

  /**
   * @internal Empties the cells of a row, less the columns `keep` names.
   * `written` is for a row a streaming writer has already put in the
   * file: what the cells held is out, so a shared formula's anchor is
   * let go of rather than holding the row back — the cells that read it
   * are written from the file, not from the anchor still sitting here.
   */
  clearRowCells(row: number, keep: ReadonlySet<number>, written = false): void {
    const owned = this.tableColumns(row);
    for (const col of [...this.core.rowCells(row)]) {
      // A table's header and totals cells are the table's, not the row's:
      // Excel reads them from it, and emptying one is how the table is
      // told to have no total there. A new value aimed at one is still
      // turned down by the core, as it has always been.
      if (owned.has(col) || keep.has(col)) continue;
      const cell = this.core.cell(row, col);
      this.unshare(row, col);
      if (cell.hasOwnHyperlink) cell.hyperlink = undefined;
      if (written) cell.forgetAsWritten();
      else cell.clear();
      this.cellWritten(row, col, true);
    }
  }

  /**
   * @internal What the sheet keeps for a definition to put back: the
   * core column as it holds it (putting the properties back one by one
   * is not the same, since a width set that way says it was the
   * column's own) and every header and key beside the sheet.
   */
  columnSnapshot(column: number): ColumnSnapshot {
    return {
      column: this.core.column(column).snapshot(),
      definitions: [...this.definitions].map(([c, d]) => [c, { ...d }]),
      keys: [...this.keys],
    };
  }

  /** @internal Puts back what {@link columnSnapshot} took. */
  restoreColumnSnapshot(column: number, state: ColumnSnapshot): void {
    this.core.column(column).restore(state.column);
    this.layoutWritten(0, column, true);
    this.definitions.clear();
    for (const [c, definition] of state.definitions)
      this.definitions.set(c, definition);
    this.keys.clear();
    for (const [key, c] of state.keys) this.keys.set(key, c);
  }

  /** @internal What the sheet keeps about one row, for a model to put back. */
  rowSnapshot(row: number): RowState {
    return this.rowState([row]);
  }

  /** @internal The same for several rows, for a column's definition. */
  rowSnapshotOf(rows: readonly number[]): RowState {
    return this.rowState(rows);
  }

  /** @internal Puts back what {@link rowSnapshot} took. */
  restoreRowSnapshot(state: RowState): void {
    this.restoreRowState(state);
  }

  /** What the sheet keeps about these rows, to put back after a refusal. */
  private rowState(rows: readonly number[]): RowState {
    const shared: RowState['shared'] = [];
    for (const row of rows)
      for (const group of this.shareRows.get(row) ?? [])
        for (let col = group.range.left; col <= group.range.right; col++)
          if (group.cells.has(at(row, col))) shared.push({ row, col, group });
    return {
      touched: this.touched,
      parts: rows.map((row) => [row, this.rowParts.get(row)]),
      shared,
    };
  }

  /** Puts back what {@link rowState} took. */
  private restoreRowState(state: RowState): void {
    this.forget();
    for (const [row, named] of state.parts) {
      if (named === undefined) this.rowParts.delete(row);
      else this.rowParts.set(row, named);
    }
    // Writing a cell takes it out of its group; nothing a write does puts
    // a cell into one, so putting the members back is the whole of it.
    for (const { row, col, group } of state.shared) {
      group.cells.add(at(row, col));
      this.shares.set(at(row, col), group);
      add(this.shareRows, row, group);
      add(this.shareColumns, col, group);
    }
    this.touched = state.touched;
  }

  /**
   * Puts a row in at `pos`, moving the rest down, and gives it back. It
   * takes no format unless `style` says where from: `'i'` the row above,
   * `'o'` the row below, their height with it, and `'i+'` or `'o+'` the
   * format of their empty cells as well.
   */
  insertRow(pos: number, value: RowInput, style?: string): Row {
    this.insertRows(pos, [value], style);
    return this.getRow(pos);
  }

  /**
   * The same for several rows at once. With `'i'` each takes the format of
   * the row above them all; with `'o'` the first takes that of the first
   * row below them, the second that of the second, and so on, as in
   * ExcelJS (4.4.0 measured, 2027-01-02).
   */
  insertRows(pos: number, values: readonly RowInput[], style?: string): Row[] {
    const source = rowStyleSource(style);
    this.spliceRows(pos, 0, ...values);
    if (source)
      for (let i = 0; i < values.length; i++)
        this.copyRowFormat(
          source.from === 'above' ? pos - 1 : pos + values.length + i,
          pos + i,
          source.empty,
        );
    return this.getRows(pos, values.length) ?? [];
  }

  /**
   * Removes `count` columns from column `start` on and puts the columns
   * given in their place, the row splice's mirror: everything reading the
   * columns that move follows them, where ExcelJS moves only values and
   * formats (apps/docs/migration.md). Each column is given as its values down
   * the rows, `insert[0]` being row 1 — the sparse-array rule
   * `column.values` follows is not used here, as in ExcelJS.
   */
  spliceColumns(
    start: number,
    count: number,
    ...given: readonly unknown[][]
  ): void {
    const inserts = given as CompatCellValue[][];
    checkWhole('start', start, 1);
    checkWhole('count', count, 0);
    // The row splice's reason, in columns.
    const was = this.cfSignature();
    this.cfBasis ??= was;
    const holding = this.core.extendedConditionalFormats.length > 0;
    const last = start + Math.max(inserts.length, 1) - 1;
    if (last > MAX_COLUMNS)
      throw new XcellError(
        `a sheet ends at column ${columnName(MAX_COLUMNS)} (${MAX_COLUMNS}), so column ${last} is no column of it`,
      );
    const delta = inserts.length - count;
    const at = delta > 0 ? start + count : start + inserts.length;
    if (delta !== 0) {
      // As with the row splice, the whole write is asked before the move,
      // because a move cannot be taken back. What a write to a new column
      // can turn on: a merge the move grows over (asked on that merge's
      // own cell, which stays where it is), a table it grows over (whose
      // header and totals cells are the table's, asked below; its data
      // cells take anything), an array formula (the move itself refuses
      // to break one), the autofilter and the ranges of data validations
      // and conditional formats (which grow and refuse nothing, measured
      // 2026-11-26), and the value (asked on a sheet of its own).
      const staying = Math.min(count, inserts.length);
      if (staying > 0)
        this.writeColumnValues(start, inserts.slice(0, staying), true);
      this.checkGrownLinks(
        columnPlaces(start + staying, inserts.slice(staying)),
        at,
        'col',
      );
      this.checkTableRows(inserts.slice(staying), at);
      this.tryColumnMasters(inserts.slice(staying), at);
      // Every column, for the reason the row splice gives.
      this.tryColumnsElsewhere(inserts, start);
      if (delta > 0) this.core.insertColumns(at, delta);
      else this.core.deleteColumns(at, -delta);
      this.movedColumns(at, delta);
      // The row splice's reason.
      if (holding && this.cfSignature() !== was) this.cfSplicedOver = true;
    }
    this.writeColumnValues(start, inserts, false);
  }

  /**
   * Writes the columns a splice puts in, each starting with no format,
   * header, key, width or outline level of its own — what ExcelJS's
   * splice leaves behind, which keeps only the old column's hidden state
   * (4.4.0 measured, 2026-11-26).
   */
  private writeColumnValues(
    start: number,
    columns: readonly CompatCellValue[][],
    trial: boolean,
  ): void {
    const held: [number, number][] = [];
    const written: [number, number][] = [];
    const rows = new Set<number>();
    const numbers = this.core.rowNumbers();
    columns.forEach((values, i) => {
      const col = start + i;
      for (const row of numbers)
        if (this.core.hasCell(row, col)) {
          held.push([row, col]);
          rows.add(row);
        }
      values.forEach((value, index) => {
        if (value === undefined) return;
        written.push([index + 1, col]);
        rows.add(index + 1);
      });
    });
    const cells = [
      ...this.snapshotCells(held, true),
      ...this.snapshotCells(written),
    ];
    // What the sheet holds for each column, as it holds it: putting the
    // properties back one by one is not the same, since a width set that
    // way says it was the column's own.
    const kept = columns.map((_values, i) => ({
      column: this.core.column(start + i).snapshot(),
      definition: { ...this.columnDefinition(start + i) },
    }));
    const state = this.rowState([...rows]);
    const undo = (): void => {
      this.restoreCells(cells);
      kept.forEach(({ column, definition }, i) => {
        this.core.column(start + i).restore(column);
        this.layoutWritten(0, start + i, true);
        this.keyColumn(start + i, definition.key);
        this.columnDefinition(start + i).header = definition.header;
      });
      this.restoreRowState(state);
    };
    try {
      columns.forEach((values, i) => {
        this.clearColumn(start + i);
        values.forEach((value, index) => {
          // The column was emptied first, so a value that is not there
          // leaves the cell empty rather than writing over it — which
          // is what ExcelJS's `insert[i] || null` comes to as well.
          // Nothing for a cell a merge covers leaves the block its value.
          const cell = this.getCell(index + 1, start + i);
          if (value !== undefined && !leaves(cell, value)) cell.value = value;
        });
      });
    } catch (error) {
      undo();
      throw error;
    }
    if (trial) undo();
  }

  /** Empties a column, as {@link clearRow} empties a row. */
  private clearColumn(col: number): void {
    const core = this.core.column(col);
    // A column stored zero-wide is hidden by that alone, so taking the
    // width away would show it again; the hidden state is the one thing
    // a spliced column keeps.
    const hidden = core.hidden;
    this.ownColumnStyle(col, toCoreStyle({}, this.defaultStyle));
    core.width = undefined;
    core.outlineLevel = 0;
    if (hidden) core.hidden = true;
    this.keyColumn(col, undefined);
    this.columnDefinition(col).header = undefined;
    // The rows the tables read from themselves in this column, read once:
    // a column runs over every row the sheet has.
    const owned = this.tableRows(col);
    for (const row of this.core.rowNumbers()) {
      if (!this.core.hasCell(row, col)) continue;
      if (owned.has(row)) continue;
      this.unshare(row, col);
      const cell = this.core.cell(row, col);
      if (cell.hasOwnHyperlink) cell.hyperlink = undefined;
      cell.clear();
      this.cellWritten(row, col, true);
    }
  }

  /**
   * Says so when a value the move makes room for brings a link of its own
   * into a hyperlink the move grows. A link over a range belongs to the
   * range, which no cell of it may change — and the range only covers the
   * new cell once the move has run.
   */
  private checkGrownLinks(
    places: Iterable<[number, number, CompatCellValue]>,
    at: number,
    axis: 'row' | 'col',
  ): void {
    const grown = this.core.hyperlinks
      .map(({ ref }) => ({ ref, range: parseRange(ref)! }))
      .filter(({ range }) =>
        axis === 'row'
          ? range.top < at && at <= range.bottom
          : range.left < at && at <= range.right,
      );
    if (grown.length === 0) return;
    for (const [row, col, value] of places) {
      if (!linkOf(value)) continue;
      const across = grown.find(({ range }) =>
        axis === 'row'
          ? col >= range.left && col <= range.right
          : row >= range.top && row <= range.bottom,
      );
      if (across)
        throw new XcellError(
          `the hyperlink over ${across.ref} grows over this ${axis === 'row' ? 'row' : 'column'}, and a link on a range can only be changed as a whole`,
        );
    }
  }

  /**
   * Says so when a column the move makes room for would land on a row a
   * table reads from itself. The table grows over the new column, so
   * those cells are the table's from then on and only it may write them
   * — which the core would only say after the move had run.
   */
  private checkTableRows(
    columns: readonly CompatCellValue[][],
    at: number,
  ): void {
    for (const table of this.core.tables) {
      const range = parseRange(table.ref)!;
      if (range.left >= at || at > range.right) continue;
      const owned = [
        ...(table.headerRow ? [{ row: range.top, what: 'header' }] : []),
        ...(table.totalsRow ? [{ row: range.bottom, what: 'totals' }] : []),
      ];
      for (const values of columns)
        for (const { row, what } of owned)
          if (values[row - 1] !== undefined)
            throw new XcellError(
              `a new column grows table "${table.name}" over row ${row}, its ${what} row: Excel reads that cell from the table, so nothing can be written there`,
            );
    }
  }

  /** Where each of these rows' values would go. */
  private *placed(
    first: number,
    rows: readonly RowValues[],
  ): Generator<[number, number, CompatCellValue]> {
    for (const [i, values] of rows.entries())
      for (const [col, value] of new Row(this, first + i).plan(values))
        yield [first + i, col, value];
  }

  /** {@link tryMasters} for a move along the columns. */
  private tryColumnMasters(
    columns: readonly CompatCellValue[][],
    at: number,
  ): void {
    const grown = this.core.merges
      .map((ref) => parseRange(ref)!)
      .filter((range) => range.left < at && at <= range.right);
    if (grown.length === 0) return;
    const targets: [number, number, CompatCellValue][] = [];
    for (const values of columns)
      values.forEach((value, index) => {
        if (value === undefined) return;
        const row = index + 1;
        const range = grown.find((r) => row >= r.top && row <= r.bottom);
        if (range) targets.push([range.top, range.left, value]);
      });
    if (targets.length === 0) return;
    const places: [number, number][] = targets.map(([row, col]) => [row, col]);
    const cells = this.snapshotCells(places);
    const state = this.rowState([...new Set(places.map(([row]) => row))]);
    try {
      for (const [row, col, value] of targets)
        this.getCell(row, col).value = value;
    } finally {
      this.restoreCells(cells);
      this.restoreRowState(state);
    }
  }

  /** {@link tryElsewhere} for columns. */
  private tryColumnsElsewhere(
    columns: readonly CompatCellValue[][],
    first: number,
  ): void {
    if (columns.length === 0) return;
    const book = new CoreWorkbook();
    const elsewhere = new Worksheet(book.addSheet('S'), book, this.owner);
    columns.forEach((values, i) => {
      values.forEach((value, index) => {
        if (value === undefined) return;
        elsewhere.getCell(index + 1, first + i).value = value;
      });
    });
  }

  /**
   * What the sheet knows of its columns after `count` columns were put in
   * or taken out at column `at`.
   */
  private movedColumns(at: number, delta: number): void {
    this.forget();
    this.shiftColumnShares(at, delta);
    const definitions = [...this.definitions];
    this.definitions.clear();
    this.keys.clear();
    for (const [col, definition] of definitions) {
      if (col < at) this.define(col, definition);
      // The columns a delete took with it define nothing any more, and
      // neither do the ones an insert pushes past the last column.
      else if (delta > 0 ? col + delta <= MAX_COLUMNS : col >= at - delta)
        this.define(col + delta, definition);
    }
  }

  /** Puts a column definition back, key and all. */
  private define(column: number, definition: Definition): void {
    this.definitions.set(column, definition);
    if (definition.key !== undefined) this.keys.set(definition.key, column);
  }

  /** {@link shiftShares} for a move along the columns. */
  private shiftColumnShares(from: number, delta: number): void {
    const groups = new Set<Share>();
    for (const [col, set] of this.shareColumns)
      if (col >= from) for (const group of set) groups.add(group);
    const last = delta < 0 ? from - delta - 1 : from - 1;
    for (const group of groups) {
      const { top, left, bottom, right } = group.range;
      const rows = new Set<number>();
      const columns = new Set<number>();
      for (const key of group.cells) {
        const [row, col] = key.split(':');
        this.shares.delete(key);
        rows.add(Number(row));
        columns.add(Number(col));
      }
      for (const row of rows) drop(this.shareRows, row, group);
      for (const col of columns) drop(this.shareColumns, col, group);
      if (left <= last) continue;
      const cells = new Set<string>();
      for (const key of group.cells) {
        const [row, col] = key.split(':');
        cells.add(at(Number(row), Number(col) + delta));
      }
      this.install({
        cells,
        range: { top, left: left + delta, bottom, right: right + delta },
      });
    }
  }

  /**
   * What the sheet knows of its rows after `count` rows were put in or
   * taken out at row `at`: what is read from the sheet is read again, and
   * what compat keeps for itself moves with the rows.
   */
  private shifted(at: number, delta: number): void {
    this.forget();
    this.shiftShares(at, delta);
    const parts = [...this.rowParts];
    this.rowParts.clear();
    for (const [row, named] of parts) {
      if (row < at) this.rowParts.set(row, named);
      // The rows a delete took with it name nothing any more.
      else if (delta > 0 || row >= at - delta)
        this.rowParts.set(row + delta, named);
    }
    if (this.touched >= at)
      this.touched = Math.max(at - 1, this.touched + delta);
  }

  /**
   * The share groups again after the move. One above the edit is untouched,
   * one below it is the same cells at new row numbers, and one the edit
   * reaches into is let go: the merge it stands for has grown or gone, and
   * the group is made again when a merge is (a sheet read from a file has
   * none either).
   */
  private shiftShares(from: number, delta: number): void {
    // Only the groups with a cell at or past the move: a group above it
    // is left exactly as it is, however many of them the sheet has.
    const groups = new Set<Share>();
    for (const [row, set] of this.shareRows)
      if (row >= from) for (const group of set) groups.add(group);
    // The last row the move takes away, or the row above a move that adds.
    const last = delta < 0 ? from - delta - 1 : from - 1;
    for (const group of groups) {
      const { top, left, bottom, right } = group.range;
      const rows = new Set<number>();
      const columns = new Set<number>();
      for (const key of group.cells) {
        const [row, col] = key.split(':');
        this.shares.delete(key);
        rows.add(Number(row));
        columns.add(Number(col));
      }
      for (const row of rows) drop(this.shareRows, row, group);
      for (const col of columns) drop(this.shareColumns, col, group);
      if (top <= last) continue;
      const cells = new Set<string>();
      for (const key of group.cells) {
        const [row, col] = key.split(':');
        cells.add(at(Number(row) + delta, Number(col)));
      }
      this.install({
        cells,
        range: { top: top + delta, left, bottom: bottom + delta, right },
      });
    }
  }

  /**
   * Every row holding a value, or every row down to the last. The first
   * goes over the rows that hold one, so an empty stretch of sheet costs
   * nothing.
   */
  eachRow(options: EachCellOptions | EachRow, callback?: EachRow): void {
    const each = callback ?? (options as EachRow);
    const opts = callback ? (options as EachCellOptions) : undefined;
    // A streaming sheet walks the rows it still holds: the ones it has
    // finished with are not there to be handed out (ExcelJS walks the
    // uncommitted ones too, 4.4.0 measured).
    const first = this.streamedUpTo + 1;
    if (!opts?.includeEmpty) {
      for (const [r] of [...this.filled])
        if (r >= first) each(new Row(this, r), r);
      return;
    }
    const last = this.rowCount;
    for (let r = first; r <= last; r++) each(new Row(this, r), r);
  }

  /**
   * The last row of the sheet: the furthest one holding a value, one the
   * file gives properties to, or one handed out through this sheet.
   */
  get rowCount(): number {
    // Not the index of where the cells are: a row holding one is a row
    // the core stores, so the core's last row covers them all, and a
    // merge is the only thing that reaches past it.
    return Math.max(this.layoutReach.rows, this.touched, this.merged.bottom);
  }

  /** How many rows hold a value. */
  get actualRowCount(): number {
    return this.cellIndex.rows.size;
  }

  get lastRow(): Row | undefined {
    const last = this.rowCount;
    return last === 0 ? undefined : new Row(this, last);
  }

  // ===== columns ===========================================================

  /** @internal The core column, which holds the column's own properties. */
  /**
   * @internal The column, to change. The file says the columns before the
   * rows, so a streaming sheet that has written one refuses it — ExcelJS
   * takes the change and drops it (4.4.0 measured, 2026-11-30).
   */
  changeColumn(column: number): CoreColumn {
    if (this.streamedRows)
      throw new XcellError(
        `a sheet's columns are written before its rows, so column ${column} of "${this.name}" cannot be changed once a row is committed`,
      );
    return this.coreColumn(column);
  }

  coreColumn(column: number): CoreColumn {
    this.fresh();
    return this.core.column(column);
  }

  /**
   * @internal The header and key compat keeps for a column, where it
   * keeps any. Reading must not make one: the sheet lists a column it
   * has a definition for, so asking column 50 for its header would
   * lengthen `columns` to fifty.
   */
  definitionOf(column: number): Definition | undefined {
    return this.definitions.get(column);
  }

  /** @internal The header and key compat keeps for a column, to change. */
  columnDefinition(column: number): Definition {
    let definition = this.definitions.get(column);
    if (!definition) {
      definition = {};
      this.definitions.set(column, definition);
    }
    return definition;
  }

  /**
   * @internal The key a column goes by, set or taken away. A key stands
   * for one column and a column goes by one key, so a key given away to
   * another column is taken off the one that had it — and the key this
   * column used to go by is let go of only while it is still this
   * column's (ExcelJS's `Column.key` setter guards the same way).
   */
  keyColumn(column: number, key: string | undefined): void {
    const definition = this.columnDefinition(column);
    if (
      definition.key !== undefined &&
      this.keys.get(definition.key) === column
    )
      this.keys.delete(definition.key);
    definition.key = key;
    if (key === undefined) return;
    const had = this.keys.get(key);
    if (had !== undefined && had !== column)
      this.columnDefinition(had).key = undefined;
    this.keys.set(key, column);
  }

  /**
   * The key a column goes by, as `column.key = key` sets it. ExcelJS
   * takes whatever is given as the key's value and hands it back
   * untouched; compat keeps the column it stands for, so the column
   * says the key as well, a column has one key at a time and a key
   * stands for one column.
   */
  setColumnKey(key: string, column: Column): void {
    // The arguments were the other way round in compat's streaming
    // sheet until 2026-12-01; a call written that way would quietly
    // key nothing at all, so it is named rather than taken.
    if (typeof key !== 'string' || typeof column?.number !== 'number')
      throw new XcellError(
        'setColumnKey takes the key and then the column, as ExcelJS does: `ws.setColumnKey(key, ws.getColumn(n))`',
      );
    this.keyColumn(column.number, key);
  }

  /**
   * Takes the key away. ExcelJS leaves the column itself saying the key
   * it no longer answers to; compat takes it off both (4.4.0 measured,
   * 2026-12-01).
   */
  deleteColumnKey(key: string): void {
    const column = this.keys.get(key);
    if (column !== undefined) this.keyColumn(column, undefined);
  }

  /** Each keyed column in turn, in the order the keys were given. */
  eachColumnKey(each: (column: Column, key: string) => void): void {
    for (const [key, column] of [...this.keys])
      each(new Column(this, column), key);
  }

  /** @internal The columns that have a key, in column order. */
  *keyedColumns(): Generator<Column> {
    for (const column of [...this.keys.values()].sort((a, b) => a - b))
      yield new Column(this, column);
  }

  getColumnKey(key: string): Column | undefined {
    const column = this.keys.get(key);
    return column === undefined ? undefined : new Column(this, column);
  }

  /** A column by number, by column letter or by key. */
  getColumn(indexOrKey: number | string): Column {
    return new Column(this, this.columnNumber(indexOrKey));
  }

  /**
   * The columns the sheet has definitions for. Reading gives one `Column`
   * per column up to the last one defined or holding a cell.
   */
  get columns(): Column[] {
    const last = Math.max(
      this.extent.maxColumn,
      this.layoutReach.columns,
      ...this.definitions.keys(),
      0,
    );
    const columns: Column[] = [];
    for (let c = 1; c <= last; c++) columns.push(new Column(this, c));
    return columns;
  }

  /**
   * Defines the columns from the first one on, as ExcelJS does: the headers
   * are written into the first rows, a width left out becomes ExcelJS's
   * default of 9, and the keys are what `addRow({…})` then reads.
   */
  set columns(definitions: readonly ColumnDefinition[]) {
    for (const definition of definitions) checkColumnDefinition(definition);
    // Anything here can still be turned down — a width out of range, an
    // outline level above 7, a gradient stop outside the cell, a header
    // too long for a cell — and a half-written set of columns would be
    // worse than none,
    // so everything that changes is taken down first and put back on the
    // way out.
    const before = this.snapshotColumns(definitions);
    try {
      this.writeColumns(definitions);
    } catch (error) {
      this.restoreColumns(before);
      throw error;
    }
  }

  /** What `set columns` is about to change, as the sheet holds it now. */
  private snapshotColumns(definitions: readonly ColumnDefinition[]): {
    definitions: [number, Definition][];
    keys: [string, number][];
    columns: [number, ColumnState][];
    cells: CellSnapshot;
    touched: number;
  } {
    const touched = new Set<number>(definitions.map((_, index) => index + 1));
    for (const { min, max } of this.core.columnRanges())
      for (let c = min; c <= max; c++) touched.add(c);
    const headers: [number, number][] = [];
    definitions.forEach(({ header }, index) => {
      const texts = header === undefined ? [] : [header].flat();
      texts.forEach((_, row) => headers.push([row + 1, index + 1]));
    });
    return {
      definitions: [...this.definitions].map(([c, d]) => [c, { ...d }]),
      keys: [...this.keys],
      columns: [...touched].map((c) => {
        const column = this.coreColumn(c);
        return [
          c,
          {
            width: column.width,
            hidden: column.hidden,
            outlineLevel: column.outlineLevel,
            style: column.style,
          },
        ];
      }),
      cells: this.snapshotCells(headers),
      // Writing a header hands out the rows it goes in, which is where
      // `addRow` writes next; a refused set must not move that.
      touched: this.touched,
    };
  }

  private restoreColumns(before: {
    definitions: [number, Definition][];
    keys: [string, number][];
    columns: [number, ColumnState][];
    cells: CellSnapshot;
    touched: number;
  }): void {
    for (const [c, state] of before.columns) {
      const column = this.coreColumn(c);
      column.style = fullPatch(state.style);
      column.width = state.width;
      column.hidden = state.hidden;
      column.outlineLevel = state.outlineLevel;
    }
    this.restoreCells(before.cells);
    this.definitions.clear();
    for (const [c, d] of before.definitions) this.definitions.set(c, d);
    this.keys.clear();
    for (const [key, c] of before.keys) this.keys.set(key, c);
    this.touched = before.touched;
    this.layoutWritten(0, 0, true);
  }

  private writeColumns(definitions: readonly ColumnDefinition[]): void {
    this.definitions.clear();
    this.keys.clear();
    // ExcelJS throws its column objects away and builds new ones, so the
    // widths, hidden flags and outline levels the old ones had are gone
    // from the file it writes (measured with ExcelJS 4.4.0, 2026-11-26).
    for (const { min, max } of this.core.columnRanges())
      for (let c = min; c <= max; c++) {
        const column = this.coreColumn(c);
        column.hidden = false;
        column.outlineLevel = 0;
        column.width = undefined;
        // The format goes too, as ExcelJS's new column objects carry
        // none. Only the column's own, not the cells' (measured with
        // ExcelJS 4.4.0, 2026-11-26).
        column.style = toCoreStyle({}, this.defaultStyle);
      }
    this.layoutWritten(0, 0, true);
    definitions.forEach((definition, index) => {
      const column = new Column(this, index + 1);
      column.key = definition.key;
      column.width = definition.width ?? 9;
      if (definition.outlineLevel !== undefined)
        column.outlineLevel = definition.outlineLevel;
      if (definition.hidden !== undefined) column.hidden = definition.hidden;
      // The style goes on before the header, so the header cell takes it,
      // which is the order ExcelJS writes a column definition in.
      if (definition.style !== undefined) column.style = definition.style;
      column.header = definition.header;
    });
  }

  /**
   * The widest row: ExcelJS counts cells here, not column properties, and
   * it counts the rows holding a value — a row of nothing but formats is
   * not one, however far its cells reach, while a formatted cell at the
   * end of a row that does hold a value counts (4.4.0 measured,
   * 2026-12-06).
   */
  get columnCount(): number {
    return this.extent.widest;
  }

  /** How many columns hold a value. */
  get actualColumnCount(): number {
    const held = new Set<number>();
    for (const [, columns] of this.filled)
      for (const column of columns) held.add(column);
    return held.size;
  }

  /**
   * The last column {@link columnCount} counts, and nothing on a sheet
   * with none — column properties do not reach it, and neither does a
   * row that holds no value.
   */
  get lastColumn(): Column | undefined {
    const last = this.columnCount;
    return last === 0 ? undefined : new Column(this, last);
  }

  /**
   * @internal The outline level from which a row (column) counts as
   * collapsed: what the sheet says, and 0 where it says none, which is
   * where ExcelJS starts a sheet whatever its groups are.
   */
  saidOutline(axis: 'row' | 'column'): number {
    return this.core.saidOutlineLevel(axis);
  }

  /** Every row's values as a sparse array, itself indexed by row number. */
  getSheetValues(): CompatCellValue[][] {
    const values: CompatCellValue[][] = [];
    this.eachRow((row, number) => {
      values[number] = row.values;
    });
    return values;
  }

  // ===== tables ============================================================

  /**
   * Adds a table, writing its header, data and totals rows to the sheet —
   * ExcelJS does the same and says so: "Any data on the sheet covered by
   * the resulting table … will be overwritten". `ref` is the table's
   * top-left cell, and the rest of the range follows from the columns and
   * the rows. A refused table leaves the sheet exactly as it was.
   */
  addTable(model: TableLike): Table {
    return this.placeTable(planTable(model));
  }

  /** @internal Makes a table of cells that are there, leaving its rows be. */
  putTableOver(model: TableLike): Table {
    return this.placeTable({ ...planTable(model), data: [] });
  }

  private placeTable(plan: TablePlan): Table {
    const { input, footprint, clear, blank, data, styles, results, range } =
      plan;
    // The core turns down a table that lands on another, but the cells go
    // in before it is asked, and clearing a cell in another table's totals
    // row takes that column's total off — a change that lives in the other
    // table's part, where putting the cell back cannot reach it. So where
    // the table goes is settled before anything is written.
    for (const table of this.core.tables) {
      const other = parseRange(table.ref)!;
      if (
        range.left > other.right ||
        range.right < other.left ||
        range.top > other.bottom ||
        range.bottom < other.top
      )
        continue;
      throw new XcellError(
        `cannot place table "${input.name}" over ${input.ref}: it overlaps table "${table.name}" (${table.ref})`,
      );
    }
    // A style written into a cell a merge covers shows on every cell of
    // that block — ExcelJS hands them one style object, and so does
    // compat — so a table that overlapped one would reach outside its
    // own footprint and a refusal could not put that back. The core
    // turns such a table down, but only once the cells are in, so the
    // same word is said here first, before anything is written. Said by
    // the ranges and not cell by cell: a merge may be a million cells
    // wide, and walking one would cost more memory than the whole file.
    for (const ref of this.core.merges) {
      const block = parseRange(ref)!;
      if (
        range.left > block.right ||
        range.right < block.left ||
        range.top > block.bottom ||
        range.bottom < block.top
      )
        continue;
      throw new XcellError(
        `cannot place table "${input.name}" over ${input.ref}: it overlaps the merged range ${ref}`,
      );
    }
    // ExcelJS leaves what stands under an empty table's header where it is;
    // the row Excel keeps there would take it in as data.
    if (blank !== undefined)
      for (let col = range.left; col <= range.right; col++)
        if (this.cellAt(blank, col).value !== null)
          throw new XcellError(
            `cannot place table "${input.name}" with no rows of data: Excel keeps one empty row in such a table, and ${columnName(col)}${blank} is not empty`,
          );
    const before = this.snapshotCells(footprint);
    try {
      // The header and totals cells are the core's to write, and it turns
      // down a totals cell that holds something, so they are emptied here.
      for (const [row, col] of clear) this.cellAt(row, col).value = null;
      for (const { row, col, value } of data)
        this.cellAt(row, col).value = value;
      // A column's `style` goes on before the core is asked, not after:
      // a part the cell turns down (a rotation out of range, say) has to
      // throw while the table is still nothing, or the catch below would
      // put the cells back under a table the core had already taken in.
      // The core keeps a cell's format when it writes the header and
      // totals cells itself, so putting it on first is enough (measured
      // 2026-12-20). ExcelJS reaches the same cells — the header cell,
      // the data cells the rows gave it and the totals cell — and no
      // further: a row shorter than the table leaves the cells past it
      // alone, format and all (`store`, 4.4.0 measured 2026-12-20).
      // Part by part, as ExcelJS assigns them, so a style naming only a
      // font leaves the rest of the cell's format where it was.
      if (styles.some((style) => style !== undefined))
        for (const [row, col] of [
          ...clear,
          ...data.map(({ row, col }) => [row, col] as [number, number]),
        ]) {
          const style = styles[col - range.left];
          if (!style) continue;
          putStyle(this.cellAt(row, col), style);
        }
      this.core.addTable(input);
      this.writeTotalResults(input.name, results);
    } catch (error) {
      this.restoreCells(before);
      throw error;
    }
    // The core wrote the header and totals cells itself. ExcelJS reaches
    // every cell of the footprint while it stores the table, so each one
    // is a cell the sheet has from here — `rowCount` was 4 for a table of
    // a header, two rows and a totals row (4.4.0, 2026-11-27). The last
    // row is said on its own: a row of the table holding no value at all
    // is in no index, and `rowCount` counted it out (ExcelJS said 2 for a
    // header and one empty row where compat said 1, 4.4.0, 2026-11-27).
    for (const [row, col] of footprint) this.cellSettled(row, col);
    this.touch(range.bottom);
    // A new table, even where one of that name was here before and went
    // through the core: nothing of the old one's is this one's. It is
    // keyed by the name ExcelJS knows it by — the file's `name`
    // attribute, which the core holds as `nameAttribute` where the two
    // say different things — so the object handed back is the one
    // `getTable` gives, as ExcelJS hands back the very same object
    // (4.4.0, measured 2026-12-19).
    const key = input.nameAttribute ?? input.name;
    const table = new Table(this, key, blank !== undefined);
    this.setTableObject(key, table);
    return table;
  }

  /**
   * The table of that name, or `undefined`. The name ignores case. The
   * same object comes back each time, as it does in ExcelJS: a row added
   * through one `getTable` is there to commit through the next.
   */
  getTable(name: string): Table | undefined {
    const entry = findTable(this.core.tables, name);
    return entry ? this.tableObject(tableName(entry)) : undefined;
  }

  /** Every table on the sheet, in file order. */
  getTables(): Table[] {
    return this.core.tables.map((table) => this.tableObject(tableName(table)));
  }

  /**
   * Puts a `Table` in, or takes one out, telling the one that was there
   * that it is no longer a table of this sheet: a row left pending on it
   * must not land on whatever takes its name next.
   */
  private setTableObject(name: string, table: Table | undefined): void {
    const key = name.toLowerCase();
    this.tableObjects.get(key)?.detach();
    if (table) this.tableObjects.set(key, table);
    else this.tableObjects.delete(key);
  }

  /** The one `Table` for that name, made the first time it is asked for. */
  private tableObject(name: string): Table {
    const key = name.toLowerCase();
    let table = this.tableObjects.get(key);
    if (!table) {
      // Read from a file, one empty row is how Excel writes a table with none.
      table = new Table(this, name, true);
      this.tableObjects.set(key, table);
    }
    return table;
  }

  /**
   * @internal The values in a table's data rows — no header row, no
   * totals row — which is where `table.addRow` starts from. ExcelJS
   * keeps that list beside the sheet and has none for a table it read
   * from a file; compat reads it back off the cells, so a loaded table
   * can be changed too (apps/docs/migration.md).
   */
  tableStamp(name: string): string {
    const entry = this.tableEntry(name);
    // Everything of the table a change would have to be read against.
    // The core hands out a fresh `TableEntry` object every time, so
    // there is nothing to hold on to: what it says is all there is.
    return [
      entry.ref,
      entry.headerRow,
      entry.totalsRow,
      entry.columns.length,
      ...entry.columns,
    ].join('\u0000');
  }

  tableDataRows(name: string): CompatCellValue[][] {
    const entry = this.tableEntry(name);
    const model = fromCoreTable(entry);
    const range = parseRange(model.tableRef)!;
    const top = range.top + (model.headerRow ? 1 : 0);
    const bottom = range.bottom - (model.totalsRow ? 1 : 0);
    const rows: CompatCellValue[][] = [];
    for (let row = top; row <= bottom; row++) {
      const values: CompatCellValue[] = [];
      for (let col = range.left; col <= range.right; col++)
        values.push(this.cellAt(row, col).value as CompatCellValue);
      rows.push(values);
    }
    return rows;
  }

  /**
   * @internal Writes a table's data rows to the sheet and takes the
   * table to the height they need, as ExcelJS's `table.commit()` does:
   * the rows are written over whatever the cells held, and the cells a
   * shrunken table leaves behind are emptied. Nothing happens until the
   * whole change is settled, so a refused commit leaves the sheet and
   * the table as they were.
   */
  private writeTableRows(name: string, rows: readonly TableRowEdit[]): void {
    const entry = this.tableEntry(name);
    const model = fromCoreTable(entry);
    const was = parseRange(model.tableRef)!;
    const width = model.columns.length;
    for (const [index, values] of rows.entries())
      if (values !== undefined && values.length > width)
        throw new XcellError(
          `row ${index} of table "${model.name}" has ${values.length} values, and the table has ${width} columns`,
        );
    const top = was.top + (model.headerRow ? 1 : 0);
    const bottom =
      was.top +
      (model.headerRow ? 1 : 0) +
      rows.length -
      1 +
      (model.totalsRow ? 1 : 0);
    const resized = bottom !== was.bottom;
    // A totals row moves with the table's last row, so the resize goes
    // first: the data rows are written where the totals cells still
    // stand otherwise. The core carries those cells along, as Excel's
    // Resize does, and ExcelJS writes over whatever the row it grows
    // into holds — so a row the core would pull into the table instead
    // is turned down rather than quietly read one way or the other.
    const movesTotals = resized && model.totalsRow;
    // A print area and the rows a print title repeats are written as
    // ranges the core moves with the totals row, and Excel would leave
    // them as they are. They are not cells, so putting one back is not
    // putting a cell back — the sheet is turned down before anything
    // is written, as a column change does with its own rules.
    if (movesTotals)
      for (const [what, held] of [
        ['a print area', this.pageSetup.printArea],
        ['print titles', this.pageSetup.printTitlesRow],
      ] as const)
        if (held !== undefined)
          throw new XcellError(
            `cannot change how many rows table "${model.name}" has: ${what} of "${this.name}" (${held}) is written as a range the core would move with the totals row, and Excel would leave it as it is`,
          );
    // The row that lands where the totals row stood takes the cells it
    // leaves behind: ExcelJS writes over only the columns the row
    // names, so a short one leaves the old `SUBTOTAL` standing in a
    // data cell (4.4.0, 2026-12-15 measured), while the core carries
    // that cell away with the row. Neither is quietly done.
    if (movesTotals && bottom > was.bottom) {
      const landing = rows[was.bottom - top];
      if (landing !== undefined && landing.length < width)
        throw new XcellError(
          `row ${was.bottom - top} of table "${model.name}" has ${landing.length} of its ${width} values, and it lands where the totals row stood: ExcelJS would leave what the row does not name there`,
        );
    }
    if (movesTotals)
      for (let row = was.bottom + 1; row <= bottom; row++)
        for (let col = was.left; col <= was.right; col++)
          if (this.cellAt(row, col).value !== null)
            throw new XcellError(
              `cannot give table "${model.name}" ${rows.length} rows of data: ${columnName(col)}${row} is not empty, and its totals row would carry what stands there into the table`,
            );
    const range = {
      top: was.top,
      left: was.left,
      bottom: Math.max(bottom, was.bottom),
      right: was.right,
    };
    // Writing into another table's cells changes that table's part, and
    // putting the cell back cannot reach it — so where this one will
    // reach is settled before anything is written, as `addTable` does.
    for (const other of this.core.tables) {
      if (tableName(other) === tableName(entry)) continue;
      const theirs = parseRange(other.ref)!;
      if (
        range.left > theirs.right ||
        range.right < theirs.left ||
        range.top > theirs.bottom ||
        range.bottom < theirs.top
      )
        continue;
      throw new XcellError(
        `cannot give table "${model.name}" ${rows.length} rows of data: it would reach table "${other.name}" (${other.ref})`,
      );
    }
    // Every cell of the rows this reaches, not only the table's own
    // columns: a cell written or moved takes its neighbours out of the
    // shared formula group it anchors, and putting back only the
    // table's width would leave those neighbours spelled out.
    const footprint: [number, number][] = [];
    for (let row = range.top; row <= range.bottom; row++) {
      const seen = new Set<number>();
      for (let col = range.left; col <= range.right; col++) seen.add(col);
      for (const col of this.core.rowCells(row)) seen.add(col);
      for (const col of [...seen].sort((a, b) => a - b))
        footprint.push([row, col]);
    }
    const before = this.snapshotCells(footprint);
    const resize = () =>
      this.core.resizeTable(
        model.displayName,
        `${columnName(range.left)}${was.top}:${columnName(range.right)}${bottom}`,
      );
    // A totals row that moves is moved before the rows are written,
    // since they would otherwise be written where its cells still
    // stand. What comes after can still be turned down — a hyperlink
    // over a range the stand-in workbook does not carry, say — so
    // whether it went through is remembered, and it is put back first.
    let moved = false;
    try {
      if (movesTotals) {
        resize();
        moved = true;
      }
      for (const [index, values] of rows.entries()) {
        // A row left where it was keeps its cells exactly as they are.
        if (values === undefined) continue;
        // Only the columns the row names: ExcelJS leaves the rest alone
        // too, and in a calculated column the core fills them itself.
        for (const [offset, value] of values.entries())
          this.cellAt(top + index, was.left + offset).value = value ?? null;
      }
      // What a shrunken table leaves behind goes empty, as it does in
      // ExcelJS. A table that grew has nothing behind it.
      for (let row = bottom + 1; row <= was.bottom; row++)
        for (let col = range.left; col <= range.right; col++)
          this.cellAt(row, col).value = null;
      // Last, so a refused commit has only cells to put back: undoing a
      // resize can be refused in its turn, and then half of it stands.
      if (resized && !movesTotals) resize();
    } catch (error) {
      // The resize goes back before the cells do, since putting it back
      // moves them again; then every cell of the rows it reached is put
      // back as the sheet spelled it, shared formulas and all.
      if (moved)
        this.core.resizeTable(
          model.displayName,
          `${columnName(was.left)}${was.top}:${columnName(was.right)}${was.bottom}`,
        );
      // A moving totals row is moved before any cell is written, so a
      // resize turned down there leaves nothing to put back — and
      // putting a cell back is an edit in its own right, which a
      // workbook that turned the resize down for being Strict OOXML
      // could no longer save.
      if (moved || !movesTotals) this.restoreCells(before);
      throw error;
    }
    for (const [row, col] of footprint) this.cellSettled(row, col);
    this.touch(range.bottom);
  }

  /**
   * Puts the waiting column changes of a table on the sheet, through the
   * core's own Insert and Delete: the cells to the right of a column
   * going in or out move along with everything that reads them, which is
   * what Excel does to a table column (16.115.2 measured, 2026-12-14) —
   * `=C3` became `=D3`, and a structured reference to a column taken out
   * became `#REF!`. The core moves the **whole sheet column**, while
   * Excel moves only the table's own rows, so a sheet holding anything
   * at or right of the column outside those rows is refused rather than
   * quietly moved (apps/docs/migration.md).
   */
  commitTable(
    name: string,
    edits: readonly TableColumnEdit[],
    given: readonly TableRowEdit[] | undefined,
    stamp: string,
    renameTo: string | undefined,
    final: readonly string[] | undefined,
    totals: readonly TableTotalEdit[],
    style: TableStyleEdit | undefined,
    totalsRow: boolean | undefined,
    headerRow: boolean | undefined,
    buttons: readonly TableButtonEdit[],
    results: readonly TableResultEdit[],
  ): void {
    this.fresh(); // before what this writes counts as all there was
    const entry = this.tableEntry(name);
    // The rows and columns were read against a table; if that is not the
    // table of this name now, they belong nowhere. compat marks its own
    // `removeTable` and `addTable`, but the core can be gone through
    // without compat seeing it.
    if (this.tableStamp(name) !== stamp)
      throw new XcellError(
        `the table ${JSON.stringify(name)} these changes were read from is not the one on the sheet now`,
      );
    const renames = edits.filter(
      (edit): edit is TableColumnRename => edit.kind === 'rename',
    );
    const moves = edits.filter(
      (edit): edit is TableColumnMove => edit.kind !== 'rename',
    );
    // Nothing is committed with only rows to write — unless they move a
    // totals row, which carries the cells between it and its new place
    // along: then the whole commit is tried on the stand-in workbook
    // first, so a formula reading one of them is read off it.
    const model = fromCoreTable(entry);
    const was = parseRange(model.tableRef)!;
    const refuse = (reason: string) => {
      throw new XcellError(
        `cannot change ${moves.length > 0 ? `the columns of table "${model.name}"` : `the rows of table "${model.name}"`}: ${reason}`,
      );
    };
    // The totals row moves sideways with the columns and down with the
    // rows, and each is worked out against the table the other leaves.
    const data =
      was.bottom -
      was.top +
      1 -
      (model.headerRow ? 1 : 0) -
      (model.totalsRow ? 1 : 0);
    // Excel keeps one empty row in a table with no data; one that is
    // there already stays as it is.
    const rows =
      given?.length !== 0
        ? given
        : data === 1 &&
            this.tableDataRows(name)[0]!.every((value) => value === null)
          ? [undefined]
          : [(final ?? model.columns).map(() => null)];
    const alsoHeight = rows !== undefined && rows.length !== data;
    // A commit that writes rows at all, which is what ExcelJS's own
    // writes the totals row over.
    const alsoRows =
      rows !== undefined &&
      (rows.some((values) => values !== undefined) || alsoHeight);
    // ExcelJS writes the whole totals row **by position**: the first
    // column's cell takes its label, or `Total` where it has none, and
    // every other column's takes its function's formula or nothing — a
    // label on one of those is dropped from the cell (4.4.0,
    // 2026-12-15 measured). It writes that row from the part on every
    // commit, so the row moving **down** says the same thing as a
    // column moving sideways: a cell the part does not stand behind is
    // left behind (2026-12-16 measured — a `42` under a column that
    // totals nothing is gone from the row an `addRow` puts it in, and
    // a first cell saying its own thing takes the part's label).
    // Excel opens both files without repairing either, so the two are
    // simply different, and the commit is turned down wherever they
    // would be.
    // What is compared is the **cells**, not what the part says of
    // them: a file may spell a label the cell does not hold, and the
    // cell is what a reader sees. So the columns are walked as this
    // commit leaves them, and each totals cell asked whether it holds
    // what ExcelJS would write there. A commit never moves the row
    // both ways at once (the next refusal says so), so the walk is the
    // columns as they stand wherever the rows are what change.
    // A table a file left with **no data row** is not asked: the core
    // turns any change of its height down outright, and saying what
    // ExcelJS would write in a row that is the table's only one would
    // only stand in the way of that. Nor is one whose totals row goes in
    // this same commit: that is turned down below, saying to commit the
    // toggle on its own.
    if (
      model.totalsRow &&
      totalsRow === undefined &&
      (moves.length > 0 || (alsoRows && data > 0))
    ) {
      const after: (number | undefined)[] = model.columns.map(
        (_, index) => index,
      );
      for (const edit of moves)
        if (edit.kind === 'add') after.splice(edit.index, 0, undefined);
        else after.splice(edit.index, edit.count);
      for (const [place, index] of after.entries()) {
        const column = index === undefined ? undefined : model.columns[index];
        // A column going in brings an empty cell: nothing of the
        // sheet stands where it lands.
        const held: CellValue =
          index === undefined
            ? { kind: 'empty' }
            : this.core.cell(was.bottom, was.left + index).value;
        const called = column?.name ?? 'a column going in';
        if (place === 0) {
          // ExcelJS writes the first cell itself, from the column's
          // label or `Total` where it has none.
          const writes = column?.totalsRowLabel ?? 'Total';
          if (held.kind !== 'string' || held.value !== writes)
            refuse(
              `the totals row would begin with "${called}", which leaves ${holds(held)} in that cell, and ExcelJS writes "${writes}" there`,
            );
        } else {
          // Past the first, ExcelJS writes the column's own total
          // over whatever the cell holds: the part's formula for a
          // `custom` column, a `SUBTOTAL` for a built-in one, and
          // nothing at all for a column that totals nothing (4.4.0,
          // 2026-12-16 measured). Which `SUBTOTAL` stands there is
          // not compared — both libraries write one, and a file may
          // spell the column's name its own way — but a custom
          // formula is compared word for word, because the part's is
          // what ExcelJS puts in the cell, unrewritten.
          const totals = column?.totalsRowFunction;
          const custom =
            totals === 'custom' ? column?.totalsRowFormula : undefined;
          if (totals === undefined) {
            if (held.kind !== 'empty')
              refuse(
                `column "${called}" leaves ${holds(held)} in the totals row, and ExcelJS writes nothing there`,
              );
          } else if (held.kind !== 'formula')
            refuse(
              `column "${called}" leaves ${holds(held)} in the totals row, and ExcelJS writes the column's total there`,
            );
          else if (custom !== undefined && held.formula !== custom)
            refuse(
              `column "${called}" leaves "${held.formula}" in the totals row, and ExcelJS writes "${custom}" there`,
            );
        }
      }
    }
    if (
      edits.length === 0 &&
      renameTo === undefined &&
      final === undefined &&
      totals.length === 0 &&
      buttons.length === 0 &&
      style === undefined &&
      totalsRow === undefined &&
      headerRow === undefined &&
      !this.movesTotalsRow(entry, rows!)
    )
      return this.writeTableRows(name, rows!);
    const held = fromCoreTable(entry).displayName;
    // Whether a column going in has a button to hide: only a table whose
    // part says it has a filter draws one for the column to join. Not
    // whether any column draws one today — a table ExcelJS wrote with
    // every button hidden still has the filter, and the core would give
    // the new column the only button in it.
    // One of the columns going in may bring the filter along, too. A
    // table with no header row has nowhere to draw a button.
    const shows = (edit: TableColumnMove) =>
      edit.kind === 'add' && model.headerRow && edit.more.filterButton;
    const filtered = entry.autoFilter || moves.some(shows);
    const hides = filtered && moves.some((edit) => edit.kind === 'add');
    // compat knows a table by the file's `name`, the core renames what
    // the formulas say, and a file that spells the two differently is
    // read as it is written — so one of those is turned down rather
    // than left answering to a name nobody can look it up by.
    if (renameTo !== undefined && entry.nameAttribute !== undefined)
      throw new XcellError(
        `cannot rename table "${name}": the file calls it ${JSON.stringify(entry.nameAttribute)} and its formulas ${JSON.stringify(entry.name)}, and only the second can be renamed; see https://xcelljs.github.io/xcelljs/migration`,
      );
    if (headerRow !== undefined) {
      // As the totals row toggle is, and for the same reason — and the
      // two may not ride together either: each is worked out against the
      // table as the other leaves it.
      if (
        moves.length > 0 ||
        alsoRows ||
        totals.length > 0 ||
        buttons.length > 0 ||
        totalsRow !== undefined ||
        renames.length > 0
      )
        throw new XcellError(
          `cannot ${headerRow ? 'show' : 'hide'} the header row of table "${model.name}" while its rows, its columns, what they total, their names, their filter buttons or its totals row change: the toggle is worked out against the table as it stands, so commit it on its own, then the rest`,
        );
    }
    if (totalsRow !== undefined) {
      // Everything a commit would be turned down for is said before any
      // of it is written, and that is worked out against the table as it
      // stands: a row or column change moves the row the toggle takes or
      // gives back. So the toggle is committed on its own, as taking a
      // column out already is — but for what the columns total, which
      // the table keeps whether or not the row is shown.
      if (moves.length > 0 || alsoRows || buttons.length > 0)
        throw new XcellError(
          `cannot ${totalsRow ? 'show' : 'hide'} the totals row of table "${model.name}" while its rows, its columns or their filter buttons change: the toggle is worked out against the table as it stands, so commit it on its own, then the rest`,
        );
    }
    let at = was.left;
    if (moves.length > 0) {
      // A column going out takes its totals cell with it and one coming
      // in has an empty one, which is what Excel does and what the core
      // already did (2026-12-15 measured, both ways). What a column
      // totals still waits for the next commit — it is read against the
      // table as it stands, and a column going in or out moves which
      // column that is — but the commit already says so on its own.
      //
      if (model.totalsRow && alsoHeight)
        refuse(
          'its totals row would have to move both ways at once: commit the columns first, then the rows',
        );
      // A column going out cannot be put back as it was — the core gives
      // the column coming back a number of its own and nothing carries
      // its format — so nothing may follow it that could be turned down:
      // a removal is committed on its own, and what else is waiting goes
      // in the next commit. A row taken away counts as such a change
      // too, even where every row left is the array it was read as.
      if (
        moves.some((edit) => edit.kind === 'remove') &&
        moves.length -
          1 +
          renames.length +
          (alsoRows ? 1 : 0) +
          (renameTo === undefined ? 0 : 1) >
          0
      )
        refuse(
          'taking a column out is committed on its own, since the core cannot put one back as it was; commit it first, then the rest',
        );
      at = Math.min(...moves.map((edit) => was.left + edit.index));
      const why = this.whyColumnsAreStuck(at, was) ?? this.whyRulesAreStuck();
      if (why) refuse(why);
      const adds = moves.filter((edit) => edit.kind === 'add').length;
      // The core pushes the sheet's own columns along, and past the last
      // one there is nowhere for what stands there to go.
      const reach = Math.max(
        parseRange(this.core.dimension!)!.right,
        was.right,
      );
      if (reach + adds > COLUMNS)
        refuse(
          `the sheet reaches column ${columnName(reach)}, and a column going in would push it past ${columnName(COLUMNS)}`,
        );
    }
    // The whole commit is tried on a workbook standing in for this one
    // first — the same sheets, formulas, names and tables, the same
    // columns and the same rows — so whatever it would be turned down
    // for is said before this one is touched, and what the change would
    // rewrite is read off it.
    // Only a commit that writes cells needs it, though: the stand-in
    // carries every formula of the workbook, and a commit that writes
    // none — a rename, a style — has nothing for it to find. A column
    // edit always brings rows (`addColumn` and `removeColumns` read
    // them), so this leaves nothing of one untried.
    const moved = movedBy(moves, was.left);
    const rewritten =
      rows === undefined
        ? undefined
        : this.wouldRewrite(model, was, moves, rows, moved, entry);
    if (rewritten)
      throw new XcellError(
        `cannot change ${moves.length > 0 ? `the columns of table "${model.name}"` : `how many rows table "${model.name}" has`}: a formula reads the cells it would move (${rewritten[0]}: ${rewritten[1]}), and Excel would leave it as it is`,
      );
    // The names go last, after every cell this commit writes, so that
    // what they rewrite is what the cells hold by then. Nothing may be
    // turned down by then either, so the core is asked about all of
    // them here, before anything is touched: it says why a rename would
    // be refused without changing a thing, which is the one way to hear
    // about a formula a file spells in a way the core only keeps, or a
    // pivot table reading the table — neither of which the stand-in
    // workbook can carry.
    if (renameTo !== undefined) {
      const why = this.core.whyTableRenameIsStuck(held, renameTo);
      if (why) throw new XcellError(why);
    }
    if (renames.length > 0) {
      const names = model.columns.map((column) => column.name);
      for (const rename of renames) names[rename.index] = rename.name;
      const why = this.core.whyTableColumnsAreStuck(held, names);
      if (why) throw new XcellError(why);
    }
    // A totals cell is written from the table part, which the core keeps
    // saying the same thing as the cell: it is asked here too, since a
    // part the file spells in a way the core only keeps is another thing
    // the stand-in workbook cannot carry.
    for (const { index, total } of totals) {
      const why = this.core.whyTableTotalIsStuck(held, index, total);
      if (why) throw new XcellError(why);
    }
    // And how the table is drawn, for the same reason: the stand-in
    // workbook is built from what the core modelled, so a part spelled
    // in a way it only keeps is only heard about here.
    if (style !== undefined) {
      const why = this.core.whyTableStyleIsStuck(held, toCoreStyleEdit(style));
      if (why) throw new XcellError(why);
    }
    // And which columns draw a filter button: it writes the part alone,
    // so the stand-in workbook has nothing to say about it either.
    for (const { index, on } of buttons) {
      const why = this.core.whyTableFilterButtonIsStuck(held, index, on);
      if (why) throw new XcellError(why);
    }
    // A column going into a filtered table draws no button: ExcelJS
    // splices in the column as it was given, so one with no
    // `filterButton` is written `hiddenButton="1"` (4.4.0, measured
    // 2026-12-16). That writes the table part, which some parts do not
    // let xcelljs write, so it is asked here, before anything moves —
    // of the part itself, since the column it would write is not one of
    // the table's yet.
    if (hides) {
      const why = this.core.whyTableFilterIsStuck(held);
      if (why)
        throw new XcellError(
          `cannot put a column into table "${model.name}", whose filter button it would have to show or hide: ${why.replace(/^[^:]*: /u, '')}`,
        );
    }
    // The toggle writes cells of its own, and it comes with no rows, so
    // no stand-in workbook was built for it. The core's own ask covers
    // everything one would have found there — a cell that cannot be
    // edited, an array formula over it, a merge or another table in the
    // row it would take — and, besides, a structured reference to the
    // totals row, which the stand-in could not carry.
    if (totalsRow !== undefined) {
      const why = this.core.whyTableTotalsRowIsStuck(held, totalsRow);
      if (why) throw new XcellError(why);
    }
    // The header row toggle, for every one of those reasons and, besides,
    // the table's filter and sort state going with the row and a
    // structured reference to the header row.
    if (headerRow !== undefined) {
      const why = this.core.whyTableHeaderRowIsStuck(held, headerRow);
      if (why) throw new XcellError(why);
    }
    for (const edit of moves) {
      this.editTableColumn(model.name, was, edit);
      // The core gives a new table column a button, as Excel does; the
      // part is told right away, while this index is still the one the
      // column went in at — a later move carries the answer along.
      if (hides && edit.kind === 'add')
        this.core.setTableFilterButton(held, edit.index, shows(edit));
    }
    // The rows go in the same step, so a commit they turn down leaves
    // the columns as they were as well. A commit with nothing but names
    // in it reads no row and writes none. Nothing here can be turned
    // down: the stand-in workbook has already said so.
    if (rows !== undefined) this.writeTableRows(name, rows);
    // The totals row next, before the names: a `SUBTOTAL` written here
    // says the column's name as it stands now, and the renames that
    // follow carry it along, as the core carries every other formula.
    // By the name the core knows it by, which is the one the formulas
    // use (`renameTable` below is the same): a file that spells `name`
    // and `displayName` differently would otherwise be looked up under
    // the first and found under neither, writing nothing at all. The
    // table is there — the stamp above settled that.
    // The toggle, which this commit holds on its own: nothing above it
    // has written a cell, and nothing below it has one to write.
    for (const { index, total } of totals)
      this.core.setTableTotal(held, index, total);
    if (totalsRow !== undefined) this.core.setTableTotalsRow(held, totalsRow);
    if (headerRow !== undefined) this.core.setTableHeaderRow(held, headerRow);
    this.writeTotalResults(held, results);
    // How the table is drawn writes no cell, so it can go beside the
    // totals, before the names take the formulas along.
    if (style !== undefined)
      this.core.setTableStyle(held, toCoreStyleEdit(style));
    // The filter buttons write the part alone too.
    for (const { index, on } of buttons)
      this.core.setTableFilterButton(held, index, on);
    // Now the names, over the cells as this commit leaves them: a row
    // that moved carries the name it ends with, not the one it was read
    // with, because the core rewrites it where it now stands.
    if (final !== undefined) this.renameColumns(model.name, final);
    if (renameTo !== undefined) {
      this.core.renameTable(held, renameTo);
      const kept = this.tableObjects.get(name.toLowerCase())!;
      this.tableObjects.delete(name.toLowerCase());
      this.tableObjects.set(renameTo.toLowerCase(), kept);
      kept.renamed(renameTo);
    }
    // Whole columns moved, so what was known of the cells is thrown out.
    this.cellWritten(was.top, at, true);
    this.touch(was.bottom);
  }

  /**
   * Gives the table the column names `final` — one per column, in order
   * — once everything else of the commit has gone in. The core writes
   * the header cell and rewrites every structured reference in the
   * workbook, which is what Excel does.
   *
   * They go in one at a time, and no step of the way may name a column
   * twice — Excel has no such step either. So each is held back until
   * the name it wants is free, and where they wait on one another in a
   * ring one column is given a name no other has to break it.
   */
  private renameColumns(table: string, final: readonly string[]): void {
    const model = fromCoreTable(findTable(this.core.tables, table)!);
    const names = model.columns.map((column) => column.name);
    const waiting = final.flatMap((to, at) =>
      names[at] === to ? [] : [{ was: names[at]!, to }],
    );
    if (waiting.length === 0) return;
    const rename = (from: string, to: string) => {
      this.core.renameTableColumn(model.displayName, from, to);
      names[names.indexOf(from)] = to;
    };
    const taken = (name: string, but: string) =>
      names.some(
        (held) =>
          held.toLowerCase() !== but.toLowerCase() &&
          held.toLowerCase() === name.toLowerCase(),
      );
    while (waiting.length > 0) {
      const at = waiting.findIndex((held) => !taken(held.to, held.was));
      if (at < 0) {
        const stuck = waiting[0]!;
        let spare = 0;
        while (taken(`_${++spare}`, stuck.was));
        rename(stuck.was, `_${spare}`);
        stuck.was = `_${spare}`;
        continue;
      }
      const [done] = waiting.splice(at, 1);
      rename(done!.was, done!.to);
    }
  }

  /** One column change, through the core's own Insert and Delete. */
  private editTableColumn(
    table: string,
    was: CellRange,
    edit: TableColumnMove,
  ): void {
    const held = findTable(this.core.tables, table)!;
    const model = fromCoreTable(held);
    const names = model.columns.map((column) => column.name);
    const range = parseRange(held.ref)!;
    if (edit.kind === 'remove') {
      this.core.deleteColumns(range.left + edit.index, edit.count);
      return;
    }
    const col = range.left + edit.index;
    // A name another column is still giving up in this same commit is
    // left to the last step of the commit, which hands out the names the
    // table ends with: Excel has no step where a table names a column
    // twice, so the column goes in under the one the core gives it.
    const wanted = names.some(
      (held) => held.toLowerCase() === edit.name.toLowerCase(),
    )
      ? undefined
      : edit.name;
    // What stands beside the table moves along, as Excel moves the cells
    // in the table's own rows — on the end as well, where the table used
    // to be taken over whatever was standing there.
    this.core.insertColumns(col, 1);
    if (edit.index === names.length) {
      // A column after the last one is not inside the table, so the
      // table is taken over it. The core names a column it takes in by
      // the header cell, where the table has one.
      if (model.headerRow && wanted !== undefined)
        this.getCell(range.top, col).value = wanted;
      this.core.resizeTable(
        model.displayName,
        formatRange({ ...range, right: col }),
      );
    }
    const made = fromCoreTable(findTable(this.core.tables, table)!).columns;
    // A column the core named itself — one going in the middle, and one
    // going on the end of a table with no header row — takes the name it
    // was given; a header cell has said it already where there is one.
    if (wanted !== undefined && made[edit.index]!.name !== wanted)
      this.core.renameTableColumn(
        model.displayName,
        made[edit.index]!.name,
        wanted,
      );
    // A table with no header row counts its data from its first row,
    // and its totals row is no data row: a value past the last one is
    // left where it is, as ExcelJS leaves it.
    const top = was.top + (model.headerRow ? 1 : 0);
    const last = was.bottom - (model.totalsRow ? 1 : 0);
    for (const [offset, value] of edit.values.entries()) {
      const row = top + offset;
      if (row > last) break;
      const cell = this.getCell(row, col);
      cell.value = value ?? null;
      putStyle(cell, edit.more.style);
    }
    if (model.headerRow) putStyle(this.getCell(was.top, col), edit.more.style);
    const { total, result } = edit.more;
    if (total !== undefined) {
      this.core.setTableTotal(model.displayName, edit.index, total);
      if (result !== undefined && model.totalsRow)
        this.writeTotalResults(model.displayName, [
          { index: edit.index, result },
        ]);
    }
    if (model.totalsRow)
      putStyle(this.getCell(was.bottom, col), edit.more.style);
  }

  /**
   * The whole commit tried on a workbook standing in for this one: the
   * same sheets in the same order, every formula and name of the
   * workbook, and every table of this sheet. What a reference becomes
   * and what the commit would be turned down for are settled by those
   * alone, so the answer is this workbook's — without changing it,
   * which is how a refusal leaves everything as it was. Anything the
   * commit would throw is thrown here; what comes back is the first
   * formula it would rewrite that Excel would leave as it is, or
   * `undefined`.
   */
  /**
   * Keeps what each total comes to beside its formula. Only a formula has
   * a result: a totals cell holding a label or nothing is left alone.
   */
  private writeTotalResults(
    held: string,
    results: readonly TableResultEdit[],
  ): void {
    for (const { index, result } of results) {
      const cell = this.totalsCell(held, index);
      const value = cell.value;
      if (value.kind !== 'formula') continue;
      const { result: _old, ...formula } = value;
      // The core lets nobody write into a totals cell, since Excel reads it
      // from the table; the formula it reads stays as it is here.
      cell.putAsRead(result === undefined ? formula : { ...formula, result });
    }
  }

  /** The totals cell of one column of the table the core calls `held`. */
  private totalsCell(held: string, index: number): CoreCell {
    const { ref } = this.core.tables.find((table) => table.name === held)!;
    const range = parseRange(ref)!;
    return this.core.cell(range.bottom, range.left + index);
  }

  /** @internal What the total of a table's column comes to, if it is said. */
  tableTotalResult(name: string, index: number): CompatResult | undefined {
    const entry = this.tableEntry(name);
    if (!entry.totalsRow) return undefined;
    const value = fromCoreValue(this.totalsCell(entry.name, index).value);
    return typeof value === 'object' && value !== null && 'formula' in value
      ? value.result
      : undefined;
  }

  /** Whether writing `rows` would move the table's totals row. */
  private movesTotalsRow(
    entry: ReturnType<Worksheet['tableEntry']>,
    rows: readonly TableRowEdit[],
  ): boolean {
    const model = fromCoreTable(entry);
    if (!model.totalsRow) return false;
    const was = parseRange(model.tableRef)!;
    const height = was.bottom - was.top + 1 - (model.headerRow ? 1 : 0) - 1;
    return rows.length !== height;
  }

  private wouldRewrite(
    model: TableModel,
    was: CellRange,
    edits: readonly TableColumnMove[],
    rows: readonly TableRowEdit[],
    moved: (col: number) => number | undefined,
    entry: ReturnType<Worksheet['tableEntry']>,
  ): [string, string] | undefined {
    const book = new CoreWorkbook();
    const sheets = new Map<string, Worksheet>();
    for (const sheet of this.workbook.worksheets)
      sheets.set(
        sheet.name,
        new Worksheet(book.addSheet(sheet.name), book, this.owner),
      );
    const mine = sheets.get(this.name)!;
    // Every table of the workbook: this sheet's so that a structured
    // reference reads the same and a change reaching another table is
    // turned down here too, and the others' because a name is the whole
    // workbook's — a rename clashing with one of them is said here.
    // Their header cells go in first and the formulas over them, so a
    // formula standing in one is read as the formula it is.
    for (const sheet of this.workbook.worksheets) {
      const trial = sheets.get(sheet.name)!;
      for (const other of sheet.core.tables) {
        const shape = fromCoreTable(other);
        const where = parseRange(shape.tableRef)!;
        if (shape.headerRow)
          for (const [offset, column] of shape.columns.entries())
            trial.core.cell(where.top, where.left + offset).value = {
              kind: 'string',
              value: column.name,
            };
        // A file may say one total in the cell and another in the
        // table part. ExcelJS writes the part's into the cell as soon
        // as it writes the table, unmoved; the core keeps the cell and
        // moves the part with the columns — and a totals cell carries
        // one formula here, so reading it for the one leaves the other
        // unread. Columns moving would part the two files twice over,
        // so such a table is said before anything is touched. A row
        // change leaves every part formula where it stands (2026-12-16
        // measured), so only a column change asks.
        if (edits.length > 0 && shape.totalsRow)
          for (const [offset, column] of shape.columns.entries()) {
            const part = column.totalsRowFormula;
            const stands = sheet.core.cell(
              where.bottom,
              where.left + offset,
            ).value;
            if (
              part !== undefined &&
              stands.kind === 'formula' &&
              stands.formula !== part
            )
              throw new XcellError(
                `${sheet.name}!${columnName(where.left + offset)}${where.bottom} says ${stands.formula} and table "${shape.displayName}" says ${part} of the same column; a column moving would change only the one in the table part, and ExcelJS writes the part's into the cell`,
              );
          }
        const built = {
          // The name formulas use, which is the one the core keeps the
          // workbook's tables apart by: a file spelling the two
          // differently would otherwise stand here under the wrong one,
          // and a rename clashing with it would go unsaid.
          name: shape.displayName,
          ref: shape.tableRef,
          headerRow: shape.headerRow,
          columns: shape.columns.map((column: { name: string }) => ({
            name: column.name,
          })),
        };
        // A totals row moves as the table's height changes, carrying
        // the cells between it and its new place — so the stand-in
        // needs one, or a formula reading them would go unread. What
        // each column totals is read off the **cells**, not the part:
        // a file may spell a total the core would not write itself
        // (ExcelJS writes a `custom` one into the cell alone), and the
        // cell is what moves. That is also how a totals formula
        // reading the cells the move passes is seen — the core turns
        // the stand-in's resize down for it, saying which formula.
        const totalled = shape.totalsRow
          ? {
              ...built,
              totalsRow: true,
              columns: shape.columns.map((column, offset) => ({
                name: column.name,
                ...totalOf(
                  sheet.core.cell(where.bottom, where.left + offset),
                  column,
                ),
              })),
            }
          : built;
        try {
          trial.core.addTable(totalled);
        } catch (error) {
          // A shape the core turns down altogether — a table a file
          // left with no data row — stands here without the row, so it
          // cannot stop another table's commit. The table this commit
          // is about may not: without its totals row the stand-in
          // would move nothing and see nothing.
          if (shape.displayName === model.displayName) throw error;
          trial.core.addTable(built);
        }
      }
    }
    // Each formula as the core holds it, the array a cell anchors and
    // all: an array is what makes the core turn down a write or a
    // column going through it, so the stand-in has to carry one.
    for (const sheet of this.workbook.worksheets) {
      const trial = sheets.get(sheet.name)!;
      // A totals cell is the table's own, written above from what its
      // column says it totals: the trial turns down a write to one, and
      // it already holds what the real sheet does. The trial's tables
      // are what this is read off, not the real sheet's — a table that
      // stands here **without** its totals row holds that row as data,
      // and its cells have to be copied like any other.
      const totalsRows = trial.core.tables.flatMap((other) => {
        const shape = fromCoreTable(other);
        if (!shape.totalsRow) return [];
        const where = parseRange(shape.tableRef)!;
        return [where];
      });
      const isTotals = (row: number, col: number) =>
        totalsRows.some(
          (where) =>
            row === where.bottom && col >= where.left && col <= where.right,
        );
      for (const spot of sheet.core.cells()) {
        if (spot.formula === undefined) continue;
        if (isTotals(spot.row, spot.col)) continue;
        const held = sheet.core.cell(spot.row, spot.col).value;
        trial.core.cell(spot.row, spot.col).value = {
          kind: 'formula',
          formula: spot.formula,
          ...(held.kind === 'formula' && held.array !== undefined
            ? { array: held.array }
            : {}),
        };
      }
    }
    for (const held of this.workbook.xcelljs.names)
      book.setName(held.name, held.formula, {
        ...(held.sheet === undefined ? {} : { sheet: held.sheet }),
        hidden: held.hidden,
      });
    // The names are not tried here at all: the core says on its own
    // whether one would be refused, without changing anything, and it
    // rewrites a structured reference as Excel does — so a rename is
    // never a formula the change should be turned down for.
    const name = model.displayName;
    const movesTotals = model.totalsRow && this.movesTotalsRow(entry, rows);
    const said = formulasOf(sheets.values(), book);
    for (const edit of edits) mine.editTableColumn(name, was, edit);
    const now = formulasOf(sheets.values(), book);
    // The rest of the commit, read for what it would be turned down for
    // — the rows it is left with, the values they carry, the tables it
    // would reach. The formulas have been read above, so writing over
    // one here says nothing.
    // A totals row the rows move carries the cells between it and its
    // new place along, and what reads them follows — which ExcelJS does
    // not do. So the whole workbook is read again around the rows, bar
    // the cells this commit writes itself: a formula one of them lands
    // on is written over, not rewritten.
    const before = movesTotals ? formulasOf(sheets.values(), book) : undefined;
    // A link over a range is not a cell, so the stand-in carries none
    // of this sheet's — and the core turns a write that would give one
    // of its cells a link of its own down. A commit that only writes
    // rows puts its cells back when that happens, but columns that
    // have moved cannot be put back, so where they do move the links
    // the trial write hands out are read against this sheet's ranges
    // here, before anything is touched.
    // A column going in may have carried a link of its own in above,
    // but it stands in a column no range link of this sheet reaches —
    // one that did would already have been turned down. So the only
    // links worth matching are the ones here, and matching them all
    // costs nothing.
    mine.writeTableRows(name, rows);
    if (edits.length > 0)
      for (const [where, said] of rangeLinksOf(this.core))
        for (const link of mine.core.hyperlinks)
          if (meets(where, parseRange(link.ref)!))
            throw new XcellError(
              `${link.ref} is in the hyperlink over ${said}; it can only be changed as a whole`,
            );
    if (before) {
      const written = writtenBy(model, was, rows, this.name);
      const after = formulasOf(sheets.values(), book);
      for (const [where, text] of before.cells)
        if (!written.has(where) && after.cells.get(where) !== text)
          return [where, text];
      const said = new Map(
        [...after.names].map(([key, name]) => [key, name.formula]),
      );
      for (const [key, held] of before.names)
        if (said.get(key) !== held.formula)
          return [`name ${held.name}`, held.formula];
    }
    return rewrittenAmong(said, now, name, moved, this.name);
  }

  /**
   * Why a rule of the workbook stands in the way of a column change, or
   * `undefined`. The core rewrites the formulas of conditional formats,
   * data validations and print areas as it moves a column, and Excel
   * would leave the ones reaching outside the table's rows as they are
   * (16.115.2 measured, 2026-12-14). A rule is not a cell, so putting a
   * rewritten one back is not the same as putting a cell back: a sheet
   * carrying one is turned down before anything is changed.
   */
  private whyRulesAreStuck(): string | undefined {
    const mine = this.name.toLowerCase();
    for (const sheet of this.workbook.worksheets) {
      const own = sheet.core === this.core;
      const named: [string, unknown][] = [
        ['a conditional format', sheet.core.conditionalFormats],
        ['a conditional format', sheet.core.extendedConditionalFormats],
        ['a data validation', sheet.core.dataValidations],
        [
          'a print area or print titles',
          [
            sheet.pageSetup.printArea,
            sheet.pageSetup.printTitlesRow,
            sheet.pageSetup.printTitlesColumn,
          ].filter((held) => held !== undefined),
        ],
      ];
      for (const [what, held] of named) {
        const text = JSON.stringify(held)?.toLowerCase();
        if (text === undefined || text === '[]') continue;
        // On another sheet only what names this one can be rewritten: a
        // reference says the sheet before a `!`, quoted or not, and one
        // spanning sheets may cover it without naming it.
        if (
          !own &&
          !text.includes(`${mine}!`) &&
          !text.includes(`'${mine.replace(/'/g, "''")}'!`) &&
          !/:[^!]*!/.test(text)
        )
          continue;
        return `${what} of "${sheet.name}" is written as formulas the core would move with the columns, and Excel would leave it as it is`;
      }
    }
    return undefined;
  }

  /**
   * Why the columns from `at` on cannot be moved the way Excel moves a
   * table's own, or `undefined`. The core moves a whole sheet column,
   * Excel only the table's rows, so the two part ways wherever anything
   * else stands there.
   */
  private whyColumnsAreStuck(at: number, table: CellRange): string | undefined {
    const letter = columnName(at);
    const reaches = (range: CellRange) => range.right >= at;
    for (const cell of this.core.cells())
      // A cell stored with nothing in it, as the one a hidden totals row
      // leaves, is the same wherever it stands.
      if (
        cell.col >= at &&
        (cell.row < table.top || cell.row > table.bottom) &&
        this.holds(cell.row, cell.col)
      )
        return `the sheet holds ${cell.address}, outside the table's rows, which Excel would leave where it is`;
    for (const { min, max } of this.core.columnRanges())
      if (max >= at)
        return `column ${columnName(Math.max(min, at))} says how wide or how hidden it is, which Excel leaves where it is`;

    const named: [string, readonly string[]][] = [
      ['a merge', this.core.merges],
      ['a link', this.core.hyperlinks.map((link) => link.ref)],
      ['a note', this.core.notes.map((note) => note.address)],
      ['a data validation', this.core.dataValidations.flatMap((v) => v.ranges)],
      [
        'a conditional format',
        [
          ...this.core.conditionalFormats,
          ...this.core.extendedConditionalFormats,
        ].flatMap((format) => format.ranges),
      ],
      [
        'another table',
        this.core.tables
          .filter((other) => other.ref !== formatRange(table))
          .map((other) => other.ref),
      ],
      ['the sheet filter', this.core.autoFilter ? [this.core.autoFilter] : []],
    ];
    for (const [what, refs] of named)
      for (const ref of refs)
        // A note or a link names one cell, which `parseRange` reads as a
        // range of one.
        if (reaches(parseRange(ref)!))
          return `${what} (${ref}) reaches column ${letter}, and only the cells move`;
    // A picture hangs off a cell, off two, or off nothing at all, and
    // the core moves it with the columns; Excel's table insert leaves it
    // where it is. Which one it is hardly matters here: a sheet with a
    // picture on it is turned down whole.
    if (this.core.images.length > 0)
      return 'the sheet holds a picture, which Excel would leave where it is';
    if (this.core.columnPageBreaks.some((brk) => brk.after >= at))
      return `a page break stands at column ${letter} or after it`;
    // A page break across the rows that reaches only part of the sheet
    // cannot follow a column going in or out — Excel moves its reach
    // along with the edit, which the core does not model — and the core
    // says so wherever the column stands. Everything else it turns a
    // column edit down for is either said here, at or right of the
    // leftmost column this commit touches, or said of the sheet as a
    // whole, which the first column change meets before anything of
    // this commit has been written.
    if (
      this.core.rowPageBreaks.some(
        (brk) => brk.from !== 0 || brk.to < COLUMNS - 1,
      )
    )
      return 'a page break across the rows reaches only part of the sheet, and Excel would move how far it reaches';
    return undefined;
  }

  private tableEntry(name: string): TableEntry {
    const entry = findTable(this.core.tables, name);
    if (!entry)
      throw new XcellError(
        `this sheet no longer holds a table called ${JSON.stringify(name)}`,
      );
    return entry;
  }

  /**
   * Removes a table. Its cells stay, as they do in ExcelJS. The core turns
   * this down while a formula or a defined name still refers to the table,
   * because Excel would make that reference `#REF!` — and a totals row the
   * table wrote itself is such a formula (apps/docs/migration.md).
   */
  removeTable(name: string): void {
    // The core knows the table by the name formulas use; ExcelJS, and so
    // compat, by the one the file's `name` attribute says. A name that
    // finds no table here finds none at all: handing it to the core
    // would take away a table whose `displayName` it matched but whose
    // `name` nobody asked for. ExcelJS leaves that table standing, and
    // an unknown name is a no-op there too (4.4.0, measured 2026-12-19).
    const entry = findTable(this.core.tables, name);
    if (!entry) return;
    this.core.removeTable(entry.name);
    this.setTableObject(tableName(entry), undefined);
  }

  /**
   * Copies a row into the rows below it: `count` copies, pushed in
   * (`insert`) or written over the rows that are there. A copy takes the
   * row's values, its height and the formats of the row and of each cell
   * it holds. ExcelJS copies the same, except that leaving `count` out
   * copies no format at all there, and that its own copy loses a merge
   * the rows below carry (apps/docs/migration.md).
   */
  duplicateRow(row: number, count = 1, insert = false): void {
    checkWhole('row', row, 1);
    checkWhole('count', count, 1);

    if (typeof insert !== 'boolean')
      throw new TypeError('insert must be true or false');
    if (row > this.rowCount)
      throw new XcellError(
        `this sheet has no row ${row}, so there is nothing there to duplicate`,
      );
    const handle = this.getRow(row);
    // A merge the insert grows over has its own cell above the rows
    // being made, and a row written inside it writes that cell — which
    // is the row being copied. Those columns are left out of the copies
    // altogether: the new rows are part of the block, not cells of
    // their own, and writing them would put the copy on the row it came
    // from (an older value, or a formula from before the move).
    const copies = (): RowValues[] => {
      const values = handle.values;
      return Array.from({ length: count }, () => values);
    };
    // A merge the insert grows over has its own cell above the new rows,
    // and a row written inside it writes that cell — which is the row
    // being copied. The cell is taken down the moment the move has made
    // it what it should be, and put back after each write that reaches
    // it: the new rows are part of the block, not cells of their own.
    const grown = insert
      ? this.core.merges
          .map((ref) => parseRange(ref)!)
          .filter((range) => range.top <= row && row + 1 <= range.bottom)
          .map((range) => [range.top, range.left] as [number, number])
      : [];
    let masters: CellSnapshot = [];
    // One call, which asks the whole write before it moves anything and
    // puts the rows back itself if a cell turns the copy down.
    this.spliceRowsThen(row + 1, insert ? 0 : count, copies(), () => {
      masters = this.snapshotCells(grown, true);
    });
    if (insert) {
      this.restoreCells(masters);
      // An insert rewrites the formulas of the rows that stay, the one
      // being copied among them, so the copies are written again from
      // the row as it reads now — `=A5` copied above a row that moved
      // down reads `=A6` on both.
      this.writeRows(row + 1, copies(), false);
      this.restoreCells(masters);
    }
    // Only the values can be turned down, so the formats follow after.
    const source = this.core.row(row);
    const format = source.hasOwnStyle ? source.style : undefined;
    const cells = [...this.core.rowCells(row)].map(
      (col) => [col, this.core.cell(row, col).style] as const,
    );
    for (let i = 0; i < count; i++) {
      const at = row + 1 + i;
      this.getRow(at).height = handle.height;
      if (format) this.ownRowStyle(at, fullPatch(format));
      else this.clearRowStyle(at);
      for (const [col, style] of cells) this.core.cell(at, col).style = style;
      this.cellWritten(at, 0, true);
    }
  }

  // ===== images ============================================================

  /**
   * Puts a picture the workbook was given on this sheet: over a range
   * (`'B2:D6'`), between two corners (`{tl, br}`), or at a corner with a
   * size (`{tl, ext}`). ExcelJS counts columns and rows from 0 here and
   * takes a fraction of one; it keeps that as an offset worked out from
   * the column's own width (apps/docs/migration.md).
   */
  addImage(imageId: number | string, range: string | ImageRangeLike): void {
    // ExcelJS's own `getImages()` declares `imageId` as a string where it
    // hands back the number `addImage` gave out (4.4.0), so a picture
    // read there goes in here without a cast.
    const id = Number(imageId);
    const { data } = this.owner.imageBytes(id);
    const placement = planPlacement(range, this.metrics);
    // ExcelJS holds the bytes once per workbook: an id already written
    // out goes to the part it went into (a background may have put it
    // there), rather than taking a second part.
    const held = this.owner.partOfImage(id);
    const picture = this.core.addImage({
      ...placement,
      data,
      ...(held === undefined ? {} : { part: held }),
    });
    // The part the bytes went into is this picture's id to ExcelJS, which
    // counts the pictures of a workbook rather than its media parts. The
    // core is asked for that one part rather than for every picture it
    // holds, which would cost more with each one added.
    const part = this.core.imagePart(picture);
    if (part !== undefined) this.owner.noteImagePart(part, id);
  }

  /**
   * Puts a picture behind the cells, by the id `wb.addImage` gave out.
   * A second call replaces the first: a sheet has one background, and
   * that is the one ExcelJS writes too (its own `getBackgroundImageId`
   * keeps answering with the first, 4.4.0 measured 2026-12-03).
   */
  addBackgroundImage(imageId: number | string): void {
    const id = Number(imageId);
    // ExcelJS holds the bytes once per workbook, so an id already
    // written out is shown from the part it went into rather than
    // written again — a picture and a background may be one image.
    const held = this.owner.partOfImage(id);
    if (held !== undefined) {
      this.core.setBackgroundImagePart(held);
      return;
    }
    const { data } = this.owner.imageBytes(id);
    this.core.setBackgroundImage(data);
    const part = this.core.backgroundImage;
    if (part !== undefined) this.owner.noteImagePart(part, id);
  }

  /** The id of the picture behind the cells, or `undefined` for none. */
  getBackgroundImageId(): number | undefined {
    const part = this.core.backgroundImage;
    return part === undefined ? undefined : this.owner.imagePart(part);
  }

  /** The pictures on this sheet, as ExcelJS lists them. */
  getImages(): DeepReadonly<ImageModel>[] {
    return this.core.images
      .filter(listedImage)
      .map((entry) =>
        fromCoreImage(
          entry,
          () => this.owner.imagePart(entry.part),
          this.metrics,
        ),
      );
  }

  /**
   * @internal How wide a column and how tall a row are, in the units
   * ExcelJS works an image's corner out with.
   */
  private get metrics(): SheetMetrics {
    return {
      columnWidth: (column) => this.ownColumnWidth(column),
      rowHeight: (row) => this.core.row(row).height,
    };
  }

  /**
   * @internal The width a column asked for, or `undefined` for one it
   * never did. A `<col>` must carry a width, so the core writes the
   * sheet's default on a column given only `hidden` or an outline level;
   * ExcelJS has no such column and says `undefined` there.
   */
  ownColumnWidth(column: number): number | undefined {
    const held = this.coreColumn(column);
    return held.hasOwnWidth ? held.width : undefined;
  }

  /**
   * How the sheet is shown, one object per window the workbook opens in
   * (`<sheetViews>`). Changing the array, or a view in it, changes the
   * sheet, as in ExcelJS.
   */
  get views(): Writable<ViewModel>[] {
    return this.shownViews.give(() =>
      this.unsaidViews === JSON.stringify(this.core.views)
        ? []
        : this.core.views.map((view) => fromCoreView(view)),
    );
  }

  /**
   * @internal The view a sheet made here has before one is said. ExcelJS
   * has none in `views` then, so that `views.push({…})` is the first.
   */
  unsaidViews: string | undefined;

  private readonly shownViews = new Place<Writable<ViewModel>[]>({
    mark: () => JSON.stringify(this.core.views),
    write: (changed) => {
      this.putViews(changed);
      // The first cell past a freeze moves with it, and is said so here.
      this.core.views.forEach(({ pane }, at) => {
        const view = changed[at]!;
        if (view.topLeftCell !== undefined && pane?.topLeftCell !== undefined)
          view.topLeftCell = pane.topLeftCell;
      });
    },
    name: () => `the views of "${this.name}"`,
  });

  set views(views: readonly ViewLike[]) {
    this.putViews(views);
    this.shownViews.assigned(views);
  }

  private putViews(views: readonly ViewLike[]): void {
    this.ahead('views');
    if (!Array.isArray(views))
      throw new XcellError('worksheet views must be an array');
    const held = this.core.views;
    this.core.views = views.map((view, at) => toCoreView(view, at, held[at]));
    this.unsaidViews = undefined;
  }

  // ===== conditional formatting ===========================================

  /**
   * Adds conditional formatting over the cells of `ref`. ExcelJS writes the
   * rule numbers it is given and the core numbers the rules itself, so what
   * carries is the order: the rules are sorted by the number they were
   * given, and written after the rules already on the sheet
   * (apps/docs/migration.md).
   */
  addConditionalFormatting(cf: ConditionalFormattingLike): void {
    // Pinned before the sheet changes, so a later removal can tell.
    this.cfBasis ??= this.cfSignature();
    const held = this.core.extendedConditionalFormats.length > 0;
    const { ranges, rules } = planConditionalFormatting(cf);
    this.core.addConditionalFormat(ranges, rules);
    if (held) {
      // It had 2010 rules already, so ExcelJS put this chunk after them
      // and compat puts it before: the lists part here.
      this.cfAddedOver = true;
      return;
    }
    // Or this very call wrote a 2010 rule over cells a 2007 element
    // already names, which compat reads into that element's chunk while
    // ExcelJS leaves it standing on its own at the end.
    const refs = new Set(
      this.core.conditionalFormats.map((one) => one.ranges.join(' ')),
    );
    if (
      this.core.extendedConditionalFormats.some((one) => refs.has(one.ranges))
    )
      this.cfAddedOver = true;
  }

  /**
   * Which 2007 conditional formatting elements the sheet held when its
   * grouping was last known to line up with ExcelJS's, so a later call
   * can tell whether the grouping has moved under it.
   */
  private cfBasis: string | undefined;

  /**
   * Whether a formatting was added to this sheet while it held Excel
   * 2010 rules of its own. ExcelJS puts a new chunk at the **end** of
   * the array it grouped once; compat works the grouping out from the
   * file each time, where a 2007 element comes before the 2010 ones. So
   * the lists part from that moment on, whatever the cells say, and no
   * later removal can line them up again.
   */
  private cfAddedOver = false;

  /**
   * Whether a move took a conditional formatting off this sheet, or
   * folded two of them together, while it held Excel 2010 rules of its
   * own. ExcelJS moves neither the cells nor the list, so its array
   * still holds what went: the lists part from that moment, and no
   * later removal can line them up again.
   */
  private cfSplicedOver = false;

  /**
   * What the sheet's grouping is made of now, as one string to compare:
   * for each chunk, the 2007 element it speaks for and the Excel 2010
   * rules that joined it. The cells are left out on purpose — they
   * move with a splice and the grouping does not have to — but what
   * the chunks are made of is exactly what a number names, so a change
   * to it is a change a number can feel. A deletion that brings a 2010
   * rule's cells onto a 2007 element's cells, say, folds the two into
   * one chunk without touching a single element, and only this tells.
   */
  private cfSignature(): string {
    const { groups, extendedAt } = groupConditionalFormats(
      this.core.conditionalFormats,
      this.core.extendedConditionalFormats,
      this.core.extendedConditionalFormatTwins,
    );
    const elements = coreElementsOf(this.core.conditionalFormats);
    return groups
      .map(
        (_, at) =>
          `${elements[at] ?? '-'}:${(extendedAt.get(at) ?? [])
            .map((one) => `${one.format}.${one.rule}`)
            .join('+')}`,
      )
      .join(',');
  }

  /**
   * Stops an index or filter removal where the grouping may no longer
   * be the one ExcelJS would have. ExcelJS groups **once**, when the
   * file is read, and then splices its own array; compat works the
   * grouping out from the sheet each time. While the sheet holds Excel
   * 2010 rules of their own, a change to the 2007 elements can move
   * them to other groups — a sheet left with no 2007 element at all
   * even switches to the branch that keeps each `<x14:conditionalFormatting>`
   * apart — so the same number would name something else. Rather than
   * take the wrong one, this is refused by name (apps/docs/migration.md).
   */
  private checkConditionalGrouping(): void {
    const now = this.cfSignature();
    this.cfBasis ??= now;
    if (this.cfBasis === now && !this.cfAddedOver && !this.cfSplicedOver)
      return;
    const extended = this.core.extendedConditionalFormats;
    const refs = new Set(
      this.core.conditionalFormats.map((one) => one.ranges.join(' ')),
    );
    // Only a 2010 format that could land somewhere else matters, and
    // only where the sheet has had things **taken away**. One 2010
    // format alone, holding one rule, over cells no 2007 element names,
    // sits last in the list either way and moves up by as much as
    // ExcelJS's own would: its place still answers to the same thing.
    // After something is **added** it does not, so `cfAddedOver` is not
    // cleared here.
    const settled =
      !this.cfSplicedOver &&
      (extended.length === 0 ||
        (!this.cfAddedOver &&
          extended.length === 1 &&
          extended[0]!.rules.length === 1 &&
          !refs.has(extended[0]!.ranges)));
    if (settled) {
      this.cfBasis = now;
      return;
    }
    throw new XcellError(
      '@xcelljs/compat cannot remove the conditional formatting by its place: the sheet holds Excel 2010 rules (x14) and the grouping has moved since it was read, so the places are no longer the ones ExcelJS would give; see https://xcelljs.github.io/xcelljs/migration',
    );
  }

  /**
   * The sheet's conditional formatting, one entry per
   * `<conditionalFormatting>` of the file, as ExcelJS models it. Changing
   * the array changes the sheet.
   */
  get conditionalFormattings(): Writable<ConditionalFormattingModel>[] {
    // The places this hands out are the ones a removal is asked by, so
    // this is where the grouping it must keep matching is pinned.
    this.cfBasis ??= this.cfSignature();
    return this.formattings.give(() => {
      const held = this.heldFormattings();
      this.cfTold = held.map((one) => JSON.stringify(one));
      return held;
    });
  }

  set conditionalFormattings(
    formattings: readonly ConditionalFormattingLike[],
  ) {
    if (!Array.isArray(formattings))
      throw new XcellError('conditional formattings must be an array');
    // Read first, so that what is there is told apart from what is new.
    void this.conditionalFormattings;
    this.putFormattings(formattings);
    this.formattings.assigned(formattings);
  }

  private heldFormattings(): DeepReadonly<ConditionalFormattingModel[]> {
    return fromCoreConditionalFormats(
      this.core.conditionalFormats,
      this.core.extendedConditionalFormats,
      this.core.extendedConditionalFormatTwins,
    );
  }

  /**
   * What each entry of the array handed over says, in the sheet's order.
   * Nothing where the sheet groups them another way, and the array has to
   * be read again before it can be changed.
   */
  private cfTold: readonly string[] | undefined;

  private readonly formattings = new Place<
    Writable<ConditionalFormattingModel>[]
  >({
    mark: () =>
      this.cfTold === undefined
        ? Symbol('unread')
        : JSON.stringify(this.heldFormattings()),
    write: (changed) => this.putFormattings(changed),
    name: () => `the conditional formatting of "${this.name}"`,
  });

  /** Takes out the entries that went, and adds the new ones at the end. */
  private putFormattings(changed: readonly ConditionalFormattingLike[]): void {
    const was = this.cfTold!;
    const said = changed.map((one) => JSON.stringify(one));
    const stay = new Set<number>();
    was.forEach((one, at) => {
      if (one === said[stay.size]) stay.add(at);
    });
    const added = changed.slice(stay.size);
    if (stay.size < was.length && added.length > 0)
      this.checkReplaced(was, stay, said.slice(stay.size));
    for (const one of added) planConditionalFormatting(one);
    if (stay.size === 0 && was.length > 0) this.removeConditionalFormatting();
    else if (stay.size < was.length)
      this.removeConditionalFormatting((_, at) => stay.has(at));
    for (const one of added) this.addConditionalFormatting(one);
    this.cfTold =
      this.heldFormattings().length === said.length ? said : undefined;
  }

  /**
   * Refuses to put an entry in the place of another where that would not
   * come out as said: a new rule ranks after the ones that stay, and has
   * nothing of the Excel 2010 half of the one it replaces. An entry that
   * says what it said is not written again either, since that could only
   * lose what compat does not read of it.
   */
  private checkReplaced(
    was: readonly string[],
    stay: ReadonlySet<number>,
    added: readonly string[],
  ): void {
    const ranks = (kept: boolean) =>
      was
        .filter((_, at) => stay.has(at) === kept)
        .flatMap((one) => (JSON.parse(one) as ConditionalFormattingModel).rules)
        .map((rule) => rule.priority);
    if (
      this.core.extendedConditionalFormats.length > 0 ||
      this.core.extendedConditionalFormatTwins.size > 0 ||
      added.some((one) => was.includes(one)) ||
      Math.max(0, ...ranks(true)) > Math.min(...ranks(false))
    )
      throw new XcellError(
        '@xcelljs/compat cannot change a conditional formatting in place here: written again, its rules would rank after the others, or lose what Excel 2010 added to them. Take it out with `removeConditionalFormatting` and add it with `addConditionalFormatting`; see https://xcelljs.github.io/xcelljs/migration',
      );
  }

  /**
   * Removes conditional formatting from the sheet. A **number** takes
   * the one at that place in {@link conditionalFormattings} — counted
   * as `Array.prototype.splice` counts, so a negative number counts from
   * the end and one past the end takes nothing. A **function** is a
   * filter in the ExcelJS sense: what it says yes to **stays**, and the
   * rest goes. Anything else, `undefined` among them, takes them all.
   */
  removeConditionalFormatting(): void;
  removeConditionalFormatting(index: number): void;
  removeConditionalFormatting(
    keeps: (
      one: DeepReadonly<ConditionalFormattingModel>,
      at: number,
      all: DeepReadonly<ConditionalFormattingModel[]>,
    ) => unknown,
  ): void;
  removeConditionalFormatting(filter: unknown): void;
  removeConditionalFormatting(filter?: unknown): void {
    if (typeof filter === 'number' || typeof filter === 'function') {
      this.checkConditionalGrouping();
      // The place in this list is not the element's place in the file:
      // an element whose rules compat reads none of (every one of them
      // written under markup it does not model) is no formatting here
      // and every one of ExcelJS's. The core is told which element.
      const entries = this.core.conditionalFormats;
      const { groups: held, extendedAt } = groupConditionalFormats(
        entries,
        this.core.extendedConditionalFormats,
        this.core.extendedConditionalFormatTwins,
      );
      const elements = coreElementsOf(entries);
      const going: number[] =
        typeof filter === 'number'
          ? [spliceAt(filter, held.length)].filter((at) => at !== undefined)
          : // Everything the filter says is asked before anything goes:
            // it may throw, and then the sheet is as it was.
            held
              .map((one, at) =>
                (filter as (one: unknown, at: number, all: unknown) => unknown)(
                  one,
                  at,
                  held,
                )
                  ? undefined
                  : at,
              )
              .filter((at) => at !== undefined);
      // A group may be a 2007 element, an Excel 2010 format of its own,
      // or both over the same cells. Each half is named to the core in
      // the one call, which plans them together: a refusal on either
      // leaves the sheet as it was.
      const parts: number[] = [];
      // An Excel 2010 format's rules can land in different groups, so
      // gather the rules going and ask for a format only once all of
      // its own rules are among them.
      const rulesGoing = new Map<number, Set<number>>();
      for (const at of going) {
        const element = elements[at];
        if (element !== undefined) parts.push(element);
        for (const one of extendedAt.get(at) ?? []) {
          const set = rulesGoing.get(one.format);
          if (set) set.add(one.rule);
          else rulesGoing.set(one.format, new Set([one.rule]));
        }
      }
      // Each rule by name. Whether that empties its element — and so
      // whether the element goes whole, wrappers weighed and all — is
      // the core's to say: it alone counts the rules a 2007 twin speaks
      // for, which this list does not show.
      const ruleGoing: { format: number; rule: number }[] = [];
      for (const [format, rules] of rulesGoing)
        for (const rule of rules) ruleGoing.push({ format, rule });
      // ExcelJS's own array, after this splice, in compat's terms.
      const would = held
        .filter((_, at) => !going.includes(at))
        .map((one) => JSON.stringify(one));
      if (parts.length > 0 || ruleGoing.length > 0)
        this.core.removeConditionalFormats(parts, [], ruleGoing);
      // The core took what was asked, so now ask the sheet what the
      // grouping is and see whether it is still the one ExcelJS would
      // have. Taking a group away usually leaves the rest where they
      // were, and then the next removal by number may go ahead; where
      // it does not (a 2010 rule that joined a 2007 chunk now standing
      // on its own, say), the basis is left stale and the next one is
      // refused as before. Nothing can shift a ref inside this one
      // call, so comparing what the groups say is sound here.
      const now = fromCoreConditionalFormats(
        this.core.conditionalFormats,
        this.core.extendedConditionalFormats,
        this.core.extendedConditionalFormatTwins,
      ).map((one) => JSON.stringify(one));
      if (
        now.length === would.length &&
        now.every((one, at) => one === would[at])
      )
        this.cfBasis = this.cfSignature();
      return;
    }
    // The whole sheet in one go: the core takes rules off by the cells
    // they cover, and taking a formatting off one range at a time would
    // leave the rest of it with its formulas pointing somewhere else.
    this.core.removeConditionalFormat('A1:XFD1048576');
    // Both libraries now hold an empty list, so whatever had parted
    // them is behind them: the numbers answer to the same nothing.
    this.cfAddedOver = false;
    this.cfSplicedOver = false;
    this.cfBasis = this.cfSignature();
  }
}

/** What a sheet asks its workbook about the pictures it holds. */
export interface ImageHolder {
  /** The workbook the sheet is in (`ws.workbook`). */
  readonly book: Workbook;
  /** Takes a sheet out of the workbook (`ws.destroy()`). */
  removeSheet(sheet: { readonly core: CoreWorksheet }): void;
  /** What a sheet is ordered by (`ws.orderNo`), and putting it elsewhere. */
  orderNo(sheet: CoreWorksheet): number;
  setOrderNo(sheet: CoreWorksheet, to: number): void;
  imageBytes(id: number): { data: Uint8Array; extension: string };
  /** An empty workbook, to try something in. */
  scratch(): Workbook;
  /** Says which id the bytes in a part were added under. */
  noteImagePart(part: string, id: number): void;
  /** The id for a picture's media part, counting from 0 as ExcelJS does. */
  imagePart(part: string | undefined): number;
  /** The part an id's bytes are already in, if they are in one. */
  partOfImage(id: number): string | undefined;
}

/** ExcelJS members of a worksheet that compat does not carry yet. */
/**
 * @internal What ExcelJS's `protect(password, options)` says in the core's
 * words, which the streaming writer says too (`src/stream.ts`).
 */
/**
 * The row a cell address names, or nothing where it names no cell: the
 * sheet's notes and links are listed by address, and the rows they belong
 * to are what a streaming sheet writes them with.
 */
export function rowOf(address: string): number | undefined {
  return parseAddress(address)?.row;
}

export function protectOptions(
  password: string | undefined,
  options: CompatProtectOptions,
): ProtectOptions {
  for (const key of Object.keys(options))
    if (!PROTECT_OPTIONS.includes(key))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in protect options yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
  const { objects, scenarios, ...rest } = options as CompatProtectOptions & {
    objects?: boolean;
    scenarios?: boolean;
  };
  return {
    // ExcelJS builds the protection afresh on every call and hashes only
    // when it is given a password, so a bare `protect()` after a password
    // leaves the sheet protected without one (4.4.0 source and measured,
    // 2026-11-26).
    password: password ?? '',
    // Unasked, ExcelJS writes neither, so shapes and scenarios stay
    // editable on a sheet it protected — where Excel's own Protect Sheet
    // locks them (apps/docs/migration.md). Its own names for them are
    // `objects` and `scenarios`.
    editObjects: objects ?? true,
    editScenarios: scenarios ?? true,
    ...rest,
    ...(rest.spinCount === undefined
      ? {}
      : { spinCount: spins(rest.spinCount) }),
  };
}

/**
 * Where `Array.prototype.slice` counts an index from, over `reach` rows:
 * a fraction is cut towards zero and anything that is not a number is
 * nothing, as the language reads a slice's bounds; one below zero counts
 * back from the end, one past the end stops there. `findRows` is a slice
 * of ExcelJS's own row array, so it counts the same — `findRows(1, 1.5)`
 * gives one row there, and `findRows(1.5, 2)` the first two (4.4.0
 * measured, 2026-12-06).
 */
function sliceIndex(index: number, reach: number): number {
  const whole = Number.isNaN(index) ? 0 : Math.trunc(index);
  return whole < 0 ? Math.max(reach + whole, 0) : Math.min(whole, reach);
}

/** The sheet's merges as they are kept here: spelled out, and by row. */
interface Spans {
  ranges: CellRange[];
  bottom: number;
  /** The columns each row is covered at, worked out on the first ask. */
  covered?: Map<number, number[]>;
}

/** The last column of a sheet, which a change cannot push a cell past. */
const COLUMNS = 16384;

export const PENDING_WORKSHEET = [] as const;

definePending(Worksheet.prototype, PENDING_WORKSHEET);

/**
 * The formula with what a table reference may turn into taken out: the
 * references the table's own name opens (`T[Q2]`, `T[[Q2]:[Q3]]`) and
 * the `#REF!` one leaves behind when its column goes. What is left is
 * the part a column change must not have touched.
 */
function asideFromTable(formula: string, table: string): string {
  const lower = formula.toLowerCase();
  const name = table.toLowerCase();
  let out = '';
  let at = 0;
  while (at < formula.length) {
    // A string is text, whatever it spells: `"T[" & SUM(C1:C10) & "]"`
    // says nothing about the table.
    if (formula[at] === '"') {
      let end = at + 1;
      while (end < formula.length)
        if (formula[end] !== '"') end += 1;
        // Two of them in a row are one quote inside the string.
        else if (formula[end + 1] === '"') end += 2;
        else break;
      out += formula.slice(at, end + 1);
      at = end + 1;
      continue;
    }
    if (lower.startsWith('#ref!', at)) {
      at += 5;
      continue;
    }
    const before = at === 0 ? ' ' : formula[at - 1]!;
    if (
      lower.startsWith(name, at) &&
      formula[at + name.length] === '[' &&
      // A name is a word of its own: `ST[x]` is not this table's.
      !/[A-Za-z0-9_.]/.test(before)
    ) {
      let depth = 0;
      let end = at + name.length;
      for (; end < formula.length; end++) {
        if (formula[end] === '[') depth++;
        else if (formula[end] === ']' && --depth === 0) break;
      }
      at = end + 1;
      continue;
    }
    out += formula[at];
    at += 1;
  }
  return out;
}

/** The formulas and names a column change is read against. */
interface FormulasHeld {
  /** Each formula, by the sheet and cell it is in. */
  readonly cells: Map<string, string>;
  /** Each name of the workbook, by the sheet it belongs to and its own. */
  readonly names: Map<string, DefinedName>;
}

/**
 * The first formula a column change rewrote that Excel would have left
 * as it was, or `undefined`. The core moves a whole sheet column and
 * rewrites every reference that follows it; Excel moves the table's
 * own rows, so a reference reaching outside them stays as it is
 * (16.115.2 measured, 2026-12-14: `SUM(C1:C10)` did not move while
 * `=C3` became `=D3`). Telling the two apart needs the references
 * themselves, so anything rewritten is turned down — except what the
 * table's own name says, where the two agree: a structured reference
 * stays as it is when a column goes in, and becomes `#REF!` when the
 * column it names goes out, which is what Excel writes.
 */
function rewrittenAmong(
  before: FormulasHeld,
  now: FormulasHeld,
  table: string,
  moved: (col: number) => number | undefined,
  sheet: string,
): [string, string] | undefined {
  for (const [where, text] of before.cells) {
    const cut = where.lastIndexOf('!');
    let to = where;
    // A cell of this sheet moves with the columns, so it is read where
    // the change puts it, each one without what the table's own name
    // may turn into.
    if (where.slice(0, cut) === sheet) {
      const spot = parseRange(where.slice(cut + 1))!;
      const col = moved(spot.left);
      // A cell of a column taken out goes with it, as it does in Excel.
      if (col === undefined) continue;
      to = `${sheet}!${columnName(col)}${spot.top}`;
    }
    const said = now.cells.get(to);
    if (
      said === undefined ||
      asideFromTable(said, table) !== asideFromTable(text, table)
    )
      return [where, text];
  }
  for (const [key, held] of before.names) {
    // A name that pointed at the column taken out is gone altogether.
    const said = now.names.get(key);
    if (
      said === undefined ||
      asideFromTable(said.formula, table) !==
        asideFromTable(held.formula, table)
    )
      return [`name ${held.name}`, held.formula];
  }
  return undefined;
}

/**
 * Where a column of this sheet stands once the changes have gone in, or
 * `undefined` where it is one of those taken out: the core moves a whole
 * sheet column, so each change in turn pushes what follows it along.
 */
function movedBy(
  edits: readonly TableColumnMove[],
  left: number,
): (col: number) => number | undefined {
  return (col) => {
    let at = col;
    for (const edit of edits) {
      const first = left + edit.index;
      if (edit.kind === 'add') {
        if (at >= first) at += 1;
      } else if (at >= first + edit.count) at -= edit.count;
      else if (at >= first) return undefined;
    }
    return at;
  };
}

/** Every formula and name of a workbook, which a change is read against. */
/**
 * The addresses a commit writing `rows` puts something in: each value a
 * row names, the rows a shrinking table leaves behind, and the band the
 * totals row moves through. A formula in one of them is written over,
 * so it is no rewrite.
 */
function writtenBy(
  model: TableModel,
  was: CellRange,
  rows: readonly TableRowEdit[],
  sheet: string,
): Set<string> {
  const written = new Set<string>();
  const top = was.top + (model.headerRow ? 1 : 0);
  const at = (row: number, col: number) =>
    written.add(`${sheet}!${columnName(col)}${row}`);
  for (const [index, values] of rows.entries()) {
    if (values === undefined) continue;
    for (const offset of values.keys()) at(top + index, was.left + offset);
  }
  // Only a table with a totals row gets here, since only one has a
  // row that moves.
  const bottom = top + rows.length;
  for (
    let row = Math.min(bottom, was.bottom);
    row <= Math.max(bottom, was.bottom);
    row++
  )
    for (let col = was.left; col <= was.right; col++) at(row, col);
  return written;
}

/** Whether two ranges share a cell. */
function meets(one: CellRange, other: CellRange): boolean {
  return (
    Math.max(one.top, other.top) <= Math.min(one.bottom, other.bottom) &&
    Math.max(one.left, other.left) <= Math.min(one.right, other.right)
  );
}

/** Every link of a sheet that covers more than one cell, with its ref. */
function rangeLinksOf(core: CoreWorksheet): [CellRange, string][] {
  const found: [CellRange, string][] = [];
  for (const link of core.hyperlinks) {
    const where = parseRange(link.ref)!;
    if (where.top !== where.bottom || where.left !== where.right)
      found.push([where, link.ref]);
  }
  return found;
}

/**
 * Gives a cell the parts of a column's style as they were read and
 * checked, not read again: a getter could hand over something else.
 */
function putStyle(
  cell: Cell,
  style: readonly (readonly [string, unknown])[],
): void {
  for (const [part, value] of style)
    (cell as unknown as Record<string, unknown>)[part] = value;
}

/** What a totals cell holds, said in a refusal. */
function holds(value: CellValue): string {
  switch (value.kind) {
    case 'empty':
      return 'nothing';
    case 'string':
      return `"${value.value}"`;
    case 'formula':
      return `the formula ${value.formula}`;
    default:
      return 'a value of its own';
  }
}

/** What a totals cell says its column totals, for the stand-in. */
function totalOf(
  cell: ReturnType<CoreWorksheet['cell']>,
  column: { readonly totalsRowFormula?: string },
): {
  totalsLabel?: string;
  totalsFunction?: 'custom';
  totalsFormula?: string;
} {
  const held = cell.value;
  if (held.kind === 'formula')
    return { totalsFunction: 'custom', totalsFormula: held.formula };
  if (held.kind === 'string') return { totalsLabel: held.value };
  // A formula a file keeps in the table part alone, with the cell left
  // empty: the core rewrites that one as the columns move, just as it
  // rewrites the cell, so the stand-in has to carry it. Only a custom
  // formula — a `SUBTOTAL` says the column's name, which no move
  // rewrites. The table the commit is about never gets here: a totals
  // cell left empty where ExcelJS writes a total is turned down before
  // the stand-in is built. This is for the **other** tables it
  // carries.
  if (column.totalsRowFormula !== undefined)
    return {
      totalsFunction: 'custom',
      totalsFormula: column.totalsRowFormula,
    };
  return {};
}

function formulasOf(
  sheets: Iterable<Worksheet>,
  book: CoreWorkbook,
): FormulasHeld {
  const cells = new Map<string, string>();
  for (const sheet of sheets)
    for (const cell of sheet.core.cells())
      if (cell.formula !== undefined)
        cells.set(`${sheet.name}!${cell.address}`, cell.formula);
  const names = new Map<string, DefinedName>();
  for (const name of book.names)
    names.set(`${name.sheet ?? ''}!${name.name}`, name);
  return { cells, names };
}
