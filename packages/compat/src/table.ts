import type {
  Worksheet as CoreWorksheet,
  TableColumnInput,
  TableEntry,
  TableInput,
  TableStyleInput,
  TableTotalInput,
} from '@xcelljs/core';

import type { DeepReadonly } from './frozen';
import type { CompatStyle } from './style';
import type { CompatCellValue, CompatResult } from './value';

import {
  XcellError,
  columnName,
  formatRange,
  parseAddress,
  parseRange,
} from '@xcelljs/core';

import { deepFreeze } from './frozen';
import { definePending } from './pending';
import { toCoreResult } from './value';

/**
 * What a column puts in the totals row. The names are the file's own, and
 * the core calls them the same; `'none'` is ExcelJS's way of saying the
 * column totals nothing.
 */
export type TotalsRowFunction =
  | 'none'
  | 'average'
  | 'countNums'
  | 'count'
  | 'max'
  | 'min'
  | 'stdDev'
  | 'var'
  | 'sum'
  | 'custom';

/**
 * The `SUBTOTAL` each built-in total writes. The core holds the same map
 * and writes the cell from it; `the formula a total writes` in
 * table.integration.test.ts reads the written cell back and will go red
 * if the two ever drift apart.
 */
const SUBTOTAL_CODE: Readonly<Record<string, number>> = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  // Excel's own numbering, which the core writes: 107 is STDEV and 110
  // is VAR (106 is PRODUCT, 108 STDEVP). ExcelJS's `getFormula` answers
  // 106 and 107 for these two (4.4.0 measured, 2026-12-18), so its
  // string names the wrong function.
  stdDev: 107,
  sum: 109,
  var: 110,
};

/**
 * A column of a table as a structured reference spells it. Excel escapes
 * `[`, `]`, `#`, `'` and `@` with a `'`, and puts a name with a leading or
 * trailing space in brackets of its own. The core does this when it writes
 * the cell; the same test holds the two together.
 */
function structuredReference(table: string, column: string): string {
  const escaped = column.replace(/['[\]#@]/gu, "'$&");
  return / $|^ /u.test(column)
    ? `${table}[[${escaped}]]`
    : `${table}[${escaped}]`;
}

/** One column of a table (ExcelJS 4.4.0 "Table Column Properties"). */
export interface TableColumnLike {
  /** The column's name, which is also its header cell. */
  name: string;
  /**
   * Whether the header cell draws a filter button. Only a column that
   * says `true` gets one, as ExcelJS writes them (4.4.0, measured
   * 2026-12-16: it writes `hiddenButton="1"` for every other column).
   */
  filterButton?: boolean | undefined;
  /** Text for the column's totals cell. */
  totalsRowLabel?: string | undefined;
  /** What the column's totals cell adds up. */
  totalsRowFunction?: TotalsRowFunction | undefined;
  /** The formula of a `'custom'` function, without the leading `=`. */
  totalsRowFormula?: string | undefined;
  /**
   * What the total comes to, kept in its cell for a program that reads the
   * file without calculating. Excel works it out again on opening.
   */
  totalsRowResult?: CompatResult | undefined;
  /**
   * A format for the column's cells, as `cell.style` takes one. ExcelJS
   * puts it on the header cell, the data cells the rows give and the
   * totals cell, and so does compat. It is **not** carried on the table
   * itself: a column read back from a file has none, and `column.style`
   * stays refused (apps/docs/migration.md).
   */
  style?: CompatStyle | undefined;
}

/** How a table is drawn (ExcelJS 4.4.0 "Table Style Properties"). */
export interface TableStyleLike {
  /** A built-in style name, or `null` for none. */
  theme?: string | null | undefined;
  showFirstColumn?: boolean | undefined;
  showLastColumn?: boolean | undefined;
  showRowStripes?: boolean | undefined;
  showColumnStripes?: boolean | undefined;
}

/** A table to add (ExcelJS 4.4.0 "Table Properties"). */
export interface TableLike {
  /** The name formulas use (`Sales[Q1]`). */
  name: string;
  /**
   * The name the file writes beside `name`. The core keeps one name, so
   * this may only say the same thing (apps/docs/migration.md).
   */
  displayName?: string | undefined;
  /** The table's top-left cell. ExcelJS reads only that out of a range. */
  ref: string;
  columns: readonly TableColumnLike[];
  /** The data rows, which `addTable` writes to the sheet. */
  rows: readonly (readonly unknown[])[];
  headerRow?: boolean | undefined;
  totalsRow?: boolean | undefined;
  style?: TableStyleLike | undefined;
}

/** The model a table reads back as, which is what ExcelJS gives after a load. */
export interface TableModel {
  name: string;
  displayName: string;
  /** The whole table, header and totals rows included. */
  tableRef: string;
  /** The table without its totals row: what the filter buttons cover. */
  autoFilterRef: string;
  headerRow: boolean;
  totalsRow: boolean;
  columns: TableColumnModel[];
  style: {
    theme: string | undefined;
    showFirstColumn: boolean;
    showLastColumn: boolean;
    showRowStripes: boolean;
    showColumnStripes: boolean;
  };
}

/** One column as it reads back. */
export interface TableColumnModel {
  name: string;
  filterButton: boolean;
  totalsRowLabel?: string;
  /**
   * A column totalling nothing says nothing here, where ExcelJS's own
   * model says `'none'`: the table is read from the file every time, and
   * the file leaves the attribute out.
   */
  totalsRowFunction?: Exclude<TotalsRowFunction, 'none'>;
  totalsRowFormula?: string;
}

const COLUMN_KEYS = [
  'name',
  'filterButton',
  'totalsRowLabel',
  'totalsRowFunction',
  'totalsRowFormula',
  'totalsRowResult',
  'style',
] as const;
/** What a column's `style` may hold: a cell's format, part by part. */
const COLUMN_STYLE_KEYS = [
  'numFmt',
  'font',
  'alignment',
  'protection',
  'border',
  'fill',
] as const;
const STYLE_KEYS = [
  'theme',
  'showFirstColumn',
  'showLastColumn',
  'showRowStripes',
  'showColumnStripes',
] as const;
const TABLE_KEYS = [
  'name',
  'displayName',
  'ref',
  'columns',
  'rows',
  'headerRow',
  'totalsRow',
  'style',
] as const;

/** Where a table's cells go, and what the core is asked to make of them. */
export interface TablePlan {
  readonly input: TableInput;
  /** The whole footprint, for a snapshot that undoes a refused write. */
  readonly footprint: [number, number][];
  /** Cells the core will write itself, which have to be free first. */
  readonly clear: [number, number][];
  /**
   * The one empty row a table given no rows is made with, as Excel makes
   * one: nothing may stand in it yet.
   */
  readonly blank: number | undefined;
  /** The data rows, at the cells they land on. */
  readonly data: { row: number; col: number; value: CompatCellValue }[];
  /**
   * What each column's `style` puts on its cells, by column; `undefined`
   * for a column given none. The parts are read **here**, once, and the
   * values go on exactly as they were checked. It goes on the cells the
   * table writes — never on one a short row left alone (see
   * {@link planTable}).
   */
  readonly styles: readonly (
    readonly (readonly [string, unknown])[] | undefined
  )[];
  /** What the totals are said to come to, for the cells the core writes. */
  readonly results: readonly TableResultEdit[];
  /** Where the table lands, header and totals rows included. */
  readonly range: { top: number; left: number; bottom: number; right: number };
}

/**
 * Works out a table's cells from the ExcelJS model, refusing by name
 * anything compat cannot carry. Nothing is written here: the caller writes
 * only once the whole plan is in hand.
 */
export function planTable(table: TableLike): TablePlan {
  refuse(table, TABLE_KEYS, 'a table');
  const {
    name,
    ref,
    columns,
    rows,
    headerRow = true,
    totalsRow = false,
  } = table;
  if (typeof name !== 'string' || name === '')
    throw new XcellError('a table needs a name');
  // ExcelJS's two names are the file's two: `name` is the handle it keys
  // its tables on, `displayName` the name formulas answer to. The core
  // takes the second as its `name` and the first beside it, so a table
  // that spells them apart writes `name="T" displayName="D"` and totals
  // `SUBTOTAL(109,D[q])` — the reference Excel answers.
  const displayName = table.displayName;
  if (displayName !== undefined && typeof displayName !== 'string')
    throw new XcellError('a table’s `displayName` must be a string');
  if (displayName === '')
    throw new XcellError('a table’s `displayName` must not be empty');
  if (!Array.isArray(columns) || columns.length === 0)
    throw new XcellError('a table needs column definitions');
  if (!Array.isArray(rows))
    throw new XcellError('a table needs row definitions');
  // Excel keeps one empty row in a table with no data (16.118, measured
  // 2027-01-02: that is what deleting every row leaves) and does not open
  // a file whose table has none, which is what ExcelJS writes for it:
  // `ref="A1:B1"`, or `ref="A2:B1"` with no header row (4.4.0, measured
  // 2026-11-27). So that row is made, and the first row added takes it.
  const height =
    Math.max(rows.length, 1) + (headerRow ? 1 : 0) + (totalsRow ? 1 : 0);
  // ExcelJS takes the top-left cell out of whatever it is given and works
  // the rest out from the columns and rows: `ref: 'A1:B5'` on a table of
  // two rows came out as `A1:B3` (measured 4.4.0, 2026-11-27).
  const corner = parseAddress(String(ref).split(':')[0]!);
  if (!corner)
    throw new XcellError(
      `a table needs a top-left cell, not ${JSON.stringify(ref)}`,
    );
  const { row: top, col: left } = corner;
  // The columns are read before the rows: a row is checked against them.
  const coreColumns = columns.map((column, i) =>
    toCoreColumn(column, i, totalsRow),
  );
  // ExcelJS puts a column's `style` on the cells it writes, key by key
  // (`store`, 4.4.0): the header cell, the data cells the rows gave it
  // and the totals cell. It is no part of the table part — the `dxfId`
  // ExcelJS writes beside it carries nothing in Excel (measured
  // 2026-12-20: a file with the cells' formats and no `dxfId` keeps
  // every one, and one with the `dxfId` alone shows none).
  const styles = columns.map((column, i) => columnStyle(column.style, i));
  // A result with no formula to go with is kept nowhere, as in ExcelJS.
  const results = columns.flatMap((column, index) => {
    const result = toCoreResult(column.totalsRowResult);
    return result === undefined || !totalsRow ? [] : [{ index, result }];
  });
  const width = columns.length;
  const range = {
    top,
    left,
    bottom: top + height - 1,
    right: left + width - 1,
  };

  const footprint: [number, number][] = [];
  for (let row = range.top; row <= range.bottom; row++)
    for (let col = range.left; col <= range.right; col++)
      footprint.push([row, col]);
  const clear = footprint.filter(
    ([row]) =>
      (headerRow && row === range.top) || (totalsRow && row === range.bottom),
  );
  const data: TablePlan['data'] = [];
  rows.forEach((values, i) => {
    if (!Array.isArray(values))
      throw new XcellError(`row ${i} of a table must be an array of values`);
    // A row longer than the table is wide has nowhere to put the rest, and
    // ExcelJS breaks on it ("Cannot read properties of undefined (reading
    // 'style')", measured 4.4.0, 2026-11-27).
    if (values.length > width)
      throw new XcellError(
        `row ${i} of a table has ${values.length} values, and the table has ${width} columns`,
      );
    const row = range.top + (headerRow ? 1 : 0) + i;
    // A short row leaves the cells past it as they were: ExcelJS walks the
    // values it was given and no further (`store`, measured 4.4.0,
    // 2026-11-27).
    values.forEach((value, j) => {
      data.push({ row, col: range.left + j, value });
    });
  });

  return {
    input: {
      // The core's `name` is the file's `displayName`, and its
      // `nameAttribute` the file's `name` — the other way round from the
      // two ExcelJS hands in.
      name: displayName ?? name,
      ...(displayName === undefined || displayName === name
        ? {}
        : { nameAttribute: name }),
      ref: formatRange(range),
      columns: coreColumns,
      headerRow,
      totalsRow,
      // The table is filtered where any column draws a button; which
      // columns draw one is said column by column, in `coreColumns`.
      autoFilter: columns.some((column) => column.filterButton === true),
      style: toCoreStyle(table.style),
    },
    footprint,
    clear,
    blank: rows.length > 0 ? undefined : range.top + (headerRow ? 1 : 0),
    data,
    styles,
    results,
    range,
  };
}

/**
 * One column's `style`, checked part by part and **read once**: a getter
 * answering differently each time would otherwise be checked on one
 * thing and written with another — and a key that is no part of a style
 * at all would reach the cell, where `value` would write over the
 * table's own data.
 */
function columnStyle(
  style: unknown,
  at: number,
): readonly (readonly [string, unknown])[] | undefined {
  if (style === undefined || style === null) return undefined;
  if (typeof style !== 'object')
    throw new XcellError(`the style of table column ${at} must be an object`);
  const parts: [string, unknown][] = [];
  for (const [key, value] of Object.entries(style)) {
    // ExcelJS writes whatever keys it is given straight onto the cell
    // (`cell[key] = style[key]`), so a misspelt one lands there as a
    // plain property and no format at all (4.4.0, measured
    // 2026-12-20). Named here rather than written as junk — by its
    // name, whatever it holds, since a key saying `undefined` now may
    // say something else when it is read again.
    if (!COLUMN_STYLE_KEYS.includes(key as (typeof COLUMN_STYLE_KEYS)[number]))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in a table column's style yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
    // A part said to be nothing is a part not given. Only here: giving
    // a cell's own `numFmt` a `null` does clear it.
    if (value !== undefined && value !== null) parts.push([key, value]);
  }
  return parts;
}

/**
 * The name ExcelJS knows a table by, which is the file's `name` attribute:
 * it keys its tables on that one and not on `displayName` (`getTable`,
 * 4.4.0). The core keeps `displayName` — the name formulas use — and the
 * other beside it where a file says both.
 */
export function tableName(entry: TableEntry): string {
  return entry.nameAttribute ?? entry.name;
}

/** The table of that name, as ExcelJS looks one up. The name ignores case. */
export function findTable(
  tables: readonly TableEntry[],
  name: string,
): TableEntry | undefined {
  const key = String(name).toLowerCase();
  return tables.find((entry) => tableName(entry).toLowerCase() === key);
}

function toCoreColumn(
  column: TableColumnLike,
  at: number,
  totalsRow: boolean,
): TableColumnInput {
  if (column === null || typeof column !== 'object')
    throw new XcellError(
      `column ${at} of a table must be an object with a name`,
    );
  refuse(column, COLUMN_KEYS, 'a table column');
  const { name, totalsRowFormula } = column;
  // `'none'` is how ExcelJS says a column totals nothing, and the file
  // leaves the attribute out for that.
  const totalsRowFunction =
    column.totalsRowFunction === 'none' ? undefined : column.totalsRowFunction;
  // ExcelJS labels the first column's totals cell `Total` unless told
  // otherwise, and leaves the others to their function (`validate`,
  // measured 4.4.0, 2026-11-27). Two differences: it writes the label on a
  // table with no totals row too, where it says nothing, and it writes it
  // over a first column that was given a function — the file then holds
  // both, and the cell holds the label (apps/docs/migration.md).
  const totalsRowLabel =
    column.totalsRowLabel ??
    (at === 0 && totalsRow && totalsRowFunction === undefined
      ? 'Total'
      : undefined);
  if (typeof name !== 'string' || name === '')
    throw new XcellError(`column ${at} of a table must have a name`);
  return {
    name,
    // Only a column that asks for a button gets one: ExcelJS hides every
    // other column's (4.4.0, measured 2026-12-16).
    filterButton: button(
      column.filterButton,
      `column ${at}'s \`filterButton\``,
    ),
    ...(totalsRowFunction === undefined
      ? {}
      : { totalsFunction: totalsRowFunction }),
    ...(totalsRowLabel === undefined ? {} : { totalsLabel: totalsRowLabel }),
    ...(totalsRowFormula === undefined
      ? {}
      : { totalsFormula: totalsRowFormula }),
  };
}

function toCoreStyle(style: TableStyleLike | undefined): TableStyleInput {
  // ExcelJS fills the whole style in before it writes, so a table given
  // none is `TableStyleMedium2` with every flag off (`validate`, 4.4.0).
  const given = style ?? {};
  refuse(given, STYLE_KEYS, "a table's style");
  const { theme } = given;
  return {
    // `null` is ExcelJS's own way of saying no style at all, and the core
    // spells it the same.
    name: theme === undefined ? 'TableStyleMedium2' : theme,
    // Every flag defaults to off in ExcelJS, where the core follows
    // Excel's dialog and bands the rows — so all four are spelled out.
    firstColumn: given.showFirstColumn === true,
    lastColumn: given.showLastColumn === true,
    rowStripes: given.showRowStripes === true,
    columnStripes: given.showColumnStripes === true,
  };
}

/** The model a core table reads back as. */
export function fromCoreTable(entry: TableEntry): TableModel {
  const range = parseRange(entry.ref)!;
  const filtered = entry.totalsRow
    ? { ...range, bottom: range.bottom - 1 }
    : range;
  return {
    name: tableName(entry),
    // The file's `displayName`, which is the name formulas use. ExcelJS
    // reads it into its model too but hands back `name` instead — its
    // getter reads `displyName` (4.4.0) — so a table whose names differ
    // says the real one here (apps/docs/migration.md).
    displayName: entry.name,
    tableRef: entry.ref,
    autoFilterRef: formatRange(filtered),
    headerRow: entry.headerRow,
    totalsRow: entry.totalsRow,
    columns: entry.columns.map((name, i) => {
      const total = entry.totals[i];
      return {
        name,
        // One for every column, so there is always one to read.
        filterButton: entry.buttons[i]!,
        ...(total?.label === undefined ? {} : { totalsRowLabel: total.label }),
        ...(total?.function === undefined
          ? {}
          : { totalsRowFunction: total.function }),
        ...(total?.formula === undefined
          ? {}
          : { totalsRowFormula: total.formula }),
      };
    }),
    style: {
      theme: entry.style?.name,
      showFirstColumn: entry.style?.firstColumn ?? false,
      showLastColumn: entry.style?.lastColumn ?? false,
      // A table whose part has no `<tableStyleInfo>` is drawn with
      // banded rows by Excel (16.115.2 measured, 2026-12-15), and that
      // is what a setter asking for `false` there changes — so this says
      // the same. ExcelJS breaks on such a table instead (it reads
      // `style.showRowStripes` off nothing).
      showRowStripes: entry.style?.rowStripes ?? true,
      showColumnStripes: entry.style?.columnStripes ?? false,
    },
  };
}

/** The top-left cell of a range, which is ExcelJS's `ref`. */
export function corner(ref: string): string {
  const range = parseRange(ref)!;
  return `${columnName(range.left)}${range.top}`;
}

/**
 * A flag as it was given: `undefined` and `null` are "no button", which
 * is what ExcelJS makes of them too, and anything else must say which.
 * ExcelJS takes any truthy value (`filterButton ? '0' : '1'`, 4.4.0
 * measured 2026-12-16, where `1` and `'yes'` drew a button); compat
 * names it instead, as the table's own toggles do, rather than reading a
 * value nobody wrote on purpose.
 */
function button(given: boolean | undefined, what: string): boolean {
  if (given === undefined || given === null) return false;
  if (typeof given !== 'boolean')
    throw new XcellError(`${what} must be true or false, not ${String(given)}`);
  return given;
}

function refuse(given: object, carried: readonly string[], what: string): void {
  for (const [key, value] of Object.entries(given)) {
    if (value === undefined || value === null) continue;
    if (!carried.includes(key))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in ${what} yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
  }
}

/**
 * What a commit says about one data row: the values to write, or
 * `undefined` for one still where it was read, whose cells are left
 * exactly as they are.
 */
export type TableRowEdit = readonly CompatCellValue[] | undefined;

/** What a {@link Table} needs of the sheet it is on. */
interface TableHost {
  readonly core: CoreWorksheet;
  tableDataRows(name: string): CompatCellValue[][];
  tableStamp(name: string): string;
  commitTable(
    name: string,
    edits: readonly TableColumnEdit[],
    rows: readonly TableRowEdit[] | undefined,
    stamp: string,
    renameTo: string | undefined,
    final: readonly string[] | undefined,
    totals: readonly TableTotalEdit[],
    style: TableStyleEdit | undefined,
    totalsRow: boolean | undefined,
    headerRow: boolean | undefined,
    buttons: readonly TableButtonEdit[],
    results: readonly TableResultEdit[],
  ): void;
  tableTotalResult(name: string, index: number): CompatResult | undefined;
}

/** What one column's total comes to, by its place from 0. */
export interface TableResultEdit {
  readonly index: number;
  /** `undefined` leaves the formula with no result, for Excel to work out. */
  readonly result: ReturnType<typeof toCoreResult>;
}

/** What one column is to put in the totals row, by its place from 0. */
export interface TableTotalEdit {
  readonly index: number;
  /** `undefined` leaves the column totalling nothing and empties its cell. */
  readonly total: TableTotalInput | undefined;
}

/** Whether one column draws its filter button, by its place from 0. */
export interface TableButtonEdit {
  readonly index: number;
  readonly on: boolean;
}

/**
 * A column change waiting for `commit()`. `add` names the column it puts
 * at `index`, counting from 0, with a value for each data row; `remove`
 * takes `count` columns out from there; `rename` gives the column at
 * `index` — where the others leave it — another name.
 */
export type TableColumnEdit =
  | {
      readonly kind: 'add';
      readonly index: number;
      readonly name: string;
      readonly values: readonly CompatCellValue[];
      readonly more: AddedColumn;
    }
  | { readonly kind: 'remove'; readonly index: number; readonly count: number }
  | { readonly kind: 'rename'; readonly index: number; readonly name: string };

/** What a column going in brings besides its name and its values. */
export interface AddedColumn {
  readonly filterButton: boolean;
  /** `undefined` for a column totalling nothing. */
  readonly total: TableTotalInput | undefined;
  readonly result: ReturnType<typeof toCoreResult>;
  /** As in {@link TablePlan.styles}. */
  readonly style: readonly (readonly [string, unknown])[];
}

/** A change that moves the columns beside it: everything but a rename. */
export type TableColumnMove = Exclude<TableColumnEdit, { kind: 'rename' }>;

/** A change that only gives a column another name. */
export type TableColumnRename = Extract<TableColumnEdit, { kind: 'rename' }>;

/** A column as the changes waiting for `commit()` leave it. */
export interface PendingColumn {
  /** The name it will have once they have run. */
  name: string;
  /** Its place in the table as it was read, once it is one of its columns. */
  was: number | undefined;
  /** The change that puts it in, while that change is waiting. */
  put: WaitingAdd | undefined;
  /** Set once a waiting change takes it out of the table. */
  gone: boolean;
  /**
   * What it is to put in the totals row once the commit runs, or
   * `undefined` while nothing has asked. The box holds `undefined` for a
   * column left totalling nothing, which is a change of its own.
   */
  totals: { to: TotalsEdit | undefined } | undefined;
  /**
   * Whether it is to draw a filter button once the commit runs, or
   * `undefined` while nothing has asked.
   */
  button: { to: boolean } | undefined;
  /**
   * What its total is to come to once the commit runs, or `undefined`
   * while nothing has asked.
   */
  result: { to: CompatResult | undefined } | undefined;
}

/**
 * What one column puts in the totals row, as the setters leave it: a
 * label, or a function and the formula of a custom one. ExcelJS keeps
 * the three side by side and lets the file hold a label and a function
 * at once, where Excel reads one of them; compat says what the cell will
 * hold, so each setter replaces what the one before it said.
 */
interface TotalsEdit {
  readonly label?: string;
  readonly function?: Exclude<TotalsRowFunction, 'none'>;
  readonly formula?: string;
}

/** A column going in while it waits: its name can still change. */
interface WaitingAdd {
  readonly kind: 'add';
  readonly index: number;
  name: string;
  readonly values: CompatCellValue[];
  readonly more: AddedColumn;
}

/** A change to which columns the table has, while it waits. */
type Waiting = WaitingAdd | Extract<TableColumnEdit, { kind: 'remove' }>;

/**
 * One column of a table, as ExcelJS's `table.getColumn(i)` gives it.
 * `name` can be changed and `commit()` carries it; the rest is reading
 * for now (apps/docs/migration.md).
 */
export class TableColumn {
  constructor(
    private readonly table: Table,
    /**
     * The column's place in the table when it was handed out, counting
     * from 0, as in ExcelJS — which leaves it where it was when a column
     * goes in before this one (4.4.0 measured, 2026-12-14), so it is the
     * place asked for and not where the column stands now.
     */
    readonly index: number,
    /**
     * @internal The column itself, which the object goes on standing for
     * as other columns come and go around it — ExcelJS hands back its
     * own column and behaves the same.
     */
    private readonly own: PendingColumn | undefined,
  ) {}

  private get held(): DeepReadonly<TableColumnModel> {
    return this.table.columnOf(this.own, this.index);
  }

  /** The name it will have once `commit()` has run, as in ExcelJS. */
  get name(): string {
    return this.own?.name ?? this.held.name;
  }

  /**
   * Renames the column. The sheet is not touched until `commit()`, which
   * puts it through the core's own rename: the header cell, the table's
   * own totals formula and every structured reference in the workbook
   * follow it, which is what Excel does. ExcelJS writes the name and
   * leaves the references reading a column that is gone (4.4.0 measured,
   * 2026-12-14 — `SUM(MyTable[Q2])` stayed as it was).
   */
  set name(to: string) {
    this.table.renameColumn(this.own, this.index, to);
  }

  get filterButton(): boolean {
    return this.table.buttonOf(this.own)?.to ?? this.held.filterButton;
  }

  /**
   * Shows or hides this column's filter button. The sheet is not touched
   * until `commit()`, which writes the table part: a button shown on a
   * table whose part says no filter gives it an `<autoFilter>`. ExcelJS
   * needs no `commit()` here — its setter writes its own model, which the
   * writer reads at save time (`table.js`, 4.4.0 measured 2026-12-16) —
   * and it takes any value, reading it back as it was given; compat says
   * what the file will hold, so only `true` draws a button.
   */
  set filterButton(to: boolean) {
    this.table.setButton(
      this.own,
      this.index,
      button(to, `column ${this.index}'s \`filterButton\``),
    );
  }

  get totalsRowLabel(): string | undefined {
    const box = this.box;
    return box === undefined ? this.held.totalsRowLabel : box.to?.label;
  }

  /**
   * Puts text in the column's totals cell. The sheet is not touched until
   * `commit()`, which writes the cell and the table part together — Excel
   * reads that cell from the table, so the two must say the same. A label
   * replaces a function the column had, as the cell holds one of them.
   * `undefined` takes a label off and leaves a function where one stands,
   * as each setter only says what it is about.
   */
  set totalsRowLabel(to: string | undefined) {
    this.table.setTotals(this.own, this.index, (held) =>
      to === undefined
        ? held?.label === undefined
          ? held
          : undefined
        : { label: to },
    );
  }

  get totalsRowFunction(): TotalsRowFunction | undefined {
    const box = this.box;
    // What it will read as once the commit has run: a column totalling
    // nothing says nothing, here as on the table the sheet holds.
    return box === undefined ? this.held.totalsRowFunction : box.to?.function;
  }

  /**
   * What the column's totals cell adds up, written as the `SUBTOTAL`
   * Excel writes for it. `'none'` (and `undefined`) leaves the column
   * totalling nothing, which empties its cell as clearing it in Excel
   * does — except on a column holding a label, which is not a function
   * and stays where it is. `'custom'` needs `totalsRowFormula`, here or
   * already on the column.
   */
  set totalsRowFunction(to: TotalsRowFunction | undefined) {
    this.table.setTotals(this.own, this.index, (held) =>
      to === undefined || to === 'none'
        ? held?.function === undefined
          ? held
          : undefined
        : {
            function: to,
            ...(to === 'custom' && held?.formula !== undefined
              ? { formula: held.formula }
              : {}),
          },
    );
  }

  get totalsRowFormula(): string | undefined {
    const box = this.box;
    return box === undefined ? this.held.totalsRowFormula : box.to?.formula;
  }

  /** The formula of a custom total, without the leading `=`. */
  set totalsRowFormula(to: string | undefined) {
    this.table.setTotals(this.own, this.index, (held) =>
      // Only a custom total hangs on its formula; any other is left as
      // it is.
      to === undefined
        ? held?.function === 'custom'
          ? undefined
          : held
        : { function: 'custom', formula: to },
    );
  }

  /** What the total comes to, as its cell holds it. */
  get totalsRowResult(): CompatResult | undefined {
    return this.table.resultOf(this.own, this.index);
  }

  /**
   * Keeps a result beside the formula of the column's total. The sheet is
   * not touched until `commit()`. Excel works it out again on opening, so
   * it is for a program that reads the file without calculating.
   */
  set totalsRowResult(to: CompatResult | undefined) {
    this.table.setResult(this.own, this.index, to);
  }

  /** What the column is to put in the totals row, if it has been asked. */
  private get box(): { to: TotalsEdit | undefined } | undefined {
    return this.table.totalsOf(this.own);
  }
}

/**
 * A table on a sheet, as ExcelJS's `ws.getTable(name)` gives it. Every
 * property reads the sheet rather than a copy, so a table resized
 * through the core reads right here too — the one thing it holds of its
 * own is the rows changed and not yet committed. It looks the table up
 * by the name it was made with, so one renamed through the core is gone
 * to it, as is one removed.
 */
export class Table {
  /**
   * The data rows as they will be once `commit()` runs, or `undefined`
   * while nothing has been changed. ExcelJS holds the same list from the
   * moment the table is made and keeps it until `commit()` writes it out;
   * compat reads it off the sheet the first time it is needed, so a
   * table read from a file can be changed as well — ExcelJS has no list
   * for one of those and throws a TypeError (4.4.0, 2026-12-03).
   */
  private pending: CompatCellValue[][] | undefined;
  /**
   * The rows as they were read, by their place then. A row still at the
   * place it was read at is the same array, and its cells are left alone.
   */
  private seeded: readonly CompatCellValue[][] | undefined;
  /** The table the rows were read from, to know it again at commit. */
  private stamp: string | undefined;
  /** Set once the table this was made for is gone from the sheet. */
  private detached = false;
  /**
   * The column changes waiting for `commit()`, in the order they were
   * made, and the column names as they will be once they have run.
   * ExcelJS changes its own list of columns the same way and writes the
   * table back on `commit()`.
   */
  private columnEdits: Waiting[] = [];
  /**
   * The table's columns, each as the waiting changes leave it. One
   * object stands for one column for as long as the table has it, so a
   * {@link TableColumn} handed out earlier still names its own column
   * once others have come and gone around it, as ExcelJS's does.
   */
  private changedColumns: PendingColumn[] | undefined;
  /** The name waiting for `commit()`, where one was given. */
  private renameTo: string | undefined;
  /**
   * How the table is to be drawn once `commit()` has run, holding only
   * what has been asked for: a key that is not here is left as the table
   * has it. ExcelJS writes these straight into its own model, which its
   * writer reads at save time, so there they land without a `commit()`
   * (4.4.0 measured, 2026-12-15); compat carries them like everything
   * else it changes.
   */
  private styleEdit: TableStyleEdit | undefined;
  /**
   * Whether the table is to show a totals row once `commit()` has run,
   * where that has been asked for. ExcelJS writes the flag into its own
   * model and its writer rebuilds the table's cells from it at save
   * time (4.4.0, measured 2026-12-15); compat carries it to `commit()`
   * like everything else it changes.
   */
  private totalsRowEdit: boolean | undefined;
  private headerRowEdit: boolean | undefined;

  constructor(
    private readonly sheet: TableHost,
    private tableName: string,
    /**
     * Whether a single empty row is a table with no rows, as Excel keeps
     * one, and not a row somebody put there.
     */
    private bare: boolean,
  ) {}

  /** Whether the table has no rows, and only the empty one Excel keeps. */
  private get empty(): boolean {
    if (!this.bare) return false;
    const rows = this.sheet.tableDataRows(this.tableName);
    return rows.length === 1 && rows[0]!.every((value) => value === null);
  }

  /**
   * @internal Said once the sheet has renamed the table: the object goes
   * on standing for it, as it does for one resized through the core.
   */
  renamed(to: string): void {
    this.tableName = to;
  }

  /**
   * @internal What the table says about a column handed out earlier: the
   * column it stands for, wherever that stands now, or the place it was
   * asked for where the table had none.
   */
  columnOf(
    own: PendingColumn | undefined,
    index: number,
  ): DeepReadonly<TableColumnModel> {
    if (own?.gone === true)
      throw new XcellError(
        `column ${index} of table "${this.tableName}" is waiting to be taken out of it`,
      );
    const at = own === undefined ? index : own.was;
    if (at === undefined)
      throw new XcellError(
        `column ${index} of table "${this.tableName}" is not on the sheet until commit() has run`,
      );
    const column = this.model.columns[at];
    if (!column)
      throw new XcellError(
        `this table has no column ${index}; it has ${this.width}`,
      );
    return column;
  }

  /**
   * @internal Gives a column another name. The sheet is not touched
   * until `commit()`, which reads the names it is left with: a name put
   * back the way the table has it is no change at all, and a chain or a
   * swap of names is as good as any other ending (ExcelJS keeps no
   * count either, 4.4.0 measured, 2026-12-14).
   */
  renameColumn(
    own: PendingColumn | undefined,
    index: number,
    to: string,
  ): void {
    const columns = this.waiting;
    const held = own ?? columns[index];
    if (held === undefined) checkIndex(index, columns.length - 1, 'index');
    // A column read before the table was changed through the core is no
    // column of the table this commit would be read against.
    if (!held!.gone && !columns.includes(held!))
      throw new XcellError(
        `column ${index} of table "${this.tableName}" was read from a table this sheet no longer holds; read it again`,
      );
    // As the rows do, the columns remember the table they were read
    // against, so a commit can tell it is still that table.
    this.stamp ??= this.sheet.tableStamp(this.tableName);
    if (held!.gone)
      throw new XcellError(
        `column ${index} of table "${this.tableName}" is waiting to be taken out of it`,
      );
    const name = columnNameOf({ name: to });
    held!.name = name;
    // A column this commit puts in simply goes in under the new name.
    if (held!.put !== undefined) held!.put.name = name;
  }

  /**
   * @internal What a column is to put in the totals row, if this commit
   * has been asked; the box is the column's own, so reading it says what
   * the setters have left there.
   */
  totalsOf(
    own: PendingColumn | undefined,
  ): { to: TotalsEdit | undefined } | undefined {
    return own?.totals;
  }

  /**
   * The column a setter was called on, once it is sure the table still
   * holds it and the commit can still reach it. Taking the stamp here
   * ties the change to the table as it stands now.
   */
  private reached(
    own: PendingColumn | undefined,
    index: number,
  ): PendingColumn {
    const columns = this.waiting;
    const held = own ?? columns[index];
    if (held === undefined) checkIndex(index, columns.length - 1, 'index');
    if (!held!.gone && !columns.includes(held!))
      throw new XcellError(
        `column ${index} of table "${this.tableName}" was read from a table this sheet no longer holds; read it again`,
      );
    this.stamp ??= this.sheet.tableStamp(this.tableName);
    if (held!.gone)
      throw new XcellError(
        `column ${index} of table "${this.tableName}" is waiting to be taken out of it`,
      );
    return held!;
  }

  /**
   * @internal Whether a column is to draw a filter button once the commit
   * runs, or `undefined` while nothing has asked.
   */
  buttonOf(own: PendingColumn | undefined): { to: boolean } | undefined {
    return own?.button;
  }

  /**
   * @internal Takes down whether a column is to draw its filter button,
   * for `commit()` to write. Asking for what the table already says is no
   * change at all, as the totals setters leave one.
   */
  setButton(own: PendingColumn | undefined, index: number, to: boolean): void {
    const held = this.reached(own, index);
    const sheet = this.columnOf(held, index).filterButton;
    held!.button = to === sheet ? undefined : { to };
  }

  /**
   * @internal What a column's total comes to: what the setter left there,
   * or else what the cell holds. A total waiting to change has none yet.
   */
  resultOf(
    own: PendingColumn | undefined,
    index: number,
  ): CompatResult | undefined {
    if (own?.result !== undefined) return own.result.to;
    if (own?.totals !== undefined) return undefined;
    this.columnOf(own, index); // says so where there is no such column yet
    return this.sheet.tableTotalResult(this.tableName, own!.was!);
  }

  /** @internal Takes down what a column's total comes to, for `commit()`. */
  setResult(
    own: PendingColumn | undefined,
    index: number,
    to: CompatResult | undefined,
  ): void {
    // Said now rather than halfway through a commit.
    toCoreResult(to);
    this.reached(own, index).result = { to };
  }

  /**
   * @internal Says what a column puts in the totals row once `commit()`
   * runs; `change` is given what the setters have left there so far, so
   * a function and the formula of a custom total can be set either way
   * round. The sheet is not touched until the commit, which writes the
   * cell and the table part in one step.
   */
  setTotals(
    own: PendingColumn | undefined,
    index: number,
    change: (held: TotalsEdit | undefined) => TotalsEdit | undefined,
  ): void {
    const held = this.reached(own, index);
    // The column as the table has it is where the setters start from: a
    // function set on a column that already holds a custom formula keeps
    // that formula, as it would in Excel.
    const sheet = toWaitingTotal(this.columnOf(held, index));
    const was = held!.totals ?? ({ to: sheet } as const);
    const to = change(was.to);
    // Asking for what the table already says is no change at all: the
    // commit then leaves the cell as it is, cached result and all, and
    // the column does not count as one a column move has to wait for.
    held!.totals = sameTotal(to, sheet) ? undefined : { to };
  }

  /**
   * @internal Says this is no longer a table of the sheet: what it was
   * made for was taken out, so it cannot be changed or committed. A new
   * table of the same name is a different table, not this one.
   */
  detach(): void {
    this.detached = true;
  }

  /** The rows to change, read off the sheet the first time one is. */
  private get changedRows(): CompatCellValue[][] {
    this.check();
    if (!this.pending) {
      this.stamp = this.sheet.tableStamp(this.tableName);
      this.pending = this.empty ? [] : this.sheet.tableDataRows(this.tableName);
      this.seeded = [...this.pending];
    }
    return this.pending;
  }

  /**
   * Adds a row of data, at `rowNumber` counting from 0 or at the end.
   * The sheet is not touched until `commit()`, as in ExcelJS.
   */
  addRow(given: readonly unknown[], rowNumber?: number): void {
    if (!Array.isArray(given))
      throw new XcellError('a table row needs an array of values');
    const values = given as CompatCellValue[];
    const rows = this.changedRows;
    if (rowNumber === undefined) rows.push([...values]);
    else {
      // Past the last row is at the end, as in ExcelJS.
      const at = Math.min(rowNumber, rows.length);
      checkIndex(at, rows.length, 'rowNumber');
      rows.splice(at, 0, [...values]);
    }
  }

  /**
   * Takes `count` rows of data out, from `rowIndex` counting from 0. The
   * sheet is not touched until `commit()`.
   */
  removeRows(rowIndex: number, count = 1): void {
    const rows = this.changedRows;
    checkIndex(rowIndex, rows.length - 1, 'rowIndex');
    if (!Number.isInteger(count) || count < 1)
      throw new XcellError(`count must be a whole number from 1, not ${count}`);
    rows.splice(rowIndex, count);
  }

  /**
   * The table's columns as the waiting changes leave them. The list is
   * kept across a commit so a {@link TableColumn} handed out before it
   * still names its own column; one changed through the core behind
   * compat's back is read afresh instead.
   */
  private get waiting(): PendingColumn[] {
    this.check();
    const held = this.model.columns.map((column) => column.name);
    if (
      this.changedColumns === undefined ||
      (this.stamp === undefined &&
        (this.changedColumns.length !== held.length ||
          this.changedColumns.some((column, at) => column.name !== held[at])))
    )
      this.changedColumns = held.map((name, at) => ({
        name,
        was: at,
        put: undefined,
        gone: false,
        totals: undefined,
        button: undefined,
        result: undefined,
      }));
    return this.changedColumns;
  }

  /** The column names as they will be once the waiting changes have run. */
  private get names(): string[] {
    return this.waiting.map((column) => column.name);
  }

  /**
   * Adds a column at `index`, counting from 0, or at the end, with a
   * value for each data row. The sheet is not touched until `commit()`,
   * as in ExcelJS.
   *
   * `commit()` puts it in through the core's Insert, which moves the
   * cells to its right along with everything that reads them.
   */
  addColumn(
    column: TableColumnLike,
    given: readonly unknown[] = [],
    index?: number,
  ): void {
    const values = given as readonly CompatCellValue[];
    // The rows are read first, so a row changed after this one still
    // has a value for every column.
    void this.changedRows;
    const names = this.names;
    // Past the last column is at the end, as in ExcelJS.
    const at = Math.min(index ?? names.length, names.length);
    checkIndex(at, names.length, 'index');
    // An insert at a table's own left edge pushes the table along in the
    // core rather than widening it, so the first place is turned down
    // rather than quietly made the second (apps/docs/migration.md).
    if (at === 0 && names.length > 0)
      throw new XcellError(
        `@xcelljs/compat cannot put a column before the first one of table "${this.tableName}" yet: the core's Insert moves the table instead of widening it; see https://xcelljs.github.io/xcelljs/migration`,
      );
    if (!Array.isArray(values))
      throw new XcellError('a table column needs an array of values');
    const name = columnNameOf(column);
    const more = addedColumn(column, at);
    if (names.some((held) => held.toLowerCase() === name.toLowerCase()))
      throw new XcellError(
        `table "${this.tableName}" already has a column called ${JSON.stringify(name)}: Excel repairs a file whose table names one twice`,
      );
    const made: WaitingAdd = {
      kind: 'add',
      index: at,
      name,
      values: [...values],
      more,
    };
    this.columnEdits.push(made);
    this.waiting.splice(at, 0, {
      name,
      was: undefined,
      put: made,
      gone: false,
      totals: undefined,
      button: undefined,
      result: undefined,
    });
    this.spliceRows(at, 0, values);
  }

  /**
   * Takes `count` columns out, from `index` counting from 0. The sheet
   * is not touched until `commit()`.
   */
  removeColumns(index: number, count = 1): void {
    void this.changedRows;
    const names = this.names;
    checkIndex(index, names.length - 1, 'index');
    if (!Number.isInteger(count) || count < 1)
      throw new XcellError(`count must be a whole number from 1, not ${count}`);
    if (index + count > names.length)
      throw new XcellError(
        `table "${this.tableName}" has ${names.length} columns, so ${count} of them cannot be taken out at ${index}`,
      );
    if (names.length - count < 1)
      throw new XcellError(
        `cannot leave table "${this.tableName}" with no columns: Excel keeps at least one`,
      );
    this.columnEdits.push({ kind: 'remove', index, count });
    // A column taken out is marked as such, so one handed out earlier
    // says what became of it instead of naming its neighbour. Its new
    // name, if it was given one, goes with it.
    for (const held of this.waiting.splice(index, count)) {
      held.gone = true;
      held.was = undefined;
      held.put = undefined;
    }
    this.spliceRows(index, count, []);
  }

  /**
   * Keeps the rows waiting for `commit()` as wide as the columns will
   * be — they are read before a column change, so there are always
   * some. A row still at the place it was read at is left the same
   * array in both lists, so it still counts as untouched and its cells
   * are not written again.
   */
  private spliceRows(
    at: number,
    remove: number,
    add: readonly CompatCellValue[],
  ): void {
    const seeded = this.seeded!;
    const pending = this.pending!;
    const kept = [...seeded];
    for (const [index, values] of pending.entries()) {
      const written = [...values];
      written.splice(at, remove, ...(remove > 0 ? [] : [add[index] ?? null]));
      pending[index] = written;
      if (seeded[index] === values) kept[index] = written;
    }
    this.seeded = kept;
  }

  /**
   * Writes the rows changed since the last commit to the sheet, taking
   * the table to the height they need. Does nothing where nothing was
   * changed, as in ExcelJS. A refused commit leaves both the sheet and
   * the table as they were, and the change is still pending.
   */
  commit(): void {
    this.check();
    const columns = this.changedColumns;
    const renames =
      columns === undefined
        ? []
        : // A name is a change only where it is not the name the table
          // has: one put back the way it was says nothing, and neither
          // does one given to a column that is going out anyway.
          columns.flatMap((column) =>
            column.was !== undefined &&
            column.name !== this.model.columns[column.was]!.name
              ? [
                  {
                    kind: 'rename' as const,
                    index: column.was,
                    name: column.name,
                  },
                ]
              : [],
          );
    // What each column is to put in the totals row, where it has been
    // asked. The columns of a table with a totals row cannot come and go
    // (the core says so), so a column that has one stands where it did.
    const totals =
      columns === undefined
        ? []
        : columns.flatMap((column) =>
            column.totals === undefined || column.was === undefined
              ? []
              : [{ index: column.was, total: toCoreTotal(column.totals.to) }],
          );
    // Only where it is not what the table already says: ExcelJS keeps
    // the assignment either way, and so does the getter here, but there
    // is nothing for the commit to write.
    const totalsRow =
      this.totalsRowEdit === this.model.totalsRow
        ? undefined
        : this.totalsRowEdit;
    const headerRow =
      this.headerRowEdit === this.model.headerRow
        ? undefined
        : this.headerRowEdit;
    // Whether each column draws its filter button, where it has been
    // asked, read the same way the totals are.
    const buttons =
      columns === undefined
        ? []
        : columns.flatMap((column) =>
            column.button === undefined || column.was === undefined
              ? []
              : [{ index: column.was, on: column.button.to }],
          );
    const results =
      columns === undefined
        ? []
        : columns.flatMap((column, at) => {
            if (column.result === undefined) return [];
            const total =
              column.totals === undefined
                ? this.columnOf(column, at).totalsRowFunction
                : column.totals.to?.function;
            if (total === undefined || !this.model.totalsRow)
              throw new XcellError(
                `column "${column.name}" of table "${this.tableName}" adds nothing up in a totals row, so there is no cell to keep its \`totalsRowResult\` in`,
              );
            return [
              { index: column.was!, result: toCoreResult(column.result.to) },
            ];
          });
    if (
      results.length > 0 &&
      (this.columnEdits.length > 0 ||
        totalsRow !== undefined ||
        headerRow !== undefined)
    )
      throw new XcellError(
        `cannot set a \`totalsRowResult\` of table "${this.tableName}" while a column goes in or out or a header or totals row is switched: commit that first, then the result`,
      );
    if (totals.length > 0 && this.columnEdits.length > 0)
      throw new XcellError(
        `cannot change what a column of table "${this.tableName}" puts in the totals row while a column goes in or out: a total is said of the column at a place, and a column going in or out moves which column that is — commit the columns first, then the totals`,
      );
    if (buttons.length > 0 && this.columnEdits.length > 0)
      throw new XcellError(
        `cannot show or hide the filter button of a column of table "${this.tableName}" while a column goes in or out: a button is said of the column at a place, and a column going in or out moves which column that is — commit the columns first, then the buttons`,
      );
    if (
      this.columnEdits.length === 0 &&
      renames.length === 0 &&
      totals.length === 0 &&
      buttons.length === 0 &&
      results.length === 0 &&
      this.pending === undefined &&
      this.renameTo === undefined &&
      this.styleEdit === undefined &&
      totalsRow === undefined &&
      headerRow === undefined
    ) {
      // Nothing for the commit to carry, so nothing is left waiting
      // either: a toggle back to what the table already says must not go
      // on answering for it after the core has moved on.
      this.totalsRowEdit = undefined;
      this.headerRowEdit = undefined;
      this.stamp = undefined;
      return;
    }
    if (columns !== undefined)
      for (const [at, column] of columns.entries())
        if (
          columns.some(
            (other, i) =>
              i !== at &&
              other.name.toLowerCase() === column.name.toLowerCase(),
          )
        )
          throw new XcellError(
            `table "${this.tableName}" would have two columns called ${JSON.stringify(column.name)}: Excel repairs a file whose table names one twice`,
          );
    // A row still at the place it was read at is written the way it
    // already stands, so its cells are left alone: a formula, a link or
    // anything else the cell holds that reading and writing back would
    // not carry exactly stays as the file has it. A row that moved is
    // written as it was read — the names of this same commit go in after
    // it, so the core rewrites it where it ends up.
    const rows = this.pending?.map((values, index) =>
      this.seeded?.[index] === values ? undefined : values,
    );
    // The columns and the rows go in one step: the rows waiting here are
    // as wide as the columns leave the table, and a commit the rows turn
    // down must leave the columns as they were too.
    this.sheet.commitTable(
      this.tableName,
      [...renames, ...this.columnEdits],
      rows,
      this.stamp!,
      this.renameTo,
      // The names the table is left with, which the commit hands out
      // last, once every cell of it has been written.
      columns === undefined ? undefined : columns.map((column) => column.name),
      totals,
      this.styleEdit,
      totalsRow,
      headerRow,
      buttons,
      results,
    );
    // The columns stand where the commit leaves them, so a column handed
    // out before it still names its own.
    if (columns !== undefined)
      for (const [at, column] of columns.entries()) {
        column.was = at;
        column.put = undefined;
        column.totals = undefined;
        column.button = undefined;
        column.result = undefined;
      }
    this.columnEdits = [];
    if (this.pending) this.bare = this.pending.length === 0;
    this.pending = undefined;
    this.seeded = undefined;
    this.stamp = undefined;
    this.renameTo = undefined;
    this.styleEdit = undefined;
    this.totalsRowEdit = undefined;
    this.headerRowEdit = undefined;
  }

  /**
   * The table as the sheet holds it, which is what ExcelJS's `model` is —
   * a copy, frozen all the way down. ExcelJS writes the file from the
   * model it hands back, so `model.style.showRowStripes = true` reaches
   * the file there; here it would change a copy nobody reads, so it says
   * so instead (apps/docs/migration.md).
   */
  get model(): DeepReadonly<TableModel> {
    const entry = findTable(this.sheet.core.tables, this.tableName);
    if (!entry)
      throw new XcellError(
        `this sheet no longer holds a table called ${JSON.stringify(this.tableName)}`,
      );
    return deepFreeze(fromCoreTable(entry));
  }

  /** The name it will have once `commit()` has run, as in ExcelJS. */
  get name(): string {
    return this.renameTo ?? this.model.name;
  }

  /**
   * Renames the table. The sheet is not touched until `commit()`, which
   * puts it through the core's own rename: every structured reference in
   * the workbook follows it, on this sheet and the others, and so do the
   * defined names — which is what Excel does. ExcelJS writes the name
   * and leaves the references reading a table that is gone, and lets a
   * name Excel repairs the file for through (4.4.0 measured, 2026-12-14
   * — two tables called `Other`, and a table called `A1`).
   */
  set name(to: string) {
    // Only the table it was all read against, not its rows: a rename
    // writes no cell, and reading them off a tall table costs dearly.
    this.check();
    this.stamp ??= this.sheet.tableStamp(this.tableName);
    if (typeof to !== 'string' || to.trim() === '' || to.length > 255)
      throw new XcellError(
        'a table name must have 1–255 characters, not only spaces',
      );
    this.renameTo = to;
  }

  /**
   * The name formulas use, which is the file's `displayName`. ExcelJS
   * gives `name` here however the file spells the two, because its getter
   * reads `displyName` (4.4.0); this says what the file says.
   */
  get displayName(): string {
    return this.model.displayName;
  }

  /**
   * The table's top-left cell, which is what `addTable` takes. ExcelJS
   * leaves this undefined on a table it read from a file (4.4.0,
   * 2026-11-27); compat answers the same way wherever the table came from.
   */
  get ref(): string {
    return corner(this.model.tableRef);
  }

  /** The whole table, header and totals rows included. */
  get tableRef(): string {
    return this.model.tableRef;
  }

  get headerRow(): boolean {
    return this.headerRowEdit ?? this.model.headerRow;
  }

  /**
   * Shows or hides the table's header row, as Excel's Header Row checkbox
   * does. The sheet is not touched until `commit()`, which empties the
   * header cells and starts the table a row lower, or takes the row above
   * in and writes each column's name there. The names live on in the
   * table part either way, so turning it back on brings them back.
   *
   * **ExcelJS does something else**: it moves every data row up over the
   * header, so what the header said is gone and the data is no longer
   * where it was (4.4.0, measured 2026-12-15). It also leaves the
   * `<autoFilter>` on a table with no header row, which Excel repairs on
   * open (16.115.2, measured 2026-12-15). compat leaves every data row
   * where it stands and lets the filter go with the header row — so the
   * filter buttons do not come back when it is shown again.
   */
  set headerRow(to: boolean) {
    const now = flag('headerRow', to);
    // The table it was read against, as a rename is: the rows of the
    // table itself are left where they are, so they go unread.
    this.check();
    this.stamp ??= this.sheet.tableStamp(this.tableName);
    this.headerRowEdit = now;
  }

  get totalsRow(): boolean {
    return this.totalsRowEdit ?? this.model.totalsRow;
  }

  /**
   * Shows or hides the table's totals row, as Excel's Total Row checkbox
   * does. The sheet is not touched until `commit()`, which takes the row
   * below the table in and fills it from what the columns say they
   * total, or empties it and gives it back. What the columns say is
   * kept either way, so turning it back on brings the totals back —
   * ExcelJS keeps it too (4.4.0, measured 2026-12-15), and Excel opens
   * such a part without repair (16.115.2). ExcelJS
   * rebuilds the table's cells from its own model here, writing over
   * whatever stood in the row it takes; compat refuses a row that is
   * not empty.
   */
  set totalsRow(to: boolean) {
    const now = flag('totalsRow', to);
    // The table it was read against, as a rename is: the rows of the
    // table itself are left where they are, so they go unread.
    this.check();
    this.stamp ??= this.sheet.tableStamp(this.tableName);
    this.totalsRowEdit = now;
  }

  /**
   * The style name, as `commit()` will leave it. ExcelJS's own getter
   * reads `style.name` where its writer put `style.theme`: it answers
   * `undefined` for a table made or read there, echoes back whatever was
   * assigned to it, and writes nothing — the file keeps the style it had
   * (4.4.0, 2026-11-27 and 2026-12-15). compat answers with the style
   * the table has and writes the one it is given.
   */
  get theme(): string | undefined {
    const asked = this.styleEdit?.theme;
    return asked === undefined ? this.model.style.theme : (asked ?? undefined);
  }

  /**
   * Gives the table one of Excel's built-in styles, or `null` for none.
   * The sheet is not touched until `commit()`, which writes the table's
   * `<tableStyleInfo>`. A name Excel does not know is refused — ExcelJS
   * writes nothing at all here, so there is nothing to be bug-compatible
   * with.
   */
  set theme(to: string | null) {
    if (to !== null && typeof to !== 'string')
      throw new XcellError(
        `a table's theme must be the name of a built-in style or null, not ${JSON.stringify(to)}`,
      );
    this.draw('theme', to);
  }

  get showFirstColumn(): boolean {
    return this.styleEdit?.showFirstColumn ?? this.model.style.showFirstColumn;
  }

  set showFirstColumn(to: boolean) {
    this.draw('showFirstColumn', flag('showFirstColumn', to));
  }

  get showLastColumn(): boolean {
    return this.styleEdit?.showLastColumn ?? this.model.style.showLastColumn;
  }

  set showLastColumn(to: boolean) {
    this.draw('showLastColumn', flag('showLastColumn', to));
  }

  get showRowStripes(): boolean {
    return this.styleEdit?.showRowStripes ?? this.model.style.showRowStripes;
  }

  set showRowStripes(to: boolean) {
    this.draw('showRowStripes', flag('showRowStripes', to));
  }

  get showColumnStripes(): boolean {
    return (
      this.styleEdit?.showColumnStripes ?? this.model.style.showColumnStripes
    );
  }

  set showColumnStripes(to: boolean) {
    this.draw('showColumnStripes', flag('showColumnStripes', to));
  }

  /** Keeps one of the five waiting for `commit()`. */
  private draw<K extends keyof TableStyleEdit>(
    key: K,
    to: TableStyleEdit[K],
  ): void {
    // The table it was read against, as a rename is: the style writes no
    // cell, so the rows are left unread.
    this.check();
    this.stamp ??= this.sheet.tableStamp(this.tableName);
    this.styleEdit = { ...this.styleEdit, [key]: to };
  }

  /** How many columns the table has. */
  get width(): number {
    return this.model.columns.length;
  }

  /**
   * How many data rows it has: no header row, no totals row. Rows added
   * or taken out since the last commit are counted, as in ExcelJS.
   */
  get height(): number {
    if (this.pending) return this.pending.length;
    if (this.empty) return 0;
    const { tableRef, headerRow, totalsRow } = this.model;
    const range = parseRange(tableRef)!;
    return (
      range.bottom - range.top + 1 - (headerRow ? 1 : 0) - (totalsRow ? 1 : 0)
    );
  }

  /** The data rows and the header row: what the filter buttons cover. */
  get filterHeight(): number {
    return this.height + (this.headerRow ? 1 : 0);
  }

  /** Every row of the table, totals row included. */
  get tableHeight(): number {
    return this.filterHeight + (this.totalsRow ? 1 : 0);
  }

  /** Refuses a change to a table the sheet no longer holds. */
  private check(): void {
    if (this.detached)
      throw new XcellError(
        `the table ${JSON.stringify(this.tableName)} this was made for has been removed from the sheet`,
      );
  }

  /**
   * The formula a column's total writes, as text. ExcelJS hands this out
   * so a caller can show the total without writing the file. This builds
   * the formula rather than reading the sheet, as ExcelJS does: for a
   * built-in total it is what compat writes **when it writes that cell**,
   * so a totals cell read from a file keeps the file's own spelling until
   * a commit rewrites it — Excel writes the table-relative `[q]`, which
   * names the same column as the `T[q]` built here. A custom total hands
   * the column's own formula back, which the table part only holds if
   * Excel or the core put it there; ExcelJS keeps a custom formula in the
   * totals cell alone, and on such a file both libraries answer nothing.
   *
   * A built-in total differs from ExcelJS's string in two ways. It spells
   * the table by its **`displayName`**, which is the name a structured
   * reference answers to ("The `name` attribute is used by the object
   * model in Excel. The `displayName` attribute is used by references in
   * formulas" — Microsoft, *Working with SpreadsheetML tables*). ExcelJS
   * spells it by `name`, and on a file where the two differ Excel cannot
   * resolve what it writes: `SUBTOTAL(109,T[q])` against
   * `displayName="D"` opens repaired, as `SUBTOTAL(109,#REF!)` with no
   * value (Excel 16.115.2, 2026-12-18 measured).
   *
   * It also **escapes** `[`, `]`, `#`, `'` and `@` with a `'`, and puts a
   * name with a leading or trailing space in brackets of its own, as the
   * core does when it writes the cell and as Excel reads it. ExcelJS
   * escapes none of them, so a column called `a]b` gives it `T[a]b]`,
   * which stops at the first `]`.
   */
  getFormula(column: TableColumnLike): string | null | undefined {
    const fn = column.totalsRowFunction;
    // A column totalling nothing has no formula. `'none'` and no
    // function at all are the same column: `totalsRowFunction` is the
    // file's own attribute, `none` is its default, and the core models
    // the two alike — so one answer covers both. ExcelJS answers `null`
    // for a column it wrote `none` on and *throws* for the very same
    // column read out of a file that left the attribute out, which is
    // its own default (4.4.0 measured, 2026-12-18), so there is no one
    // ExcelJS answer here to match.
    if (fn === undefined || fn === 'none') return null;
    // A custom total hands back its own formula, and a column that says
    // `custom` while holding none hands back nothing at all — which is
    // what ExcelJS answers there too, rather than the `null` a column
    // totalling nothing gets (4.4.0 measured, 2026-12-18).
    if (fn === 'custom') return column.totalsRowFormula;
    // A name that is no total at all, in ExcelJS's own wording.
    if (!Object.hasOwn(SUBTOTAL_CODE, fn))
      throw new XcellError(`Invalid Totals Row Function: ${String(fn)}`);
    // The name the table will answer to once `commit()` has run, as
    // every other getter here reads: a rename waiting to be committed
    // renames the formula name, and the cell the commit writes says the
    // new one. ExcelJS follows a pending rename here too (4.4.0,
    // 2026-12-18 measured: `t.name = 'New'` then `New[q]`). On a file
    // that spells `name` and `displayName` apart the commit turns the
    // rename down, so nothing is written either way.
    const table = this.renameTo ?? this.displayName;
    return `SUBTOTAL(${SUBTOTAL_CODE[fn]},${structuredReference(table, column.name)})`;
  }

  getColumn(index: number): TableColumn {
    // The column itself goes with the object, so renaming through one
    // handed out before a column went in beside it still names the
    // column it was asked for, as ExcelJS does (4.4.0 measured,
    // 2026-12-14). A place the table has no column at is kept as it was
    // given, so reading it says so.
    return new TableColumn(this, index, this.waiting[index]);
  }
}

/** Table members compat does not carry (apps/docs/migration.md). */
export const PENDING_TABLE = [
  // All four throw on any table read from a file, so there is no ExcelJS
  // behaviour here to carry (4.4.0 measured, 2026-12-18):
  // `cacheState()` "Cannot read properties of undefined (reading
  // 'length')", `store()` and `load()` "Cannot destructure property 'row'
  // of 'table.tl' as it is undefined.", `validate()` "Table must have
  // ref". On a table it made itself they are the steps its constructor
  // and `commit` have already run, which compat does through the core.
  // None of them is declared in ExcelJS's own `index.d.ts`.
  'cacheState',
  'store',
  'load',
  'validate',
] as const;

/**
 * The read-only properties. ExcelJS lets each of these be assigned and
 * writes the change on `commit()`; compat's `commit()` carries changed
 * rows only, so a setter says so rather than changing a copy nobody
 * will read.
 */
definePending(Table.prototype, PENDING_TABLE);

const READ_ONLY = ['displayName', 'ref', 'tableRef', 'model'] as const;

for (const name of READ_ONLY)
  Object.defineProperty(Table.prototype, name, {
    ...Object.getOwnPropertyDescriptor(Table.prototype, name),
    set(): never {
      throw new XcellError(
        `@xcelljs/compat cannot change \`${name}\` on a table yet: \`commit()\` carries rows, columns added or taken away, names, what a column puts in the totals row, whether there is one, whether there is a header row, which columns draw a filter button and how the table is drawn, not the other properties; see https://xcelljs.github.io/xcelljs/migration`,
      );
    },
  });

/**
 * What ExcelJS's `index.d.ts` declares on a table, by what it is made
 * with, and its class does not have: reading one answers `undefined`, and
 * what is assigned is never written (4.4.0 measured, 2027-01-02). An
 * assignment that would be lost says what does the same.
 */
const NOT_ON_A_TABLE = {
  columns: '`addColumn`, `removeColumns` and `getColumn`',
  rows: '`addRow` and `removeRows`',
  style: '`theme`, `showRowStripes` and the three beside it',
} as const;

for (const [name, instead] of Object.entries(NOT_ON_A_TABLE))
  Object.defineProperty(Table.prototype, name, {
    configurable: true,
    get: () => undefined,
    set(): never {
      throw new XcellError(
        `@xcelljs/compat cannot change \`${name}\` on a table, and ExcelJS loses it: use ${instead}, then \`commit()\`; see https://xcelljs.github.io/xcelljs/migration`,
      );
    },
  });

/**
 * What ExcelJS writes of a column on `commit()` and compat has nowhere to
 * put: `style` is the column's own format, which the core gives a table
 * only as it is made. ExcelJS has it as a property, so an assignment that
 * would be lost says so rather than landing on the object.
 */
const PENDING_COLUMN = ['style'] as const;

for (const name of PENDING_COLUMN)
  Object.defineProperty(TableColumn.prototype, name, {
    configurable: true,
    get: () => undefined,
    set(): never {
      throw new XcellError(
        `@xcelljs/compat cannot change \`${name}\` on a table column: a column's own format is the core's to write as the table is made; see https://xcelljs.github.io/xcelljs/migration`,
      );
    },
  });

/**
 * What `commit()` is to say about how the table is drawn. A key that is
 * not here was not asked about and stays as the table has it.
 */
export interface TableStyleEdit {
  /** `null` for no style at all, which is how ExcelJS spells it too. */
  readonly theme?: string | null;
  readonly showFirstColumn?: boolean;
  readonly showLastColumn?: boolean;
  readonly showRowStripes?: boolean;
  readonly showColumnStripes?: boolean;
}

/**
 * The same change in the core's words. Only what was asked for is here:
 * the core leaves the rest of the `<tableStyleInfo>` as the file has it.
 */
export function toCoreStyleEdit(edit: TableStyleEdit): TableStyleInput {
  return {
    ...(edit.theme === undefined ? {} : { name: edit.theme }),
    ...(edit.showFirstColumn === undefined
      ? {}
      : { firstColumn: edit.showFirstColumn }),
    ...(edit.showLastColumn === undefined
      ? {}
      : { lastColumn: edit.showLastColumn }),
    ...(edit.showRowStripes === undefined
      ? {}
      : { rowStripes: edit.showRowStripes }),
    ...(edit.showColumnStripes === undefined
      ? {}
      : { columnStripes: edit.showColumnStripes }),
  };
}

/**
 * One of the four flags, which must be said outright. ExcelJS writes
 * whatever is truthy (`value ? '1' : '0'`), so `1` and `'yes'` band the
 * rows there; compat says what it cannot carry rather than reading a
 * value the caller did not mean.
 */
function flag(name: string, to: unknown): boolean {
  if (typeof to !== 'boolean')
    throw new XcellError(
      `a table's \`${name}\` must be true or false, not ${JSON.stringify(to)}`,
    );
  return to;
}

/** Whether two columns put the same thing in the totals row. */
function sameTotal(
  one: TotalsEdit | undefined,
  other: TotalsEdit | undefined,
): boolean {
  if (one === undefined || other === undefined) return one === other;
  return (
    one.label === other.label &&
    one.function === other.function &&
    // The sheet holds a formula without its leading `=`, which is how a
    // setter may well have been given it.
    one.formula?.replace(/^=/, '') === other.formula?.replace(/^=/, '')
  );
}

/** What the core is to write for a column's totals cell. */
function toCoreTotal(
  edit: TotalsEdit | undefined,
): TableTotalInput | undefined {
  if (edit === undefined) return undefined;
  const { label, function: fn, formula } = edit;
  return {
    ...(label === undefined ? {} : { totalsLabel: label }),
    ...(fn === undefined ? {} : { totalsFunction: fn }),
    ...(formula === undefined ? {} : { totalsFormula: formula }),
  };
}

/**
 * What a column of the table already puts in the totals row. The table
 * never says `none` where a column totals nothing: it says nothing
 * (`fromCoreTable`).
 */
function toWaitingTotal(
  column: DeepReadonly<TableColumnModel>,
): TotalsEdit | undefined {
  const {
    totalsRowLabel: label,
    totalsRowFunction: fn,
    totalsRowFormula: formula,
  } = column;
  if (label === undefined && fn === undefined && formula === undefined)
    return undefined;
  return {
    ...(label === undefined ? {} : { label }),
    ...(fn === undefined ? {} : { function: fn }),
    ...(formula === undefined ? {} : { formula }),
  };
}

/** The name of a column to add. */
function columnNameOf(column: TableColumnLike): string {
  if (typeof column !== 'object' || column === null)
    throw new XcellError('a table column needs an object with a name');
  const { name } = column;
  // The core keeps a table column name of 1-255 characters that are not
  // all spaces, and says so as a column is renamed — which is halfway
  // through a commit, so the same is said here first.
  if (typeof name !== 'string' || name.trim() === '' || name.length > 255)
    throw new XcellError(
      'a table column name must have 1–255 characters, not only spaces',
    );
  return name;
}

/** What a column to add brings with it, checked as `addTable` checks it. */
function addedColumn(column: TableColumnLike, at: number): AddedColumn {
  const { name: _, filterButton, ...total } = toCoreColumn(column, at, true);
  return {
    filterButton: filterButton === true,
    total: Object.keys(total).length > 0 ? total : undefined,
    result: toCoreResult(column.totalsRowResult),
    style: columnStyle(column.style, at) ?? [],
  };
}

/** A place in a list, as ExcelJS's table methods count them: from 0. */
function checkIndex(given: number, last: number, what: string): void {
  if (!Number.isInteger(given) || given < 0 || given > last)
    throw new XcellError(
      `${what} must be a whole number from 0 to ${last}, not ${given}`,
    );
}
