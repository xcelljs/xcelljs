import type {
  TableModel,
  TableStyle,
  TableTotal,
  TotalsFunction,
} from '../codec/tables';
import type { WorksheetPart } from '../codec/worksheet';
import type { CellRange } from '../model/address';
import type { CellValue } from '../model/value';

import { overlaps } from '../codec/ranges';
import { readAutoFilter } from '../codec/sheet-settings';
import {
  TOTALS_SUBTOTAL,
  checkColumnNames,
  checkTableName,
  columnReference,
  filterButtons,
} from '../codec/tables';
import {
  MAX_ROWS,
  columnName,
  formatRange,
  parseRange,
} from '../model/address';
import { toStoredFormula } from '../model/formula';
import { WriteError, XcellError } from '../util/errors';
import { assertXmlText } from '../xml';

/** How a table is drawn. Every flag defaults as in Excel's dialog. */
export interface TableStyleInput {
  /** A built-in style (`'TableStyleMedium2'`, the default), or `null` for none. */
  readonly name?: string | null;
  /** Bold first column (default `false`). */
  readonly firstColumn?: boolean;
  /** Bold last column (default `false`). */
  readonly lastColumn?: boolean;
  /** Banded rows (default `true`). */
  readonly rowStripes?: boolean;
  /** Banded columns (default `false`). */
  readonly columnStripes?: boolean;
}

/** One column of a table to add: its name, and what it totals. */
export interface TableColumnInput {
  readonly name: string;
  /** Text for the column's totals cell (needs `totalsRow`). */
  readonly totalsLabel?: string;
  /**
   * What the column's totals cell adds up (needs `totalsRow`). Each one is
   * written as the `SUBTOTAL` Excel writes for it, over the column's data;
   * `'custom'` writes `totalsFormula` instead.
   */
  readonly totalsFunction?: TotalsFunction;
  /** The formula of a `'custom'` function, without the leading `=`. */
  readonly totalsFormula?: string;
  /**
   * Whether this column's header cell draws a filter button (default
   * `true`; needs `autoFilter` and a header row).
   */
  readonly filterButton?: boolean;
}

/** A table to add. */
export interface TableInput {
  /**
   * The name formulas use (`Sales[Q1]`): a letter, `_` or `\` first, then
   * letters, digits, `_` and `.`. Unique across the workbook's tables and
   * defined names, ignoring case.
   */
  readonly name: string;
  /**
   * The part's `name` attribute, where it is to say something other than
   * `name` above. The two are the file's own two names: `displayName` is
   * what a structured reference answers to, `name` is the handle the
   * object model uses, and ECMA-376 only *should* have them agree. Excel
   * writes them the same and this leaves them the same; give it only to
   * write a file that spells them apart. It must pass the same name rules
   * and be free of every other name, as `name` is.
   */
  readonly nameAttribute?: string;
  /** The whole table (`'A1:D20'`), header row included. */
  readonly ref: string;
  /**
   * Column names, one per column. With a header row they are written to the
   * header cells; without them the header cells give the names (see
   * {@link Worksheet.addTable}).
   */
  readonly columns?: readonly (string | TableColumnInput)[];
  /** Whether the first row is a header row (default `true`). */
  readonly headerRow?: boolean;
  /**
   * Whether the last row of `ref` is a totals row (default `false`), as
   * Excel's "Total Row" writes one: its cells come from the columns'
   * `totalsLabel` and `totalsFunction`, and must be empty. Say `false` to
   * give the columns totals of a row that is not shown: the table keeps
   * them for the day it is (see {@link Worksheet.setTableTotalsRow}).
   * Left out, a column that totals something is refused.
   */
  readonly totalsRow?: boolean;
  /** Filter buttons in the header row (default `true`; needs a header row). */
  readonly autoFilter?: boolean;
  /** A style name, flags, or `null` for no style (default `'TableStyleMedium2'`). */
  readonly style?: string | TableStyleInput | null;
}

/** A table on a sheet. */
export interface TableEntry {
  /** The name formulas use, which is the file's `displayName`. */
  readonly name: string;
  /**
   * The file's `name` attribute, when it says something else. Excel writes
   * the two the same; a file that does not is read as it is written.
   */
  readonly nameAttribute?: string;
  /** The whole table, header and totals rows included. */
  readonly ref: string;
  readonly columns: readonly string[];
  /** What each column puts in the totals row, by column. */
  readonly totals: readonly (TableTotal | undefined)[];
  readonly headerRow: boolean;
  readonly totalsRow: boolean;
  readonly autoFilter: boolean;
  /** Whether each column draws a filter button, by column. */
  readonly buttons: readonly boolean[];
  /** `undefined` when the table has no `<tableStyleInfo>`. */
  readonly style: TableStyleEntry | undefined;
}

/** How a table is drawn, as read. */
export interface TableStyleEntry {
  /** `undefined` for no style. */
  readonly name: string | undefined;
  readonly firstColumn: boolean;
  readonly lastColumn: boolean;
  readonly rowStripes: boolean;
  readonly columnStripes: boolean;
}

export function readTables(part: WorksheetPart): TableEntry[] {
  return part.tables.list().map(toEntry);
}

function toEntry(table: TableModel): TableEntry {
  const style = table.style;
  return {
    name: table.name,
    ...(table.nameAttribute === undefined
      ? {}
      : { nameAttribute: table.nameAttribute }),
    ref: formatRange(table.ref),
    columns: [...table.columns],
    totals: table.columns.map((_, i) => table.totals?.[i]),
    headerRow: table.headerRow,
    totalsRow: table.totalsRow,
    autoFilter: table.autoFilter,
    buttons: filterButtons(table),
    style: style && {
      name: style.name,
      firstColumn: style.showFirstColumn,
      lastColumn: style.showLastColumn,
      rowStripes: style.showRowStripes,
      columnStripes: style.showColumnStripes,
    },
  };
}

const STYLE_NAME =
  /^TableStyle(?:Light([1-9]|1\d|2[01])|Medium([1-9]|1\d|2[0-8])|Dark([1-9]|1[01]))$/;

/** A checked table, before its header and totals cells are written. */
export interface PlannedTable {
  readonly table: Omit<TableModel, 'id'>;
  /** Header cells to set to their column name (in-memory sheets only). */
  readonly headerWrites: readonly { row: number; col: number }[];
  /** Totals cells to write: a label or a formula (in-memory sheets only). */
  readonly totalsWrites: readonly {
    row: number;
    col: number;
    value: CellValue;
  }[];
}

/**
 * Checks a table to add against the name rules, the workbook's other names,
 * and the sheet's tables, merges and autofilter, and works out its column
 * names. `cell` reads a header cell; the streaming writer passes none and
 * then needs `columns`.
 */
export function planTable(
  input: TableInput,
  part: WorksheetPart,
  takenNames: ReadonlySet<string>,
  cell?: (row: number, col: number) => CellValue | undefined,
): PlannedTable {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('a table must be an object');
  const { name, ref: refText, columns, style } = input;
  checkTableName(name);
  if (takenNames.has(name.toLowerCase()))
    throw new WriteError(
      `the name "${name}" is taken by another table or a defined name (names ignore case)`,
    );
  // The second name is a name like the first: it has to pass the same
  // rules and be free of everything the first is free of, or `name` and
  // `displayName` could point two readers at two different tables. Saying
  // the very same name twice asks for what Excel writes, so it is kept as
  // nothing; a name that differs only in case still differs, and the file
  // says both (ExcelJS 4.4.0 writes `name="T" displayName="t"` too,
  // measured 2026-12-19).
  // Read once: a getter answering differently each time would be
  // checked on one name and written with another.
  const given: unknown = input.nameAttribute;
  let nameAttribute: string | undefined;
  if (given !== undefined) {
    checkTableName(given);
    if (given !== name) {
      // Names ignore case, so one that differs from `name` by case alone
      // is this table's own name and can be taken by no one else.
      if (
        given.toLowerCase() !== name.toLowerCase() &&
        takenNames.has(given.toLowerCase())
      )
        throw new WriteError(
          `the name "${given}" is taken by another table or a defined name (names ignore case)`,
        );
      nameAttribute = given;
    }
  }
  if (typeof refText !== 'string')
    throw new TypeError('ref must be a range such as "A1:D20"');
  const ref = parseRange(refText);
  if (!ref) throw new XcellError(`invalid range: ${refText}`);
  const headerRow = flag('headerRow', input.headerRow, true);
  const totalsRow = flag('totalsRow', input.totalsRow, false);
  const autoFilter = flag('autoFilter', input.autoFilter, true);
  if (headerRow && ref.bottom === ref.top)
    throw new WriteError(
      `table "${name}" needs a row below its header row (${formatRange(ref)})`,
    );
  // Excel's totals row is the last row of the table and never the only
  // data row: the rows between the two are what it adds up.
  if (totalsRow && ref.bottom - ref.top < (headerRow ? 2 : 1))
    throw new WriteError(
      `table "${name}" needs a row above its totals row (${formatRange(ref)})`,
    );
  checkPlacement(part, ref, `table "${name}"`);

  const width = ref.right - ref.left + 1;
  let names: string[];
  let totals: (TableTotal | undefined)[] = [];
  let buttons: boolean[] | undefined;
  const headerWrites: { row: number; col: number }[] = [];
  if (columns !== undefined) {
    if (!Array.isArray(columns))
      throw new TypeError('columns must be an array of names');
    if (columns.length !== width)
      throw new WriteError(
        `table "${name}" spans ${width} columns but ${columns.length} names were given`,
      );
    names = (columns as readonly (string | TableColumnInput)[]).map(
      (column, i) => columnName_(column, name, i),
    );
    totals = (columns as readonly (string | TableColumnInput)[]).map(
      // Said to be `false` is a row known to be hidden; left out, it may
      // be one forgotten, and the totals would show nowhere.
      (column, i) =>
        totalOf(column, name, input.totalsRow !== undefined, names[i]!),
    );
    buttons = (columns as readonly (string | TableColumnInput)[]).map(
      (column, i) =>
        typeof column === 'string'
          ? true
          : flag(`columns[${i}].filterButton`, column.filterButton, true),
    );
  } else if (!headerRow) {
    names = Array.from({ length: width }, (_, i) => `Column${i + 1}`);
  } else if (cell) {
    names = headerNames(ref, cell);
  } else {
    throw new WriteError(
      `table "${name}": give the column names (the header row is written with them)`,
    );
  }
  checkColumnNames(names);
  if (headerRow && cell) {
    for (let i = 0; i < width; i++) {
      const col = ref.left + i;
      const value = cell(ref.top, col);
      if (value?.kind !== 'string' || value.value !== names[i])
        headerWrites.push({ row: ref.top, col });
    }
  }
  const totalsWrites: { row: number; col: number; value: CellValue }[] = [];
  if (totalsRow) {
    for (let i = 0; i < width; i++) {
      const col = ref.left + i;
      // A cell holding only a style is empty; its style stays.
      if (cell && (cell(ref.bottom, col)?.kind ?? 'empty') !== 'empty')
        throw new WriteError(
          `table "${name}": the totals cell ${columnName(col)}${ref.bottom} is not empty`,
        );
      const value = totalsValue(totals[i], name, names[i]!);
      if (value) totalsWrites.push({ row: ref.bottom, col, value });
    }
  }
  return {
    table: {
      name,
      ...(nameAttribute === undefined ? {} : { nameAttribute }),
      ref,
      columns: names,
      ...(totals.some((total) => total !== undefined) ? { totals } : {}),
      headerRow,
      totalsRow,
      autoFilter: headerRow && autoFilter,
      ...(buttons?.some((shown) => !shown) ? { buttons } : {}),
      style: toStyle(style),
    },
    headerWrites,
    totalsWrites,
  };
}

/** What one column puts in the totals row, as `addTable` takes it. */
export type TableTotalInput = Omit<TableColumnInput, 'name'>;

/** A checked totals row entry, before the cell and the part are written. */
export interface PlannedTotal {
  /** The column, from 0. */
  readonly index: number;
  /** What the part says, or `undefined` for a column totalling nothing. */
  readonly total: TableTotal | undefined;
  /** What the totals cell holds; `undefined` empties it. */
  readonly value: CellValue | undefined;
}

/**
 * Checks what a column is to put in the totals row of a table, and what
 * its cell then holds where the row is shown. Changes nothing.
 */
export function planTotal(
  table: TableModel,
  column: string | number,
  input: TableTotalInput | undefined,
): PlannedTotal {
  const index =
    typeof column === 'number'
      ? column
      : table.columns.findIndex(
          (name) => name.toLowerCase() === column.toLowerCase(),
        );
  if (!Number.isInteger(index) || index < 0 || index >= table.columns.length)
    throw new WriteError(
      `table "${table.name}" has no column ${JSON.stringify(column)}`,
    );
  const name = table.columns[index]!;
  const total =
    input === undefined
      ? undefined
      : totalOf({ name, ...input }, table.name, true, name);
  return { index, total, value: totalsValue(total, table.name, name) };
}

/** One column's name, from a name or a column object. */
function columnName_(
  column: string | TableColumnInput,
  table: string,
  index: number,
): string {
  if (typeof column === 'string') return column;
  if (typeof column !== 'object' || column === null)
    throw new TypeError('a column must be a name or an object');
  if (typeof column.name !== 'string')
    throw new TypeError(
      `table "${table}": column ${index + 1} needs a name string`,
    );
  return column.name;
}

/** What a column object says its totals cell holds. */
function totalOf(
  column: string | TableColumnInput,
  table: string,
  totalsRow: boolean,
  name: string,
): TableTotal | undefined {
  if (typeof column === 'string') return undefined;
  const { totalsLabel: label, totalsFunction, totalsFormula } = column;
  // A formula that was given says a custom total, even when it says
  // nothing else: `''` is a formula asked for and not written, which is
  // refused below, not a column left totalling nothing.
  if (
    label === undefined &&
    totalsFunction === undefined &&
    totalsFormula === undefined
  )
    return undefined;
  if (!totalsRow)
    throw new WriteError(
      `table "${table}": column "${name}" totals something, but the table has no totals row`,
    );
  if (label !== undefined && typeof label !== 'string')
    throw new TypeError('totalsLabel must be a string');
  if (label !== undefined) assertXmlText(label);
  const fn =
    totalsFunction ?? (totalsFormula !== undefined ? 'custom' : undefined);
  if (label !== undefined && fn !== undefined)
    throw new WriteError(
      `table "${table}": column "${name}" has both a totals label and a totals ${totalsFunction !== undefined ? 'function' : 'formula'}, and the cell holds one of them`,
    );
  // By its own keys: `in` would take `toString` and the rest of what
  // every object inherits, and write them into the cell's `SUBTOTAL`.
  if (
    fn !== undefined &&
    !(fn === 'custom' || Object.hasOwn(TOTALS_SUBTOTAL, fn))
  )
    throw new WriteError(
      `table "${table}": column "${name}" has an unknown totals function (${JSON.stringify(fn)})`,
    );
  if (fn === 'custom' && typeof totalsFormula !== 'string')
    throw new WriteError(
      `table "${table}": column "${name}" needs a totalsFormula for a custom total`,
    );
  // A formula of nothing is not one: Excel repairs a cell holding `=` or
  // blanks, and ExcelJS 4.4.0 writes them as they come (measured
  // 2026-12-14: `''` leaves the cell out, `'='` writes `<f>=</f>`).
  if (
    fn === 'custom' &&
    (totalsFormula as string).trim().replace(/^=/, '').trim() === ''
  )
    throw new WriteError(
      `table "${table}": column "${name}" has a totalsFormula of nothing (${JSON.stringify(totalsFormula)}), and Excel would repair the cell`,
    );
  // The label and the formula are written to the cell and to the part:
  // check them here, before a cell is changed. The formula is stored as
  // Excel stores one (`_xlfn.` and the rest), so both sides say the same.
  const stored =
    fn === 'custom'
      ? toStoredFormula((totalsFormula as string).replace(/^=/, '')).formula
      : undefined;
  if (stored !== undefined) assertXmlText(stored);
  if (fn !== 'custom' && totalsFormula !== undefined)
    throw new WriteError(
      `table "${table}": column "${name}" has a totalsFormula, which only a custom total writes`,
    );
  return {
    ...(label !== undefined ? { label } : {}),
    ...(fn !== undefined ? { function: fn } : {}),
    ...(stored !== undefined ? { formula: stored } : {}),
  };
}

/** The cell a column's total writes, as Excel writes it. */
function totalsValue(
  total: TableTotal | undefined,
  table: string,
  column: string,
): CellValue | undefined {
  if (!total) return undefined;
  if (total.label !== undefined) return { kind: 'string', value: total.label };
  // A part can say a column totals with a formula of its own and hold
  // none — ExcelJS writes exactly that, keeping the formula in the cell
  // alone (4.4.0, measured 2026-12-15) — and then there is nothing to
  // write; the part goes on saying it.
  if (total.function === 'custom' && total.formula === undefined)
    return undefined;
  // No cached result: xcelljs does not calculate, and Excel fills it in.
  const code =
    TOTALS_SUBTOTAL[total.function as Exclude<TotalsFunction, 'custom'>];
  const formula =
    total.function === 'custom'
      ? total.formula!
      : `SUBTOTAL(${code},${columnReference(table, column)})`;
  // The cell says what the part says.
  return { kind: 'formula', formula };
}

/**
 * Refuses a range that would overlap one of the sheet's tables, merges or
 * its autofilter: Excel repairs (drops) such a table.
 */
/** A checked resize, before its header cells are written. */
export interface PlannedResize {
  readonly ref: CellRange;
  /** Names for the columns the resize takes in, in order. */
  readonly names: readonly string[];
  /** Header cells to set to their column name. */
  readonly headerWrites: readonly {
    row: number;
    col: number;
    name: string;
  }[];
}

/**
 * Checks resizing `table` to `refText` against the sheet's other tables,
 * merges and autofilter, and names the columns it takes in: as Excel does
 * (measured 2026-11-22), a header cell that says something keeps saying
 * it and names its column, and an empty one is written `ColumnN`.
 */
export function planResize(
  table: TableModel,
  refText: string,
  part: WorksheetPart,
  cell: (row: number, col: number) => CellValue | undefined,
): PlannedResize {
  if (typeof refText !== 'string')
    throw new TypeError('ref must be a range such as "A1:D20"');
  const ref = parseRange(refText);
  if (!ref) throw new XcellError(`invalid range: ${refText}`);
  checkPlacement(part, ref, `table "${table.name}"`, table);
  const taken = new Set(
    table.columns
      .slice(0, ref.right - ref.left + 1)
      .map((c) => c.toLowerCase()),
  );
  const names: string[] = [];
  const headerWrites: { row: number; col: number; name: string }[] = [];
  for (let col = table.ref.right + 1; col <= ref.right; col++) {
    const value = table.headerRow ? cell(ref.top, col) : undefined;
    let base = headerText(value, col, ref.top);
    if (base === undefined)
      for (let n = 1; ; n++) {
        base = `Column${n}`;
        if (!taken.has(base.toLowerCase())) break;
      }
    let name = base;
    for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${base}${n}`;
    taken.add(name.toLowerCase());
    names.push(name);
    if (table.headerRow && (value?.kind !== 'string' || value.value !== name))
      headerWrites.push({ row: ref.top, col, name });
    // A column it takes in totals nothing: its totals cell must be empty,
    // or the cell and the part would disagree (as `addTable` checks).
    if (table.totalsRow && (cell(ref.bottom, col)?.kind ?? 'empty') !== 'empty')
      throw new WriteError(
        `table "${table.name}": the totals cell ${columnName(col)}${ref.bottom} is not empty`,
      );
  }
  checkColumnNames([
    ...table.columns.slice(0, ref.right - ref.left + 1),
    ...names,
  ]);
  return { ref, names, headerWrites };
}

/** What a header cell says its column is called, or `undefined` for empty. */
function headerText(
  value: CellValue | undefined,
  col: number,
  row: number,
): string | undefined {
  switch (value?.kind ?? 'empty') {
    case 'empty':
      return undefined;
    case 'string': {
      const text = (value as { value: string }).value;
      return text.trim() === '' ? undefined : text;
    }
    case 'richText':
      return (value as { runs: readonly { text: string }[] }).runs
        .map((r) => r.text)
        .join('');
    case 'number':
      return String((value as { value: number }).value);
    case 'boolean':
      return (value as { value: boolean }).value ? 'TRUE' : 'FALSE';
    default:
      throw new WriteError(
        `header cell ${columnName(col)}${row} holds a ${value!.kind}; empty it first`,
      );
  }
}

export function checkPlacement(
  part: WorksheetPart,
  range: CellRange,
  what: string,
  except?: TableModel,
): void {
  checkOutsideTables(part, range, what, except);
  const merge = part.merges.overlap(range);
  if (merge)
    throw new WriteError(
      `cannot place ${what} over ${formatRange(range)}: it overlaps the merged range ${formatRange(merge)}`,
    );
  const filter = parseRange(readAutoFilter(part.section('autoFilter')) ?? '');
  if (filter && overlaps(filter, range))
    throw new WriteError(
      `cannot place ${what} over ${formatRange(range)}: it overlaps the sheet's autofilter (${formatRange(filter)})`,
    );
}

/** Refuses a merge or autofilter over one of the sheet's tables. */
export function checkOutsideTables(
  part: WorksheetPart,
  range: CellRange,
  what: string,
  except?: TableModel,
): void {
  const table = part.tables.overlapping(range, except);
  if (table)
    throw new WriteError(
      `cannot place ${what} over ${formatRange(range)}: it overlaps table "${table.name}" (${formatRange(table.ref)})`,
    );
}

/**
 * Column names from the header cells, as Excel derives them: text as is,
 * numbers and booleans as text, `ColumnN` for an empty cell, and a number
 * appended to repeats. Formulas, dates and errors are refused: give
 * `columns` instead.
 */
function headerNames(
  ref: CellRange,
  cell: (row: number, col: number) => CellValue | undefined,
): string[] {
  const names: string[] = [];
  const seen = new Set<string>();
  for (let col = ref.left; col <= ref.right; col++) {
    const value = cell(ref.top, col);
    const i = col - ref.left + 1;
    let base: string;
    switch (value?.kind ?? 'empty') {
      case 'empty':
        base = `Column${i}`;
        break;
      case 'string':
        base = (value as { value: string }).value;
        if (base.trim() === '') base = `Column${i}`;
        break;
      case 'richText':
        base = (value as { runs: readonly { text: string }[] }).runs
          .map((r) => r.text)
          .join('');
        break;
      case 'number':
        base = String((value as { value: number }).value);
        break;
      case 'boolean':
        base = (value as { value: boolean }).value ? 'TRUE' : 'FALSE';
        break;
      default:
        throw new WriteError(
          `header cell ${columnName(col)}${ref.top} holds a ${value!.kind}; give the column names instead`,
        );
    }
    let candidate = base;
    for (let n = 2; seen.has(candidate.toLowerCase()); n++)
      candidate = `${base}${n}`;
    seen.add(candidate.toLowerCase());
    names.push(candidate);
  }
  return names;
}

function toStyle(
  style: string | TableStyleInput | null | undefined,
): TableStyle | undefined {
  const input: TableStyleInput =
    style === undefined
      ? {}
      : style === null
        ? { name: null }
        : typeof style === 'string'
          ? { name: style }
          : style;
  if (typeof input !== 'object')
    throw new TypeError('style must be a style name, an object or null');
  const name = input.name === undefined ? 'TableStyleMedium2' : input.name;
  if (name !== null && (typeof name !== 'string' || !STYLE_NAME.test(name)))
    throw new WriteError(
      `table style must be a built-in one (TableStyleLight1–21, TableStyleMedium1–28, TableStyleDark1–11), not ${JSON.stringify(name)}`,
    );
  return {
    name: name ?? undefined,
    showFirstColumn: flag('firstColumn', input.firstColumn, false),
    showLastColumn: flag('lastColumn', input.lastColumn, false),
    showRowStripes: flag('rowStripes', input.rowStripes, true),
    showColumnStripes: flag('columnStripes', input.columnStripes, false),
  };
}

/** How a table a change leaves drawn, and what to write in the part. */
export interface PlannedStyle {
  readonly style: TableStyle;
  /**
   * The `<tableStyleInfo>` attributes to write — only the ones the change
   * asks about and the table does not already say. Empty for a change
   * that asks for what the table says, which writes nothing.
   */
  readonly attributes: readonly (readonly [string, string | undefined])[];
}

/**
 * Checks a change to how a table is drawn against Excel's style names and
 * works out what the part is to say. Keys the change leaves out stay as
 * the table has them — a file that says nothing about a flag says what
 * Excel reads there, `false`, and a style name xcelljs does not know is
 * only refused when it is the one being set (a file is free to carry a
 * custom style, and a flag can still be changed on such a table).
 */
export function planStyle(
  table: TableModel,
  style: string | TableStyleInput | null,
): PlannedStyle {
  const given: TableStyleInput =
    style === null
      ? { name: null }
      : typeof style === 'string'
        ? { name: style }
        : style;
  if (typeof given !== 'object')
    throw new TypeError('style must be a style name, an object or null');
  const name = given.name === undefined ? undefined : (given.name ?? null);
  if (
    name !== undefined &&
    name !== null &&
    (typeof name !== 'string' || !STYLE_NAME.test(name))
  )
    throw new WriteError(
      `table style must be a built-in one (TableStyleLight1–21, TableStyleMedium1–28, TableStyleDark1–11), not ${JSON.stringify(name)}`,
    );
  // A table with no `<tableStyleInfo>` is not a table whose flags are
  // all off: Excel bands the rows of one (measured 16.115.2, 2026-12-15
  // — `show table style row stripes` was true for a table whose part had
  // none, and false once it had one that left the attribute out). So it
  // stands here as the table Excel draws, banded rows and all.
  const held = table.style;
  const was: TableStyle = held ?? UNDRAWN;
  const now: TableStyle = {
    name: name === undefined ? was.name : (name ?? undefined),
    showFirstColumn: flag(
      'firstColumn',
      given.firstColumn,
      was.showFirstColumn,
    ),
    showLastColumn: flag('lastColumn', given.lastColumn, was.showLastColumn),
    showRowStripes: flag('rowStripes', given.rowStripes, was.showRowStripes),
    showColumnStripes: flag(
      'columnStripes',
      given.columnStripes,
      was.showColumnStripes,
    ),
  };
  const flags = [
    'showFirstColumn',
    'showLastColumn',
    'showRowStripes',
    'showColumnStripes',
  ] as const;
  // Asking for what the table already says is no change at all: the part
  // is then left as it is, every byte of it.
  if (now.name === was.name && flags.every((key) => now[key] === was[key]))
    return { style: now, attributes: [] };
  const attributes: (readonly [string, string | undefined])[] = [];
  // A part with no element gets the whole of it, because an element that
  // leaves a flag out says it is off where having no element at all does
  // not: writing only what was named would quietly stop the banding.
  // One that has it is edited where it differs, so what the file leaves
  // out stays out.
  if (held === undefined || now.name !== was.name)
    attributes.push(['name', now.name]);
  for (const key of flags)
    if (held === undefined || now[key] !== was[key])
      attributes.push([key, now[key] ? '1' : '0']);
  return { style: now, attributes };
}

/**
 * Checks a table would still have a data row once `row` has gone. Excel
 * keeps one in every table, and a file can arrive with barely any —
 * ExcelJS writes a header row and a totals row over no data at all for
 * `rows: []` (4.4.0, measured 2026-12-15) — where taking one away would
 * leave an upside-down range behind.
 */
function checkDataRowLeft(table: TableModel, row: 'header' | 'totals'): void {
  const { top, bottom } = table.ref;
  const left =
    bottom -
    top +
    1 -
    (table.headerRow && row !== 'header' ? 1 : 0) -
    (table.totalsRow && row !== 'totals' ? 1 : 0) -
    1;
  if (left < 1)
    throw new WriteError(
      `table "${table.name}" has no data row beside its ${row} row, so hiding the row would leave it with none`,
    );
}

/**
 * Checks a part names a column for every column its range covers. It can
 * say fewer — they may stand inside a compatibility wrapper, which
 * nothing here reads — and then a row of names is one this cannot write
 * or look for.
 */
function checkColumnsCover(table: TableModel, row: 'header' | 'totals'): void {
  const width = table.ref.right - table.ref.left + 1;
  if (table.columns.length === width) return;
  throw new WriteError(
    `table "${table.name}" names ${table.columns.length} of its ${width} columns, so its ${row} row cannot be written`,
  );
}

/**
 * Checks showing or hiding a table's header row. Hiding it empties the
 * header cells — the column names live on in the part, which is where
 * showing it again reads them — and leaves the table starting a row
 * lower. Showing it takes the row above in, which must be empty across
 * the table's columns and free of merges, other tables and the sheet's
 * autofilter, and writes each column's name there.
 *
 * ExcelJS instead moves every data row up over the header (4.4.0,
 * measured 2026-12-15), losing what the header said; it also leaves the
 * `<autoFilter>` on a table with no header row, which Excel repairs on
 * open (16.115.2, measured 2026-12-15).
 */
export function planHeaderRow(
  table: TableModel,
  on: boolean,
  part: WorksheetPart,
  cell: (row: number, col: number) => CellValue | undefined,
): PlannedTotalsRow {
  const { top, left, right } = table.ref;
  checkColumnsCover(table, 'header');
  if (on) {
    if (top - 1 < 1)
      throw new WriteError(
        `table "${table.name}" starts on the first row of the sheet, so there is no row for a header row`,
      );
    const ref = { ...table.ref, top: top - 1 };
    checkPlacement(part, ref, `table "${table.name}"`, table);
    const writes: { row: number; col: number; value: CellValue }[] = [];
    const guarded: { row: number; col: number }[] = [];
    for (let col = left; col <= right; col++) {
      // A cell holding only a style is empty; its style stays.
      if ((cell(ref.top, col)?.kind ?? 'empty') !== 'empty')
        throw new WriteError(
          `table "${table.name}": the header cell ${columnName(col)}${ref.top} is not empty`,
        );
      writes.push({
        row: ref.top,
        col,
        value: { kind: 'string', value: table.columns[col - left]! },
      });
      guarded.push({ row: ref.top, col });
    }
    return { ref, writes, clears: [], guarded };
  }
  checkDataRowLeft(table, 'header');
  const clears: { row: number; col: number }[] = [];
  for (let col = left; col <= right; col++) {
    // Only the name the part itself says may be emptied: that is all
    // showing the row again would write back.
    const name = table.columns[col - left]!;
    const held = cell(top, col) ?? { kind: 'empty' };
    if (held.kind !== 'string' || held.value !== name)
      throw new WriteError(
        `table "${table.name}": the header cell ${columnName(col)}${top} does not hold column "${name}", so hiding the row would be the end of what it holds`,
      );
    clears.push({ row: top, col });
  }
  return {
    ref: { ...table.ref, top: top + 1 },
    writes: [],
    clears,
    guarded: clears,
  };
}

/** A checked totals row toggle, before its cells are written. */
export interface PlannedTotalsRow {
  /** The table's range once it has run. */
  readonly ref: CellRange;
  /** Totals cells to write (showing it), from what each column says. */
  readonly writes: readonly { row: number; col: number; value: CellValue }[];
  /** Totals cells to empty (hiding it). */
  readonly clears: readonly { row: number; col: number }[];
  /**
   * Every cell of the row going in or out, written or not: one the table
   * takes in is the table's from then on, so an array formula reaching
   * into it would be left overlapping the table even where this writes
   * nothing there.
   */
  readonly guarded: readonly { row: number; col: number }[];
}

/**
 * Checks showing or hiding a table's totals row. Showing it takes the row
 * below in, which must be empty across the table's columns and free of
 * merges, other tables and the sheet's autofilter — a table Excel would
 * repair otherwise — and fills its cells from what the columns already
 * say. Hiding it empties them and leaves the table a row shorter, with
 * its data row still under its header row; what the columns say is
 * kept, so showing it again brings the totals back.
 */
export function planTotalsRow(
  table: TableModel,
  on: boolean,
  part: WorksheetPart,
  cell: (row: number, col: number) => CellValue | undefined,
): PlannedTotalsRow {
  const { bottom, left, right } = table.ref;
  checkColumnsCover(table, 'totals');
  if (on) {
    if (bottom + 1 > MAX_ROWS)
      throw new WriteError(
        `table "${table.name}" ends on the last row of the sheet, so there is no row for a totals row`,
      );
    const ref = { ...table.ref, bottom: bottom + 1 };
    checkPlacement(part, ref, `table "${table.name}"`, table);
    const writes: { row: number; col: number; value: CellValue }[] = [];
    const guarded: { row: number; col: number }[] = [];
    for (let col = left; col <= right; col++) {
      // A cell holding only a style is empty; its style stays.
      if ((cell(ref.bottom, col)?.kind ?? 'empty') !== 'empty')
        throw new WriteError(
          `table "${table.name}": the totals cell ${columnName(col)}${ref.bottom} is not empty`,
        );
      const value = totalsValue(
        table.totals?.[col - left],
        table.name,
        table.columns[col - left]!,
      );
      if (value) writes.push({ row: ref.bottom, col, value });
      guarded.push({ row: ref.bottom, col });
    }
    return { ref, writes, clears: [], guarded };
  }
  checkDataRowLeft(table, 'totals');
  const clears: { row: number; col: number }[] = [];
  for (let col = left; col <= right; col++) {
    // Only what the part itself says may be emptied: that is all showing
    // the row again would write back. A cell holding anything else says
    // it alone — ExcelJS writes such files, both a value put straight
    // into the row and a `custom` total whose formula it leaves out of
    // the part (4.4.0, measured 2026-12-15) — and emptying it would be
    // the end of it.
    const said = totalsValue(
      table.totals?.[col - left],
      table.name,
      table.columns[col - left]!,
    );
    const held = cell(bottom, col) ?? { kind: 'empty' };
    const same =
      said === undefined
        ? held.kind === 'empty'
        : said.kind === 'formula'
          ? held.kind === 'formula' && held.formula === said.formula
          : held.kind === said.kind &&
            'value' in held &&
            'value' in said &&
            held.value === said.value;
    if (!same)
      throw new WriteError(
        `table "${table.name}": the totals cell ${columnName(col)}${bottom} holds something the table part does not say, so hiding the row would be the end of it; clear it, or give column "${table.columns[col - left]!}" what it totals, first`,
      );
    clears.push({ row: bottom, col });
  }
  return {
    ref: { ...table.ref, bottom: bottom - 1 },
    writes: [],
    clears,
    guarded: clears,
  };
}

/** How Excel draws a table whose part says nothing: banded rows. */
const UNDRAWN: TableStyle = {
  name: undefined,
  showFirstColumn: false,
  showLastColumn: false,
  showRowStripes: true,
  showColumnStripes: false,
};

function flag(name: string, value: unknown, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (typeof value !== 'boolean')
    throw new TypeError(`${name} must be true or false`);
  return value;
}
