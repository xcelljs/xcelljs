import type { Workbook as CoreWorkbook, DefinedName } from '@xcelljs/core';

import {
  MAX_COLUMNS,
  MAX_ROWS,
  XcellError,
  columnIndex,
  columnName,
} from '@xcelljs/core';

import { blocksOf } from './blocks';
import { definePending } from './pending';

/**
 * A workbook's defined names the ExcelJS way (`wb.definedNames`). ExcelJS
 * holds a name as the **set of cells** it covers and works the ranges out
 * again when asked, which is why adding two cells side by side gives one
 * range back. That is kept here, over the names the core holds: the file
 * says `Data!$A$1:$A$2`, and this says what ExcelJS would say about it.
 *
 * The cell-growing rule is ExcelJS's own (`lib/doc/defined-names.js`,
 * MIT): grow a cell as far as it goes downwards, then sideways while
 * every row of the new column is in the set.
 */

/** One cell of a name, as ExcelJS hands it to a `forEach` callback. */
export interface NameCell {
  sheetName: string;
  address: string;
  row: number;
  col: number;
}

/** A name and the ranges it covers, as ExcelJS reads them back. */
export interface DefinedNameRanges {
  name: string;
  ranges: string[];
}

/** One cell, as a cell itself knows where it is: sheet, row and column. */
export interface CellPlace extends Location {
  sheetName: string;
  row: number;
  col: number;
}

/** A cell or a range as `decodeEx` gives it, which `addEx` takes. */
export interface Location {
  sheetName?: string | undefined;
  address?: string | undefined;
  row?: number | undefined;
  col?: number | undefined;
  top?: number | undefined;
  left?: number | undefined;
  bottom?: number | undefined;
  right?: number | undefined;
}

/**
 * How many cells one name may cover here. ExcelJS holds an object per
 * cell and slows to a stop long before this; a name over a whole column
 * is refused rather than left to crawl (apps/docs/migration.md).
 */
export const MAX_NAME_CELLS = 250_000;

/** One cell address, with or without the `$`s, inside the sheet. */
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/;

/** The cell an address names, or nothing where no sheet has one. */
function decodeCell(body: string): { row: number; col: number } | undefined {
  const written = CELL.exec(body);
  if (!written) return undefined;
  const col = columnIndex(written[2]!);
  const row = Number(written[4]);
  if (col === undefined || !Number.isInteger(row)) return undefined;
  // A row the sheet has not got is no cell at all: Excel puts such a
  // file right as it opens it.
  return row >= 1 && row <= MAX_ROWS ? { row, col } : undefined;
}

/**
 * `Sheet!$A$1` or `Sheet!$A$1:$B$2` taken apart, or nothing. The `$`s
 * may be left off, as ExcelJS's own `decodeEx` allows: what comes back
 * is the cell either way, and a name is always written absolute.
 */
export function decodeRange(text: string): Location | undefined {
  const { sheetName, body } = splitSheet(text);
  const colon = body.indexOf(':');
  if (colon === -1) {
    const cell = decodeCell(body);
    if (cell === undefined) return undefined;
    return {
      sheetName,
      address: `${columnName(cell.col)}${cell.row}`,
      row: cell.row,
      col: cell.col,
    };
  }
  const from = decodeCell(body.slice(0, colon));
  const to = decodeCell(body.slice(colon + 1));
  if (from === undefined || to === undefined) return undefined;
  return {
    sheetName,
    top: Math.min(from.row, to.row),
    left: Math.min(from.col, to.col),
    bottom: Math.max(from.row, to.row),
    right: Math.max(from.col, to.col),
  };
}

/** Whether every cell of a range is written absolute (`$A$1`). */
function absolute(range: string): boolean {
  const body = range.slice(range.lastIndexOf('!') + 1);
  return body.split(':').every((cell) => /^\$[A-Za-z]{1,3}\$\d+$/.test(cell));
}

/**
 * The sheet a text names, and what is left of it. A quoted name runs to
 * its closing quote, where `''` is one quote; an unquoted one has no `!`
 * of its own, so the first `!` ends it. `S1!A1:S2!B2` is therefore the
 * sheet `S1` and an address no sheet has, not a sheet called `S1!A1:S2`
 * — which is how ExcelJS reads it too (4.4.0 measured, 2026-12-06).
 */
function splitSheet(text: string): {
  sheetName: string | undefined;
  body: string;
} {
  if (text.startsWith("'")) {
    const quoted = /^'((?:[^']|'')*)'!/.exec(text);
    return quoted
      ? {
          sheetName: quoted[1]!.replace(/''/g, "'"),
          body: text.slice(quoted[0].length),
        }
      : { sheetName: undefined, body: text };
  }
  const bang = text.indexOf('!');
  return bang === -1
    ? { sheetName: undefined, body: text }
    : { sheetName: text.slice(0, bang), body: text.slice(bang + 1) };
}

/** A sheet name as a formula writes it: quoted where it has to be. */
function quoteSheetName(name: string): string {
  const plain =
    /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) &&
    !/^[A-Za-z]{1,3}[0-9]+$/.test(name) &&
    !/^[RrCc]([0-9]+|$)/.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

/** The cells of one name, by `sheet` then row then column. */
type Cells = Map<string, Map<number, Set<number>>>;

function addCell(cells: Cells, sheet: string, row: number, col: number): void {
  const rows = cells.get(sheet) ?? new Map<number, Set<number>>();
  cells.set(sheet, rows);
  const columns = rows.get(row) ?? new Set<number>();
  rows.set(row, columns);
  columns.add(col);
}

function hasCell(
  cells: Cells,
  sheet: string,
  row: number,
  col: number,
): boolean {
  return cells.get(sheet)?.get(row)?.has(col) ?? false;
}

function removeCell(
  cells: Cells,
  sheet: string,
  row: number,
  col: number,
): void {
  cells.get(sheet)?.get(row)?.delete(col);
}

/** How many cells are in a set. */
function countIn(cells: Cells): number {
  let total = 0;
  for (const rows of cells.values())
    for (const columns of rows.values()) total += columns.size;
  return total;
}

/** How many cells a location covers. */
function countOf(location: Location): number {
  if (location.top === undefined) return 1;
  return (
    (location.bottom! - location.top + 1) *
    (location.right! - location.left! + 1)
  );
}

/** The corners of a location, whether it is one cell or a block. */
function cornersOf(location: Location): {
  top: number;
  left: number;
  bottom: number;
  right: number;
} {
  if (location.top === undefined)
    return {
      top: location.row!,
      left: location.col!,
      bottom: location.row!,
      right: location.col!,
    };
  return {
    top: location.top,
    left: location.left!,
    bottom: location.bottom!,
    right: location.right!,
  };
}

/** One name the workbook holds, with the cells its formula covers. */
interface Entry {
  readonly held: DefinedName;
  readonly cells: Cells;
}

/**
 * Says so where a name would end up covering more cells than one may
 * here. What it ends up with is worked out from the cells it has and
 * the ones it shares with the location, never by laying the location
 * out: a name over a million cells is turned down for nothing.
 */
function refuseOverCap(cells: Cells, location: Location): void {
  const covered =
    countIn(cells) + countOf(location) - overlapIn(cells, location);
  if (covered > MAX_NAME_CELLS)
    throw new XcellError(
      `a defined name may cover ${MAX_NAME_CELLS} cells here, and this one would cover ${covered}; see https://xcelljs.github.io/xcelljs/migration`,
    );
}

/** Says so where a location names a row or a column the sheet has not got. */
function refuseOutside(location: Location, name: string): void {
  const { top, left, bottom, right } = cornersOf(location);
  const inside = (row: number, col: number) =>
    Number.isInteger(row) &&
    Number.isInteger(col) &&
    row >= 1 &&
    row <= MAX_ROWS &&
    col >= 1 &&
    col <= MAX_COLUMNS;
  if (!inside(top, left) || !inside(bottom, right))
    throw new XcellError(
      `a defined name takes a cell the sheet has, and ${name} was given row ` +
        `${top}, column ${left} to row ${bottom}, column ${right}`,
    );
}

/**
 * How many cells of a set a location covers already. Counted over the
 * cells there are, never over the ones the location names, so asking
 * about a name over a million cells costs nothing.
 */
function overlapIn(cells: Cells, location: Location): number {
  const rows = cells.get(location.sheetName!);
  if (rows === undefined) return 0;
  const { top, left, bottom, right } = cornersOf(location);
  let total = 0;
  for (const [row, columns] of rows) {
    if (row < top || row > bottom) continue;
    for (const col of columns) if (col >= left && col <= right) total++;
  }
  return total;
}

/** Every cell of a location, as ExcelJS walks one. */
function* cellsOf(location: Location): Generator<[number, number]> {
  if (location.top === undefined) {
    yield [location.row!, location.col!];
    return;
  }
  for (let row = location.top; row <= location.bottom!; row++)
    for (let col = location.left!; col <= location.right!; col++)
      yield [row, col];
}

/**
 * The names of a workbook, as ExcelJS's `wb.definedNames`. Every answer
 * is worked out from the names the core holds, so a name changed through
 * the core (or read from the file) is the one answered with; `add`,
 * `remove` and `model` write back through the core, name by name.
 */
export class DefinedNames {
  constructor(private readonly core: () => CoreWorkbook) {}

  /**
   * @internal Asked before every write, so a workbook being written out
   * can say no. A streaming workbook takes its names from here with its
   * last part, and `commit()` reads them **after** the sheets have gone
   * out: a name given in between would otherwise land in the file after
   * the caller was told the workbook was closed (`src/stream.ts`).
   * Every path that changes a name goes through {@link write}, so one
   * guard covers them all.
   */
  beforeWrite: () => void = () => {};

  /**
   * Every name the core holds that this can say as ranges, with its
   * cells, in the order the file has them — a sheet's own name and the
   * workbook's of that spelling are two names here, as they are in Excel.
   */
  private entries(): Entry[] {
    const entries: Entry[] = [];
    for (const held of this.core().names) {
      const cells = cellsFor(held.formula);
      // A name standing for something that is not a list of ranges —
      // `0.07`, `OFFSET(…)`, a whole column — is not one ExcelJS can
      // say, so it is left out of the answers and left alone in the
      // file (apps/docs/migration.md).
      if (cells !== undefined) entries.push({ held, cells });
    }
    return entries;
  }

  /**
   * Those names by the spelling without case — which is how Excel tells
   * two names apart, and so how this finds one again. ExcelJS holds one
   * name per spelling, so where the file has more (two sheets with a
   * name of their own, say) this answers for the first.
   */
  private read(): Map<string, Entry> {
    const names = new Map<string, Entry>();
    for (const entry of this.entries()) {
      const key = entry.held.name.toLowerCase();
      if (!names.has(key)) names.set(key, entry);
    }
    return names;
  }

  /**
   * The name a change about `location` is about: of that cell's sheet
   * where there is one, else the workbook's, else the first of that
   * spelling. A cell belongs to its own sheet's name before any other.
   */
  private entryFor(name: string, location?: Location): Entry | undefined {
    const key = name.toLowerCase();
    const found = this.entries().filter(
      (entry) => entry.held.name.toLowerCase() === key,
    );
    return (
      found.find((entry) => entry.held.sheet === location?.sheetName) ??
      found.find((entry) => entry.held.sheet === undefined) ??
      found[0]
    );
  }

  /**
   * The names the workbook holds that this cannot say as ranges, by the
   * name without case. Writing one of them would turn a constant or a
   * formula into a list of cells, or take it out altogether, so a name
   * that is one of these is refused instead.
   */
  private unsayable(): Map<string, DefinedName> {
    const names = new Map<string, DefinedName>();
    for (const held of this.core().names)
      if (cellsFor(held.formula) === undefined)
        names.set(held.name.toLowerCase(), held);
    return names;
  }

  /** Says so where a name is one this cannot speak for. */
  private refuseUnsayable(name: string): void {
    const held = this.unsayable().get(name.toLowerCase());
    if (held)
      throw new XcellError(
        `the workbook's "${held.name}" is not a list of ranges (${held.formula}), ` +
          'so it cannot be changed through `definedNames`; use `wb.xcelljs.setName`. ' +
          'See https://xcelljs.github.io/xcelljs/migration',
      );
  }

  /** Writes a name's cells back through the core, or takes the name out. */
  private write(name: string, cells: Cells, held?: DefinedName): void {
    this.beforeWrite();
    const ranges = rangesOf(cells);
    // The name the workbook holds is the one being changed, whatever
    // case the caller spelled it in: the two must be the same name, or
    // reading and writing would be about different ones.
    const written = held?.name ?? name;
    if (ranges.length === 0) {
      this.core().removeName(written, held?.sheet);
      return;
    }
    // The sheet it belongs to and whether it is hidden are the file's,
    // and ExcelJS's shape says neither: both are carried over.
    this.core().setName(written, ranges.join(','), {
      ...(held?.sheet === undefined ? {} : { sheet: held.sheet }),
      ...(held === undefined ? {} : { hidden: held.hidden }),
    });
  }

  /** Adds `locStr` (`Sheet!$A$1` or `Sheet!$A$1:$B$2`) to a name. */
  add(locStr: string, name: string): void {
    const location = decodeRange(locStr);
    if (location === undefined)
      throw new XcellError(
        `a defined name takes a cell or a range, like 'Data'!$A$1: ${locStr}`,
      );
    this.addEx(location, name);
  }

  /** Adds a location taken apart (what ExcelJS's `decodeEx` gives) to a name. */
  addEx(location: Location, name: string): void {
    if (location.sheetName === undefined)
      throw new XcellError(
        `a defined name must say which sheet it is of: ${name}`,
      );
    // A location handed over cell by cell has been through no address,
    // so the sheet's own edges are looked at here: Excel puts a file
    // naming a row or a column it has not got right as it opens it.
    refuseOutside(location, name);
    this.refuseUnsayable(name);
    const entry = this.entryFor(name, location);
    const cells: Cells = entry?.cells ?? new Map();
    // Cells it already covers are not new ones, so what decides is the
    // count it ends up with — worked out before the cells are laid out,
    // since laying out a name over a million of them is what the count
    // is there to prevent.
    refuseOverCap(cells, location);
    for (const [row, col] of cellsOf(location))
      addCell(cells, location.sheetName, row, col);
    this.write(name, cells, entry?.held);
  }

  /** Takes one cell out of a name, as ExcelJS does — a range takes nothing out. */
  remove(locStr: string, name: string): void {
    const location = decodeRange(locStr);
    if (location !== undefined) this.removeEx(location, name);
  }

  removeEx(location: Location, name: string): void {
    this.refuseUnsayable(name);
    const entry = this.entryFor(name, location);
    if (!entry) return;
    this.takeOut(entry, location);
  }

  /**
   * Takes a cell out of one name. A name the cell is not in is left
   * exactly as the file has it: rewriting it would square its ranges up
   * (`Data!$B$2,Data!$A$2` becomes one block) and write `Data!B2` out
   * absolute, which is a change nobody asked for.
   */
  private takeOut(entry: Entry, location: Location): void {
    // ExcelJS deletes the one cell the location names, so a range takes
    // nothing out (4.4.0 measured, 2026-12-01).
    if (location.sheetName === undefined || location.row === undefined) return;
    if (!hasCell(entry.cells, location.sheetName, location.row, location.col!))
      return;
    removeCell(entry.cells, location.sheetName, location.row, location.col!);
    this.write(entry.held.name, entry.cells, entry.held);
  }

  /** Takes a cell out of every name it is in. */
  removeAllNames(location: Location): void {
    for (const entry of this.entries()) this.takeOut(entry, location);
  }

  /**
   * @internal The names one cell is in, said anew: what a cell's
   * `names` setter does (`src/cell.ts`). ExcelJS takes the cell out of
   * every name and adds it to each of these; here a name it is in and
   * stays in is left alone, so the name keeps the sheet it belongs to,
   * its hiding and its place in the file. Every name arriving is looked
   * at first, so one the workbook will not take leaves the cell in the
   * names it was in.
   */
  setNamesOf(location: CellPlace, wanted: readonly string[]): void {
    const inside = this.entries().filter((entry) =>
      hasCell(entry.cells, location.sheetName, location.row, location.col),
    );
    const stays = (key: string) =>
      inside.some((entry) => entry.held.name.toLowerCase() === key);
    /** The names it is to be in, by spelling without case, said once each. */
    const want = new Map<string, string>();
    for (const name of wanted) {
      const key = name.toLowerCase();
      if (!want.has(key)) want.set(key, name);
    }
    for (const [key, name] of want) {
      if (stays(key)) continue;
      refuseOutside(location, name);
      this.refuseUnsayable(name);
      const entry = this.entryFor(name, location);
      this.core().checkName(entry?.held.name ?? name, entry?.held.sheet);
      if (entry) refuseOverCap(entry.cells, location);
    }
    for (const entry of inside)
      if (!want.has(entry.held.name.toLowerCase()))
        this.takeOut(entry, location);
    for (const [key, name] of want) if (!stays(key)) this.addEx(location, name);
  }

  /**
   * Moves every name's cells as a row splice moves a list, which is
   * what ExcelJS's own `spliceRows` does: `numDelete` rows from `start`
   * go, `numInsert` empty ones take their place, and everything below
   * moves by the difference. **Only the names move** — the sheet is not
   * touched. `ws.spliceRows` is the one that moves the sheet, and it
   * carries the names with it through the core.
   *
   * The two do not agree about a row put **inside** a named block:
   * here the name keeps the cells it had, so the block **splits in
   * two** (`S!$B$2:$C$3` becomes `S!$B$2:$C$2,S!$B$4:$C$4`), which is
   * ExcelJS's answer; `ws.spliceRows` grows the block to take the new
   * row in, which is Excel's (4.4.0 measured, 2026-12-07). A name left
   * with no cell at all goes. A name that is not a list of ranges is
   * left alone, as ExcelJS leaves it — its cells were never laid out.
   */
  spliceRows(
    sheetName: string,
    start: number,
    numDelete: number,
    numInsert: number,
  ): void {
    this.splice('row', sheetName, start, numDelete, numInsert);
  }

  /** The same, sideways: `start` is a column number. */
  spliceColumns(
    sheetName: string,
    start: number,
    numDelete: number,
    numInsert: number,
  ): void {
    this.splice('column', sheetName, start, numDelete, numInsert);
  }

  /**
   * Both splices. Every name is worked out before any is written, so a
   * splice turned down leaves the workbook as it was; and a name whose
   * cells do not move is **not written again**, which would square its
   * ranges up and spell them anew.
   */
  private splice(
    what: 'row' | 'column',
    sheetName: string,
    start: number,
    numDelete: number,
    numInsert: number,
  ): void {
    const most = what === 'row' ? MAX_ROWS : MAX_COLUMNS;
    if (typeof sheetName !== 'string')
      throw new XcellError(
        `a splice is of one sheet, named: ${describe(sheetName)}`,
      );
    const from = asCount(start, `the ${what} to splice at`, 1);
    const gone = asCount(numDelete, 'the number to take out', 0);
    const made = asCount(numInsert, 'the number to put in', 0);
    const shift = made - gone;
    // Where an index ends up, or nothing where the splice takes it out.
    const moved = (index: number): number | undefined =>
      index < from ? index : index < from + gone ? undefined : index + shift;
    const planned: { held: DefinedName; cells: Cells }[] = [];
    for (const held of this.core().names) {
      // The sheets a name reads are in its formula, so a name with
      // nothing on this one is passed over **before** it is laid out
      // cell by cell: a splice of one sheet must not cost the cells of
      // every other name in the workbook.
      if (!sheetsOf(held.formula).has(sheetName)) continue;
      const cells = cellsFor(held.formula);
      // A name that is not a list of ranges, or is over the cap, is
      // not one this speaks for (see {@link entries}).
      if (cells === undefined) continue;
      const after: Cells = new Map();
      let changed = false;
      for (const [sheet, rows] of cells) {
        if (sheet !== sheetName) {
          for (const [row, columns] of rows)
            for (const col of columns) addCell(after, sheet, row, col);
          continue;
        }
        for (const [row, columns] of rows)
          for (const col of columns) {
            const index = what === 'row' ? row : col;
            const to = moved(index);
            if (to === undefined) {
              changed = true;
              continue;
            }
            if (to !== index) changed = true;
            if (to > most)
              throw new XcellError(
                `the splice would push ${what} ${index} of "${held.name}" ` +
                  `past the sheet's last ${what} (${most})`,
              );
            if (what === 'row') addCell(after, sheet, to, col);
            else addCell(after, sheet, row, to);
          }
      }
      if (changed) planned.push({ held, cells: after });
    }
    // Every name is looked at before any is written, so one the
    // workbook would not take (a spelling the file has but compat does
    // not, a sheet since gone, a table that took the name) leaves the
    // others as they were.
    this.beforeWrite();
    for (const { held, cells } of planned) {
      this.core().checkName(held.name, held.sheet);
      const ranges = rangesOf(cells);
      // A name left with no cell is taken out, and has no formula to look at.
      if (ranges.length > 0)
        this.core().checkFormula(ranges.join(','), held.name);
    }
    for (const { held, cells } of planned) this.write(held.name, cells, held);
  }

  /** Walks every cell of every name. */
  forEach(callback: (name: string, cell: NameCell) => void): void {
    for (const {
      held: { name },
      cells,
    } of this.read().values())
      for (const [sheetName, rows] of cells)
        for (const row of [...rows.keys()].sort((a, b) => a - b))
          for (const col of [...rows.get(row)!].sort((a, b) => a - b))
            callback(name, {
              sheetName,
              address: `${columnName(col)}${row}`,
              row,
              col,
            });
  }

  /** The names covering a cell. */
  getNames(addressStr: string): string[] {
    const location = decodeRange(addressStr);
    return location === undefined ? [] : this.getNamesEx(location);
  }

  getNamesEx(address: Location): string[] {
    if (address.sheetName === undefined || address.row === undefined) return [];
    const found: string[] = [];
    // Over every name the file has, not one per spelling: a cell of a
    // sheet whose own name shares its spelling with another sheet's is
    // in the one that is its sheet's.
    for (const { held, cells } of this.entries())
      if (
        hasCell(cells, address.sheetName, address.row, address.col!) &&
        !found.includes(held.name)
      )
        found.push(held.name);
    return found;
  }

  /** The ranges a name covers, as ExcelJS works them out again. */
  getRanges(name: string): DefinedNameRanges {
    const entry = this.read().get(name.toLowerCase());
    return { name, ranges: entry ? rangesOf(entry.cells) : [] };
  }

  get model(): DefinedNameRanges[] {
    const model: DefinedNameRanges[] = [];
    // Every name read holds at least one range, or it would not be one
    // this can say at all.
    for (const { held, cells } of this.read().values())
      model.push({ name: held.name, ranges: rangesOf(cells) });
    return model;
  }

  set model(value: readonly DefinedNameRanges[]) {
    // This is the one path that takes names out without going through
    // {@link write} — the names the model leaves out — so it asks here,
    // before the first of them goes.
    this.beforeWrite();
    if (!Array.isArray(value))
      throw new XcellError('a workbook’s defined names must be an array');
    const wanted = new Map<string, { name: string; cells: Cells }>();
    for (const { name, ranges } of value) {
      const key = name.toLowerCase();
      const cells = wanted.get(key)?.cells ?? new Map();
      wanted.set(key, { name, cells });
      let covered = 0;
      for (const range of ranges ?? []) {
        const location = absolute(range) ? decodeRange(range) : undefined;
        // ExcelJS keeps only what reads as `$col$row` here, so a range
        // without the `$`s is dropped (4.4.0 measured, 2026-12-01) —
        // `add` takes either.
        if (!location || location.sheetName === undefined) continue;
        covered += countOf(location);
        if (covered > MAX_NAME_CELLS)
          throw new XcellError(
            `a defined name may cover ${MAX_NAME_CELLS} cells here, and ${name} covers ${covered}; see https://xcelljs.github.io/xcelljs/migration`,
          );
        for (const [row, col] of cellsOf(location))
          addCell(cells, location.sheetName, row, col);
      }
    }
    const held = this.read();
    const unsayable = this.unsayable();
    // The whole list is read before anything is written, as a patch of
    // the workbook's properties is: a name the core turns down leaves
    // every other name as it was. The formula each one would be given
    // is checked too, since that is what the core refuses.
    for (const [key, { name, cells }] of wanted) {
      if (unsayable.has(key)) this.refuseUnsayable(name);
      const entry = held.get(key);
      const ranges = rangesOf(cells);
      // A name with no cells left is one to take out, and nothing is
      // written for it, so there is no formula to look at.
      if (ranges.length === 0) continue;
      this.core().checkName(entry?.held.name ?? name, entry?.held.sheet);
      this.core().checkFormula(ranges.join(','));
    }
    // The names this model leaves out go, as they do in ExcelJS; the
    // ones the file holds that cannot be said as ranges stay where they
    // are, since nothing here speaks for them.
    for (const [key, entry] of held)
      if (!wanted.has(key))
        this.core().removeName(entry.held.name, entry.held.sheet);
    for (const [key, { name, cells }] of wanted)
      this.write(name, cells, held.get(key)?.held);
  }
}

/**
 * A formula's comma-separated parts, leaving the commas inside a quoted
 * sheet name (`'Sales, Q4'!$A$1`) where they are.
 */
export function rangeParts(formula: string): string[] {
  const parts: string[] = [];
  let part = '';
  let quoted = false;
  for (const character of formula) {
    if (character === "'") quoted = !quoted;
    if (character === ',' && !quoted) {
      parts.push(part);
      part = '';
      continue;
    }
    part += character;
  }
  parts.push(part);
  return parts;
}

/**
 * The sheets a formula reads, without laying a single cell out. A part
 * that is not a range names no sheet, so a formula this cannot say
 * answers the empty set and a splice passes it by.
 */
function sheetsOf(formula: string): Set<string> {
  const sheets = new Set<string>();
  for (const part of rangeParts(formula)) {
    const sheet = decodeRange(part.trim())?.sheetName;
    if (sheet !== undefined) sheets.add(sheet);
  }
  return sheets;
}

/** The cells of a formula that is a list of ranges, or nothing. */
function cellsFor(formula: string): Cells | undefined {
  const cells: Cells = new Map();
  let covered = 0;
  for (const part of rangeParts(formula)) {
    const location = decodeRange(part.trim());
    if (!location || location.sheetName === undefined) return undefined;
    covered += countOf(location);
    if (covered > MAX_NAME_CELLS) return undefined;
    for (const [row, col] of cellsOf(location))
      addCell(cells, location.sheetName, row, col);
  }
  return cells;
}

/**
 * The ranges a set of cells makes, ExcelJS's way: take each cell in turn
 * (by sheet, then row, then column), grow it down as far as its column
 * goes, then sideways while every row of the next column is there.
 */
export function rangesOf(cells: Cells): string[] {
  const ranges: string[] = [];
  for (const [sheet, rows] of cells)
    for (const { top, left, bottom, right } of blocksOf(rows))
      ranges.push(
        `${quoteSheetName(sheet)}!${cellRef(top, left)}` +
          (top === bottom && left === right
            ? ''
            : `:${cellRef(bottom, right)}`),
      );
  return ranges;
}

function cellRef(row: number, col: number): string {
  return `$${columnName(col)}$${row}`;
}

/** A whole number a splice takes, at least `least`. */
function asCount(value: unknown, what: string, least: number): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < least)
    throw new XcellError(
      `${what} must be a whole number of at least ${least}: ${describe(value)}`,
    );
  return value;
}

/** A value a splice would not take, said back. */
function describe(value: unknown): string {
  return JSON.stringify(value) ?? 'undefined';
}

/** ExcelJS members of `wb.definedNames` that compat does not carry yet. */
export const PENDING_DEFINED_NAMES = ['getMatrix', 'normaliseMatrix'] as const;

definePending(DefinedNames.prototype, PENDING_DEFINED_NAMES);
