import type { Column } from './column';
import type { CompatStyle } from './style';

import { XcellError } from '@xcelljs/core';

import { alike } from './cell-model';

/**
 * A column as ExcelJS holds it (`column.defn`): what it is called, how
 * wide it is, the format it carries, and the outline it is in. The
 * header and the key live beside the sheet rather than in the file —
 * only the header text, written into the first rows, is in it.
 */
export interface CompatColumnDefn {
  header: string | string[] | undefined;
  key: string | undefined;
  width: number | undefined;
  style: CompatStyle;
  hidden: boolean;
  outlineLevel: number;
}

/** The column's definition, as ExcelJS builds one: a fresh object. */
export function defnOf(column: Column): CompatColumnDefn {
  return {
    header: column.header,
    key: column.key,
    width: column.width,
    style: column.style,
    hidden: column.hidden,
    outlineLevel: column.outlineLevel,
  };
}

/**
 * Makes `given` the column's whole definition, as assigning ExcelJS's
 * does — and `null` or `undefined` takes the definition away, leaving
 * the header text that was written into the cells where it is (4.4.0
 * measured, 2026-12-07).
 *
 * One thing is not ExcelJS's: **a definition the sheet turns down
 * leaves the column exactly as it was.** The column is taken whole
 * first, header cells and all, and put back if any part of it is
 * refused; ExcelJS stops where it fails.
 */
export function writeColumnDefn(column: Column, given: unknown): void {
  if (given !== undefined && given !== null && typeof given !== 'object')
    throw new XcellError(
      `a column’s definition is an object, not ${JSON.stringify(given)}`,
    );
  const defn = (given ?? undefined) as Partial<CompatColumnDefn> | undefined;
  const sheet = column.sheetOfColumn();
  // The header is written into the first rows, so those cells and the
  // ones the header it replaces wrote are what a refusal has to undo.
  const reach = Math.max(rowsOf(column.header), rowsOf(defn?.header));
  const places: [number, number][] = [];
  for (let row = 1; row <= reach; row++) places.push([row, column.number]);
  // A header cell inside a merge is written through to the merge's own
  // cell, so that cell has to be taken too — the covered record alone
  // would put nothing back.
  const cells = [
    ...sheet.snapshotCells(places, true),
    ...sheet.snapshotCells(places),
  ];
  const kept = sheet.columnSnapshot(column.number);
  // Whether the column was hidden before any of this was written: a
  // width of `0` the definition itself asks for would otherwise answer
  // for it, and a definition that asked to hide the column would be
  // read as asking for nothing.
  const wasHidden = column.hidden;
  const rows = sheet.rowSnapshotOf(places.map(([row]) => row));
  try {
    if (defn === undefined) {
      // ExcelJS deletes the header, the key and the width, empties the
      // format and flattens the outline — and says nothing about
      // hiding, which stays as it was.
      column.header = undefined;
      column.key = undefined;
      column.width = undefined;
      column.style = {};
      column.outlineLevel = 0;
    } else {
      // Only what the definition says differently is written: the core
      // marks a property as the column's own when it is set, so writing
      // the same thing again can change the file (a width of `0` read
      // back says the column is hidden, and writing that back would add
      // `hidden="1"` beside it).
      if (column.key !== defn.key) column.key = defn.key;
      // A definition that says no width leaves the column with none.
      // ExcelJS puts the default width (9) on it instead. For a column
      // carrying nothing else that costs nothing — ExcelJS writes no
      // `<col>` at all and reads the column back as having no width —
      // but a column with a format or a group gets `width="9"
      // customWidth="1"` and reads back as 9, where compat writes the
      // sheet's own default width and no `customWidth` and reads back
      // as having none (4.4.0 measured, 2026-12-07). Saying nothing is
      // the truer answer: 9 is no width the user asked for, and this
      // way a definition put straight back changes nothing.
      if (column.width !== defn.width) column.width = defn.width;
      const outlineLevel = defn.outlineLevel ?? 0;
      if (column.outlineLevel !== outlineLevel)
        column.outlineLevel = outlineLevel;
      const style = defn.style ?? {};
      if (!alike(column.style, style)) column.style = style;
      // After the format: the header writes cells, and a cell written
      // before the column carries its format would not show it. A
      // header that says what the column's header already says writes
      // nothing — ExcelJS writes its text into the cells again, so a
      // definition put straight back throws away whatever was typed
      // over the header since (4.4.0 measured, 2026-12-07).
      if (!sameHeader(column.header, defn.header)) column.header = defn.header;
      // ExcelJS's setter is `_hidden = !!value.hidden`, so anything
      // true-like hides the column. A width of `0` hides a column on
      // its own, and the core says so by reading `hidden` off the
      // width — so unhiding such a column is what takes the width
      // away. A definition asking to hide the column writes the flag,
      // even where its own width of `0` already hides it, so that
      // taking the width away later leaves the column hidden, as
      // ExcelJS's `_hidden` does (4.4.0 measured, 2026-12-08). The
      // one time it writes nothing is a column that was hidden before
      // the definition and is hidden by the written width still: that
      // is a definition read back and put straight back, which must
      // change nothing — and a column hidden by a width of `0` alone
      // says exactly what an explicit `{width: 0, hidden: true}` says,
      // so the two cannot be told apart.
      const hidden = Boolean(defn.hidden);
      if (hidden) {
        if (!wasHidden || !column.hidden) column.hidden = true;
      } else if (column.hidden && column.width !== 0) column.hidden = false;
    }
  } catch (error) {
    sheet.restoreCells(cells);
    sheet.restoreColumnSnapshot(column.number, kept);
    sheet.restoreRowSnapshot(rows);
    throw error;
  }
}

/** Whether two headers say the same thing. */
function sameHeader(
  held: string | string[] | undefined,
  given: string | string[] | undefined,
): boolean {
  if (Array.isArray(held) && Array.isArray(given))
    return (
      held.length === given.length &&
      held.every((text, index) => text === given[index])
    );
  return held === given;
}

/** How many rows a header writes into. */
function rowsOf(header: string | string[] | undefined): number {
  if (header === undefined) return 0;
  return Array.isArray(header) ? header.length : 1;
}
