import type { CompatCellModel, PendingNotes } from './cell-model';
import type { Row } from './row';
import type { CompatStyle } from './style';

import { MAX_COLUMNS, XcellError, parseAddress } from '@xcelljs/core';

import { alike, writeCellModel, writePendingNotes } from './cell-model';
import { ValueType } from './value-type';

/**
 * A row as ExcelJS holds it (`row.model`): its cells' models, how far
 * they reach, and what the row itself says about its height, its format
 * and the outline it is in.
 */
export interface CompatRowModel {
  cells: CompatCellModel[];
  number: number;
  /** The first and last column the row stores a cell at; 0 for neither. */
  min: number;
  max: number;
  height: number | undefined;
  style: CompatStyle;
  hidden: boolean;
  outlineLevel: number;
  collapsed: boolean;
}

/** A row's model as ExcelJS reads one, or `null` where it has none. */
export function modelOfRow(row: Row): CompatRowModel | null {
  const cells = [...row.storedCells()];
  if (row.height === undefined && cells.length === 0) return null;
  return {
    cells: cells.map(([, cell]) => cell.model),
    number: row.number,
    min: cells[0]?.[0] ?? 0,
    max: cells[cells.length - 1]?.[0] ?? 0,
    height: row.height,
    style: row.style,
    hidden: row.hidden,
    outlineLevel: row.outlineLevel,
    collapsed: row.collapsed,
  };
}

/**
 * Makes `given` the row's whole model, as assigning ExcelJS's does: the
 * cells it names, and the height, format, hiding and outline level it
 * names — each left out going back to what a row with none has.
 *
 * Two things are not ExcelJS's. ① **A cell a merge covers stays in it.**
 * ExcelJS builds the row's cells afresh and skips the covered ones, so
 * `row.model = row.model` leaves them out of the row and the merge out
 * of the file altogether (4.4.0 measured, 2026-12-07) — a model put
 * straight back must not throw a merge away. ② **A row the sheet turns
 * down is left exactly as it was.** The cells go in one after another,
 * each seeing what the ones before it wrote, and the row is put back
 * whole if any of them is refused; ExcelJS stops where it fails and
 * leaves the rest written.
 */
export function writeRowModel(row: Row, given: unknown): void {
  if (typeof given !== 'object' || given === null)
    throw new XcellError(
      `a row’s model is an object, not ${JSON.stringify(given)}`,
    );
  const model = given as Partial<CompatRowModel>;
  if (model.number !== row.number)
    throw new XcellError(
      `this model is row ${JSON.stringify(model.number)}’s, not row ${row.number}’s`,
    );
  const writing = columns(row, model.cells ?? []);
  // What the row itself says, each part going back to what a row with
  // none has where the model is silent. A height of 0 is a height: Excel
  // writes `ht="0"` for a row squashed flat, and a model put straight
  // back must leave it there (ExcelJS deletes it, since its setter asks
  // whether the height is truthy — 4.4.0 measured, 2026-12-07).
  const height = model.height ?? undefined;
  const hidden = model.hidden === true;
  const outlineLevel = model.outlineLevel ?? 0;
  const style = model.style ?? {};
  // Asked before a word is written, so the row's own four never fail
  // after the cells have gone in.
  row.checkProperties({ height, hidden, outlineLevel, style });
  // Every cell the model does not name is emptied, as ExcelJS empties
  // the ones it leaves out of the row. The covered cells of a merge are
  // not the row's to empty, so they are kept whether the model names
  // them or not.
  const keep = new Set(writing.map(([col]) => col));
  const held: [number, number][] = [];
  for (const [col, cell] of row.storedCells()) {
    held.push([row.number, col]);
    if (cell.master !== cell) keep.add(col);
  }
  for (const [col] of writing) held.push([row.number, col]);
  const sheet = row.sheetOfRow();
  // A cell can be refused by what the cell before it wrote — a new array
  // formula is the plain case — so the cells are written one after
  // another over a copy of the row, which goes back whole if one of
  // them says no.
  const cells = sheet.snapshotCells(held, true);
  const state = sheet.rowSnapshot(row.number);
  // Notes wait until every cell is in: a note does not live in the cell,
  // so putting the cells back would not put a note back — and saying the
  // old one again would drop the markup the file holds around it. They
  // have been asked about already, so nothing turns them down now.
  const notes: PendingNotes = new Map();
  try {
    sheet.clearRowCells(row.number, keep);
    for (const [col, cell] of writing)
      writeCellModel(row.getCell(col), cell, notes);
  } catch (error) {
    sheet.restoreCells(cells);
    sheet.restoreRowSnapshot(state);
    throw error;
  }
  writePendingNotes(notes);
  // Only what the model really changes: writing a row's format again
  // marks the row as carrying one of its own, which a model put
  // straight back never asked for.
  if (row.height !== height) row.height = height;
  if (row.hidden !== hidden) row.hidden = hidden;
  if (row.outlineLevel !== outlineLevel) row.outlineLevel = outlineLevel;
  if (!alike(row.style, style)) row.style = style;
}

/**
 * Which column each cell of a model is for, in the order they are
 * written. A cell a merge covers is the merge's, not the model's:
 * ExcelJS skips these on the way in without letting them move the
 * address along, and so does this.
 */
function columns(
  row: Row,
  cells: readonly CompatCellModel[],
): [number, CompatCellModel][] {
  const writing: [number, CompatCellModel][] = [];
  let previous: number | undefined;
  for (const model of cells) {
    if (model?.type === ValueType.Merge) continue;
    const col = columnOf(row, model, previous);
    previous = col;
    writing.push([col, model]);
  }
  return writing;
}

/**
 * Which column a cell of the model is for. A model with no address
 * follows the one before it, as a `<c>` with no `r` does in the file
 * and as ExcelJS reads one (4.4.0 measured, 2026-12-07); the first of
 * them has nothing to follow, which ExcelJS only says by failing to
 * read a column off `undefined`.
 */
function columnOf(
  row: Row,
  model: Partial<CompatCellModel> | undefined,
  previous: number | undefined,
): number {
  const address = model?.address;
  if (address === undefined) {
    if (previous === undefined)
      throw new XcellError(
        'the first cell of a row’s model needs an address: there is no cell before it to follow',
      );
    if (previous >= MAX_COLUMNS)
      throw new XcellError(
        `a cell following ${row.getCell(previous).address} would be past the last column`,
      );
    return previous + 1;
  }
  const at = parseAddress(address);
  if (at === undefined || at.row !== row.number)
    throw new XcellError(
      `${JSON.stringify(address)} is no cell of row ${row.number}`,
    );
  return at.col;
}
