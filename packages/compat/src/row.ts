import type { CellStyle } from '@xcelljs/core';
import type { Row as CoreRow } from '@xcelljs/core';
import type { Note } from '@xcelljs/core';

import type { Cell } from './cell';
import type { CompatFont } from './font';
import type { CompatRowModel } from './row-model';
import type {
  CompatAlignment,
  CompatBorders,
  CompatFillLike,
  CompatProtection,
  CompatStyle,
} from './style';
import type { CompatCellValue } from './value';
import type { Worksheet } from './worksheet';

import {
  MAX_COLUMNS,
  XcellError,
  parseAddress,
  parseRange,
} from '@xcelljs/core';

import { LiveStyle, type PartName, markOf, patchOf } from './live-style';
import { definePending } from './pending';
import { modelOfRow, writeRowModel } from './row-model';
import { CORE_PART, fullPatch, numFmtOf, toCoreStyle } from './style';
import { isSharedFormulaValue, toCoreValue } from './value';
import { checkWhole } from './worksheet';

/** The values of one row, by column key as `worksheet.columns` defines them. */
export type RowValues =
  CompatCellValue[] | { [key: string]: CompatCellValue } | null | undefined;

/**
 * A row as the methods that add one take it: {@link RowValues}, said no
 * tighter than ExcelJS says it (`any`). An object of an `interface` has no
 * index signature, so TypeScript turns it down for {@link RowValues}, and
 * that is what a typed `addRow(person)` gives. What is in it is looked at
 * when it is written.
 */
export type RowInput = unknown;

export interface EachCellOptions {
  includeEmpty?: boolean;
}

type EachCell = (cell: Cell, colNumber: number) => void;

/**
 * A row, with the surface ExcelJS code uses. Like {@link Cell} it is a
 * handle: the row's cells and properties live in the workbook.
 */
export class Row {
  /** @internal */
  constructor(
    private readonly sheet: Worksheet,
    readonly number: number,
  ) {}

  /**
   * The sheet the row is in. A streaming write or read holds its rows in
   * a buffer sheet, which carries the name and the id of the sheet the
   * file names; ExcelJS gives the writer's or reader's own sheet there
   * (4.4.0 measured, 2026-12-14, apps/docs/migration.md).
   */
  get worksheet(): Worksheet {
    return this.sheet;
  }

  /**
   * Starts a new printed page below this row. `left` and `right` are the
   * first and last columns it reaches, counted from 1 as ExcelJS counts
   * them; without them the break reaches the whole sheet. Saying the very
   * same break twice is still the one break, where ExcelJS writes it
   * twice.
   *
   * ExcelJS writes `max="16838"` for a break reaching the whole sheet,
   * which is no column of Excel's; this writes the last one, `16383`.
   */
  addPageBreak(left?: number, right?: number): void {
    const sheet = this.sheet;
    sheet.beforeCommit(`a page break on row ${this.number}`);
    // ExcelJS's own arithmetic: anything that is not a column past the
    // first falls back to the whole sheet (4.4.0 `doc/row.js`).
    const from = Math.max(0, (left as number) - 1) || 0;
    const to = Math.max(0, (right as number) - 1) || MAX_COLUMNS - 1;
    const core = sheet.core;
    core.rowPageBreaks = [
      ...core.rowPageBreaks,
      { after: this.number, from, to, manual: true },
    ];
  }

  /**
   * Writes the row out, where the sheet's rows are being streamed
   * (`stream.xlsx.WorkbookWriter`): this row and the ones before it go to
   * the file and are let go of. On a workbook held in memory there is
   * nothing to write yet and nothing happens, as in ExcelJS.
   *
   * ExcelJS gives nothing back here and code written for it does not wait.
   * What comes back is the writing itself, for code that wants to: with
   * `await row.commit()` the next row is built only once the output has
   * taken this one (apps/docs/migration.md).
   */
  commit(): Promise<void> | undefined {
    return this.sheet.streamed?.(this.number);
  }

  /** The core row, which carries the row's own properties and format. */
  private get own(): CoreRow {
    return this.sheet.coreRow(this.number);
  }

  // ===== style =============================================================

  /** The format the row carries, as ExcelJS reads one: only its own. */
  get style(): CompatStyle {
    return this.live.style();
  }

  /**
   * Replaces the format the row carries, and only that: the cells it
   * already holds keep theirs. ExcelJS's `style` is a plain property, so
   * assigning it reaches the cells typed into the row afterwards and no
   * others — only the one-part setters below touch the cells that are
   * there (measured with ExcelJS 4.4.0, 2026-11-26).
   */
  set style(style: CompatStyle | null | undefined) {
    const core = toCoreStyle(style ?? {}, this.sheet.defaultStyle);
    this.sheet.ownRowStyle(this.number, core);
    // ExcelJS weighs each part of the object it was handed by whether it
    // is there at all, so a part given as `null` names nothing.
    this.sheet.nameRowParts(
      this.number,
      Object.entries(style ?? {})
        .filter(([, value]) => value !== null && value !== undefined)
        .map(([part]) => CORE_PART[part as keyof CompatStyle]),
    );
    this.held?.styleAssigned(style);
  }

  /** The format the row carries of its own. */
  private get shown(): CellStyle {
    return this.own.style;
  }

  /** Writes one part of the format, and lets go of the one handed over. */
  private putPart(name: PartName, value: CompatStyle[PartName] | null): void {
    this.sheet.styleRow(
      this.number,
      patchOf(name, value, this.sheet.defaultStyle),
    );
    this.sheet.nameRowPart(
      this.number,
      CORE_PART[name],
      value !== null && value !== undefined,
    );
    this.held?.assigned(name, value);
  }

  /**
   * The format as it is handed over. ExcelJS puts one object on the row
   * and on the cells it is given to, so a change inside it shows on the
   * cells that have it still and not on one given another since; a part
   * assigned to `row.style` reaches the cells made later alone (4.4.0
   * measured, 2027-01-02). A cell given one of its own that says the same
   * cannot be told apart here, and changes too.
   */
  private get live(): LiveStyle {
    return (this.held ??= new LiveStyle({
      shown: () => this.shown,
      fallback: () => this.sheet.defaultStyle,
      moves: () => this.sheet.core.moves,
      name: () => `row ${this.number}`,
      changed: (name, patch, was) =>
        this.sheet.styleRow(
          this.number,
          patch,
          (style) => markOf(name, style) === was,
        ),
      assign: (name, value) => {
        this.sheet.ownRowStyle(
          this.number,
          patchOf(name, value, this.sheet.defaultStyle),
        );
        this.sheet.nameRowPart(
          this.number,
          CORE_PART[name],
          value !== null && value !== undefined,
        );
      },
    }));
  }

  private held: LiveStyle | undefined;

  get numFmt(): string | undefined {
    return numFmtOf(this.shown, this.sheet.defaultStyle);
  }

  set numFmt(numFmt: string | null | undefined) {
    this.putPart('numFmt', numFmt);
  }

  get font(): CompatFont | undefined {
    return this.live.part('font');
  }

  set font(font: CompatFont | null | undefined) {
    this.putPart('font', font);
  }

  get alignment(): CompatAlignment | undefined {
    return this.live.part('alignment');
  }

  set alignment(alignment: CompatAlignment | null | undefined) {
    this.putPart('alignment', alignment);
  }

  get border(): CompatBorders | undefined {
    return this.live.part('border');
  }

  set border(border: CompatBorders | null | undefined) {
    this.putPart('border', border);
  }

  get fill(): CompatFillLike | undefined {
    return this.live.part('fill');
  }

  set fill(fill: CompatFillLike | null | undefined) {
    this.putPart('fill', fill);
  }

  get protection(): CompatProtection | undefined {
    return this.live.part('protection');
  }

  set protection(protection: CompatProtection | null | undefined) {
    this.putPart('protection', protection);
  }

  /** A cell by column number, column letter or column key. */
  getCell(indexOrKey: number | string): Cell {
    return this.sheet.getCell(this.number, indexOrKey);
  }

  /**
   * The cell at this column of the row where the row holds one, and
   * nothing where it does not — the sheet's own `findCell` for one row.
   * A column key names a column here too, as `getCell` lets it.
   */
  findCell(indexOrKey: number | string): Cell | undefined {
    return this.sheet.findCell(this.number, indexOrKey);
  }

  /**
   * The row's values as a sparse array, indexed by column number, so index
   * 0 is always empty — that is the array ExcelJS hands back.
   */
  get values(): CompatCellValue[] {
    const values: CompatCellValue[] = [];
    for (const [col, cell] of this.sheet.rowCells(this.number))
      values[col] = cell.value;
    return values;
  }

  /**
   * Replaces the row. An array whose index 0 is set fills the row from
   * column A; one without it is sparse, so its index is the column number.
   * An object is read by the keys `worksheet.columns` defines. This is not
   * additive: whatever the row held before is cleared, as in ExcelJS.
   */
  set values(values: RowValues) {
    const writing = this.planned(values);
    // What compat cannot write is refused before anything is cleared; what
    // the core refuses (text past its limit, say) shows up while writing,
    // so every cell the write can reach is taken down first and put back.
    // A cell that reads another's formula is checked where it is written:
    // whether it can join that group depends on the cell it names, not on
    // the value alone. The cells are put back below if it cannot.
    for (const [, value] of writing)
      if (!isSharedFormulaValue(value)) toCoreValue(value);
    const reached: [number, number][] = [];
    for (const [col] of this.sheet.rowCells(this.number))
      reached.push([this.number, col]);
    for (const [col, value] of writing) {
      reached.push([this.number, col]);
      // What is written into a covered cell goes to the top-left one.
      const { master } = this.sheet.cellAt(this.number, col);
      reached.push([master.row, master.col]);
      // A cell that reads another's formula grows that cell's group, and
      // that cell is usually in another row: it goes back too where the
      // row is refused.
      if (isSharedFormulaValue(value)) {
        const anchor = this.sheet.getCell(value.sharedFormula);
        reached.push([anchor.row, anchor.col]);
      }
    }
    const before = this.sheet.snapshotCells(reached);
    try {
      this.clear();
      for (const [col, value] of writing) {
        const cell = this.sheet.getCell(this.number, col);
        if (!leaves(cell, value)) cell.value = value;
      }
    } catch (error) {
      this.sheet.restoreCells(before);
      throw error;
    }
  }

  /**
   * @internal Which column each of these values would go in, without
   * writing anything: a splice has to know what it could reach before it
   * writes any of it.
   */
  plan(values: RowValues): [number, CompatCellValue][] {
    return this.planned(values);
  }

  /**
   * @internal The same values as a sparse array by column number, so that
   * another sheet can be asked to write them. A row given by column key
   * reads its keys from this sheet, and the sheet standing in for it has
   * none.
   */
  spread(values: RowValues): CompatCellValue[] {
    const spread: CompatCellValue[] = [];
    for (const [col, value] of this.planned(values)) spread[col] = value;
    return spread;
  }

  private clear(): void {
    const owned = this.sheet.tableColumns(this.number);
    for (const [col, cell] of this.sheet.rowCells(this.number))
      if (!owned.has(col) && !leaves(cell, null)) cell.value = null;
  }

  /** Which column each of the given values goes in. */
  private planned(values: RowValues): [number, CompatCellValue][] {
    if (values === null || values === undefined) return [];
    const planned: [number, CompatCellValue][] = [];
    if (Array.isArray(values)) {
      // `[a, b]` starts at column A; `[, a, b]` carries its own numbers.
      const offset = Object.hasOwn(values, '0') ? 1 : 0;
      values.forEach((value, index) => {
        if (value !== undefined) planned.push([index + offset, value]);
      });
      return planned;
    }
    for (const column of this.sheet.keyedColumns()) {
      const value = values[column.key!];
      if (value !== undefined) planned.push([column.number, value]);
    }
    return planned;
  }

  /** Every cell of the row that holds something, or every cell up to the last. */
  eachCell(options: EachCellOptions | EachCell, callback?: EachCell): void {
    const each = callback ?? (options as EachCell);
    const opts = callback ? (options as EachCellOptions) : undefined;
    if (opts?.includeEmpty) {
      const last = this.cellCount;
      for (let col = 1; col <= last; col++)
        each(this.sheet.getCell(this.number, col), col);
      return;
    }
    for (const [col, cell] of this.sheet.rowCells(this.number)) each(cell, col);
  }

  /**
   * The last column of the row that holds a cell; 0 for an empty row. A
   * cell counts where the sheet stores one at all, so a cell holding only
   * a format of its own is the end of the row, as it is in ExcelJS, whose
   * `_cells` holds the formatted ones too (4.4.0 measured, 2026-12-06).
   */
  get cellCount(): number {
    this.sheet.stillHere(this.number);
    return this.sheet.rowReach(this.number);
  }

  /** How many cells of the row hold a value. */
  get actualCellCount(): number {
    let count = 0;
    for (const _cell of this.sheet.rowCells(this.number)) count++;
    return count;
  }

  get hasValues(): boolean {
    return this.actualCellCount > 0;
  }

  /**
   * The first and last column of the row holding a value, or `null` where
   * none does — the same cells {@link actualCellCount} counts.
   */
  get dimensions(): { min: number; max: number } | null {
    let min = 0;
    let max = 0;
    for (const [col] of this.sheet.rowCells(this.number)) {
      if (min === 0) min = col;
      max = col;
    }
    return min === 0 ? null : { min, max };
  }

  /**
   * Whether the row is folded away under the group above it. ExcelJS reads
   * this off the sheet rather than out of the file: a row counts as
   * collapsed when it is in a group at least as deep as the sheet's
   * `outlineLevelRow`, which is the level the outline buttons are drawn
   * for. The file's own `collapsed` attribute, which Excel writes on the
   * summary row of a folded group, is not what this says.
   */
  /**
   * @internal The sheet this row is on, for the model to empty cells
   * through.
   */
  sheetOfRow(): Worksheet {
    return this.sheet;
  }

  /**
   * @internal Turns down a height, hiding, outline level or format the
   * row could not take, writing nothing — the sheet's own first step
   * for each, so what passes here is taken.
   */
  checkProperties(input: {
    height: number | undefined;
    hidden: boolean;
    outlineLevel: number;
    style: CompatStyle;
  }): void {
    this.sheet.stillHere(this.number);
    this.sheet.coreRow(this.number).check({
      ...(input.height === undefined ? {} : { height: input.height }),
      hidden: input.hidden,
      outlineLevel: input.outlineLevel,
      style: toCoreStyle(input.style, this.sheet.defaultStyle),
    });
  }

  /**
   * @internal Every cell the sheet stores on this row, by column — the
   * ones holding only a format of their own too, which is what
   * ExcelJS's `_cells` holds (4.4.0 measured, 2026-12-07).
   */
  *storedCells(): Generator<[number, Cell]> {
    this.sheet.stillHere(this.number);
    const columns = new Set(this.sheet.core.rowCells(this.number));
    // The cells a merge covers are in ExcelJS's row as well, each one a
    // `MergeValue` naming the cell the merge is written on. The sheet
    // stores nothing for them, so the merges are what says they are
    // there — the sheet is asked for this row's, since walking its whole
    // list once per row is what makes a walk of the rows cost the merges
    // over again.
    for (const col of this.sheet.coveredColumns(this.number)) columns.add(col);
    // The cells are handed out without counting the row as reached:
    // reading a row's model must not move where the next `addRow`
    // lands, as ExcelJS's does not.
    for (const col of [...columns].sort((a, b) => a - b))
      yield [col, this.sheet.cellAt(this.number, col)];
  }

  /**
   * The row as ExcelJS holds it (`row.model`), or `null` for a row with
   * no cells and no height. Unlike {@link Cell.model} this is a fresh
   * object each time, as ExcelJS's is — but the cell models in it are
   * the cells' own handles, so `row.model.cells[0].value = 2` reaches
   * the file just as ExcelJS's does (4.4.0 measured, 2026-12-07).
   */
  get model(): CompatRowModel | null {
    return modelOfRow(this);
  }

  set model(model: CompatRowModel) {
    writeRowModel(this, model);
  }

  get collapsed(): boolean {
    const level = this.outlineLevel;
    return level > 0 && level >= this.sheet.saidOutline('row');
  }

  get height(): number | undefined {
    return this.sheet.coreRow(this.number).height;
  }

  set height(height: number | undefined) {
    this.sheet.coreRow(this.number).height = height;
    this.sheet.layoutWritten(this.number, 0, height === undefined);
  }

  get hidden(): boolean {
    return this.sheet.coreRow(this.number).hidden;
  }

  set hidden(hidden: boolean) {
    this.sheet.coreRow(this.number).hidden = hidden;
    this.sheet.layoutWritten(this.number, 0, !hidden);
  }

  get outlineLevel(): number {
    return this.sheet.coreRow(this.number).outlineLevel;
  }

  set outlineLevel(given: number | undefined) {
    const level = given ?? 0;
    this.sheet.coreRow(this.number).outlineLevel = level;
    this.sheet.layoutWritten(this.number, 0, level === 0);
  }

  /**
   * Takes `count` cells out of the row at `start` and puts the values
   * given in their place, moving the cells after them along. What moves
   * is what a cell holds — its value, its format and its note — and
   * nothing else: a merge, a data validation or a table stays where it
   * is, as it does in ExcelJS. This is not `ws.spliceColumns`, which
   * moves the sheet's own things with the cells.
   */
  splice(start: number, count: number, ...given: unknown[]): void {
    const inserts = given as CompatCellValue[];
    checkWhole('start', start, 1);
    checkWhole('count', count, 0);
    const delta = inserts.length - count;
    const last = this.lastColumn;
    // With as many values as cells taken out, nothing moves: only the
    // cells being replaced are read and written, and what is beside
    // them is none of this splice's business.
    const end =
      delta === 0
        ? start + inserts.length - 1
        : Math.max(last + delta, last, start + inserts.length - 1);
    if (end > MAX_COLUMNS)
      throw new XcellError(
        `a row ends at column ${MAX_COLUMNS}, so column ${end} is no column of it`,
      );
    // A merged block is one cell wearing several: moving what its cells
    // hold would write them all on its own, and the block itself does
    // not move. ExcelJS leaves the merge where it is and lets the values
    // slide through it (measured 4.4.0, 2026-11-29); compat says so
    // instead of making that muddle.
    const merged = this.sheet.mergeOver(this.number, start, end);
    if (merged)
      throw new XcellError(
        `@xcelljs/compat does not splice a row through the merged range ${merged} yet; it would write every cell of the block on the block itself. See https://xcelljs.github.io/xcelljs/migration`,
      );
    const held = new Map<number, Held>();
    if (delta !== 0)
      for (let col = start + count; col <= last; col++)
        held.set(col, this.hold(col));
    const written: [number, Held | undefined][] = [];
    for (let col = start; col <= end; col++) {
      const at = col - start;
      if (at < inserts.length)
        written.push([
          col,
          {
            value: inserts[at] ?? null,
            style: this.blankStyle,
            note: undefined,
          },
        ]);
      else written.push([col, held.get(col - delta)]);
    }
    const before = this.sheet.snapshotCells(
      written.map(([col]) => [this.number, col]),
      true,
    );
    // A note lives beside its cell, in a drawing the whole sheet shares,
    // and writing one draws that again from what compat can say — which
    // is not the box it was given or the hand it was written in. So the
    // notes go last, and only where one really changes: a cell that
    // turns the write down then leaves every note as the file had it.
    const notes = written.filter(
      ([col, what]) =>
        this.sheet.core.cell(this.number, col).note !== what?.note,
    );
    try {
      for (const [col, what] of written) this.put(col, what);
      for (const [col, what] of notes) this.putNote(col, what?.note);
    } catch (error) {
      this.sheet.restoreCells(before);
      throw error;
    }
  }

  /** What a cell of this row holds, to put somewhere else in it. */
  private hold(col: number): Held {
    const cell = this.getCell(col);
    const value = cell.value;
    // An array formula says which cells it fills (`ref`), and moving it
    // along the row does not move that: ExcelJS writes the formula at
    // its new cell with the old `ref` still on it, which says the
    // formula fills cells it is not on (measured 4.4.0, 2026-11-29).
    if (
      value !== null &&
      typeof value === 'object' &&
      (value as { shareType?: string }).shareType === 'array'
    )
      throw new XcellError(
        `@xcelljs/compat does not move the array formula on ${cell.address} yet: it says which cells it fills, and splicing the row does not move that. See https://xcelljs.github.io/xcelljs/migration`,
      );
    return {
      value,
      style: this.sheet.effectiveStyle(this.sheet.core.cell(this.number, col)),
      note: this.sheet.core.cell(this.number, col).note,
    };
  }

  /** Puts that in a cell of this row, or empties it. */
  private put(col: number, what: Held | undefined): void {
    const cell = this.getCell(col);
    cell.value = what ? what.value : null;
    const core = this.sheet.core.cell(this.number, col);
    // Every part of it, so that what the cell had of its own goes: the
    // core merges a style into what is there.
    core.style = fullPatch(what ? what.style : this.blankStyle);
  }

  /** Puts a note on a cell of this row, or takes the one there off. */
  private putNote(col: number, note: Note | undefined): void {
    this.sheet.core.cell(this.number, col).note =
      note === undefined
        ? undefined
        : {
            text: note.runs ?? note.text,
            // A file may name no author; it is left unsaid rather than
            // made up.
            ...(note.author === undefined ? {} : { author: note.author }),
            // Only a sheet whose VML drawing cannot be read leaves this
            // unsaid, and such a sheet refuses every note edit — so a
            // note that moves at all says whether it is shown.
            visible: note.visible!,
            // The box goes with it: a note that moves keeps its shape.
            box: note.box,
          };
  }

  /** The format a cell with none of its own shows. */
  private get blankStyle(): CellStyle {
    return this.sheet.defaultStyle;
  }

  /**
   * The last column this row holds anything in. A note and a link sit
   * beside the cell rather than in it, so a cell holding nothing else is
   * still a cell of the row — leaving it out would write the cell before
   * it over the note and lose it.
   */
  private get lastColumn(): number {
    let last = 0;
    for (const col of this.sheet.core.rowCells(this.number))
      last = Math.max(last, col);
    for (const note of this.sheet.core.notes) {
      const at = parseAddress(note.address);
      if (at?.row === this.number) last = Math.max(last, at.col);
    }
    for (const link of this.sheet.core.hyperlinks) {
      // A link is on a cell or on a range of them, and the core writes
      // the ref either way.
      const at = parseAddress(link.ref);
      const range = at
        ? { top: at.row, bottom: at.row, right: at.col }
        : parseRange(link.ref)!;
      if (range.top <= this.number && this.number <= range.bottom)
        last = Math.max(last, range.right);
    }
    return last;
  }
}

/** What one cell of a row holds, to put in another cell of it. */
interface Held {
  value: CompatCellValue;
  style: CellStyle;
  /**
   * The note as the core holds it: ExcelJS's shape says the text and
   * nothing of who wrote it or whether it is always shown, and a note
   * written again from that would lose both.
   */
  note: Note | undefined;
}

/**
 * Whether writing the value of a row leaves the cell alone: nothing, into a
 * cell a merge covers. That cell passes what it is given on to the top-left
 * one, so the `null` beside a title would empty the title, and the values of
 * one row the block above it. ExcelJS makes the cells of the row anew and the
 * block keeps its value (4.4.0 measured, 2027-01-02).
 */
export function leaves(cell: Cell, value: CompatCellValue): boolean {
  return (value === null || value === undefined) && cell.master !== cell;
}

/** ExcelJS members of a row that compat does not carry yet. */
export const PENDING_ROW = ['destroy', 'getCellEx'] as const;

definePending(Row.prototype, PENDING_ROW);
