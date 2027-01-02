import type { Hyperlink, OwnHyperlink } from '../codec/hyperlinks';
import type { StylesPart } from '../codec/styles';
import type { CellRecord } from '../codec/worksheet';
import type { WorksheetPart } from '../codec/worksheet';
import type { CellStyle } from '../model/style';
import type { CellValue } from '../model/value';
import type { CellInput, StyleInput } from './input';
import type { Note, NoteInput } from './note';
import type { DataValidationEntry } from './validation';

import { formatAddress, formatRange } from '../model/address';
import { fromJsDate } from '../model/date';
import { toDisplayFormula, toStoredFormula } from '../model/formula';
import { EMPTY, frozenValue, valueToText } from '../model/value';
import { XcellError } from '../util/errors';
import { applyStyle, toCellValue, toHyperlink } from './input';
import { fromNote, toNote } from './note';
import { changeStyle } from './style-change';
import { fromRule } from './validation';

/**
 * A handle to one cell. It holds no data of its own: every read and write goes
 * to the sheet, so two handles to the same cell always agree.
 */
export class Cell {
  /** @internal */
  constructor(
    private readonly styles: StylesPart,
    private readonly part: WorksheetPart,
    /** 1-based row number. */
    readonly row: number,
    /** 1-based column number. */
    readonly col: number,
  ) {}

  /** `A1`-style address. */
  get address(): string {
    return formatAddress({ row: this.row, col: this.col });
  }

  get value(): CellValue {
    return frozenValue(this.part.cell(this.row, this.col)?.value ?? EMPTY);
  }

  /**
   * The cell's hyperlink, from a link on this cell or on a range holding it.
   * Set a URL string, a {@link Hyperlink} (`{ location: "'Sheet 2'!A1" }` for
   * a place in the workbook), or `undefined` to remove it. A link over a
   * range can only be changed as a whole. The cell's value is what Excel
   * displays; the link does not change it.
   */
  get hyperlink(): Hyperlink | undefined {
    return this.part.hyperlinks.get(this.row, this.col);
  }

  set hyperlink(link: string | Hyperlink | undefined) {
    this.part.hyperlinks.set(this.row, this.col, toHyperlink(link));
  }

  /**
   * Whether the link {@link hyperlink} reads is on this cell itself rather
   * than on a range holding it. A range's link is not the cell's to remove.
   */
  get hasOwnHyperlink(): boolean {
    return this.part.hyperlinks.owns(this.row, this.col);
  }

  /**
   * The cell's note (the yellow box Excel shows on hover). Set text, a
   * {@link NoteInput} (rich text, author, always shown), or `undefined` to
   * remove it. The note is independent of the value: clearing the cell
   * keeps it, as Excel's "Clear Contents" does.
   */
  get note(): Note | undefined {
    const note = this.part.notes.get(this.row, this.col);
    return note && fromNote(note);
  }

  /**
   * @internal Turns down a note this cell cannot be given, writing
   * nothing. What the setter does first (removing one is never turned
   * down), so asking here says exactly what writing would say.
   */
  checkNote(input: string | NoteInput | undefined): void {
    if (input !== undefined)
      this.part.checkNote(this.row, this.col, toNote(input));
  }

  set note(input: string | NoteInput | undefined) {
    if (input === undefined) this.part.notes.remove(this.row, this.col);
    else this.part.setNote(this.row, this.col, toNote(input));
  }

  /** The data validation rule applying to this cell, if any. */
  get dataValidation(): Omit<DataValidationEntry, 'ranges'> | undefined {
    const rule = this.part.validations.at(this.row, this.col);
    return rule && fromRule(rule);
  }

  /** The merged range holding this cell (`'A1:C2'`), if any. */
  get merge(): string | undefined {
    const range = this.part.merges.at(this.row, this.col);
    return range && formatRange(range);
  }

  /**
   * Sets the value. A new cell takes the style it was already displaying: its
   * row's style, else its column's, as Excel does when you type into it.
   */
  set value(input: CellInput) {
    const value = toCellValue(input);
    const record = this.part.cell(this.row, this.col);
    // A cell joins a shared formula group through `ws.shareFormula`, which
    // keeps the group's anchor and its `ref` in step. Writing an `si` here
    // would leave a member Excel reads as `#N/A`, or a second anchor with
    // the same number; putting back what the cell already says is allowed,
    // so reading a value and writing it again changes nothing.
    const held = record?.value;
    if (
      value.kind === 'formula' &&
      value.shared !== undefined &&
      !(
        held?.kind === 'formula' &&
        held.shared?.index === value.shared.index &&
        held.shared.ref === value.shared.ref
      )
    )
      throw new XcellError(
        'a cell joins a shared formula with ws.shareFormula(), not by being given a group of its own',
      );
    if (value.kind === 'empty') {
      if (!record) return; // nothing to clear; never create an empty <c>
      if (record.style === 0) this.part.deleteCell(this.row, this.col);
      else this.part.setCell(this.row, this.col, value, record.style);
      return;
    }
    this.part.setCell(this.row, this.col, value, this.styleIndex());
  }

  /** The value as plain text, as stored (not formatted with the number format). */
  get text(): string {
    return valueToText(this.value);
  }

  /**
   * The formula as Excel shows it, without its leading `=` (`XLOOKUP(…)`,
   * `LET(x, …)`, `A1#`, `@A:A`), or `undefined` when the cell has none. The
   * value holds it as stored (`_xlfn.XLOOKUP(…)`, …).
   */
  get formula(): string | undefined {
    const stored = this.storedFormula;
    return stored === undefined ? undefined : toDisplayFormula(stored);
  }

  /**
   * @internal Writes the value as a file holds it, the shared formula
   * group it names and all, without asking whether this sheet has that
   * group: for code mirroring a file it has read, such as a streaming
   * reader's buffer. A group a workbook is going to write is made with
   * {@link Worksheet.shareFormula}, which keeps its anchor in step. Nor is
   * it asked whether the cell is a table's to write, as a file holds what
   * the table says: the caller leaves the formula of a total as it is.
   */
  putAsRead(value: CellValue): void {
    this.part.setCell(this.row, this.col, value, this.styleIndex(), true);
  }

  /**
   * @internal Takes the cell out as a streaming writer's buffer does with
   * a row it has written: what the cell held is already in the file, so
   * the group a shared formula's anchor heads is left alone rather than
   * holding the row back.
   */
  forgetAsWritten(): void {
    this.part.dropCellAsWritten(this.row, this.col);
  }

  /**
   * {@link formula} as the file stores it (`_xlfn.XLOOKUP(…)`, `_xlpm.`
   * names and all), which is the form {@link value} holds — except that a
   * cell sharing another's formula says here what that formula reads
   * where this cell is, since that is the formula it has.
   */
  get storedFormula(): string | undefined {
    return this.part.formulaAt(this.row, this.col);
  }

  /**
   * Sets a formula (with or without a leading `=`), written as Excel stores
   * it. One using a spilling function (FILTER, SORT, XLOOKUP, …) is a
   * dynamic array formula. Excel computes the result when it opens the file.
   */
  set formula(formula: string) {
    const text = formula.replace(/^=/, '');
    // The formula the cell has, shown and set again: left as it is (its
    // result, array range and dynamic flag included).
    const value = this.value;
    if (
      value.kind === 'formula' &&
      (text === toDisplayFormula(value.formula) ||
        toStoredFormula(text).formula === value.formula)
    )
      return;
    this.value = { kind: 'formula', formula: text };
  }

  /**
   * Stores a JS `Date` as a calendar date and time, read in the given time zone.
   * A `Date` is an instant; a cell holds a wall-clock time, so the zone must be explicit.
   */
  setDate(date: Date, timeZone: 'utc' | 'local'): void {
    this.value = { kind: 'date', value: fromJsDate(date, timeZone) };
  }

  /**
   * The cell's complete style. Frozen: assign to `style` to change it. A cell
   * with no style of its own shows its row's or column's style.
   */
  get style(): CellStyle {
    return this.styles.resolve(this.styleIndex());
  }

  /**
   * Changes this cell's style only. Other cells that shared the old style are
   * unaffected (copy-on-write).
   */
  /**
   * @internal Turns down a style this cell cannot be given, changing
   * nothing. What the setter does first, so asking here says exactly
   * what writing would say.
   */
  checkStyle(input: StyleInput): void {
    applyStyle(this.styles.resolve(this.styleIndex()), input);
  }

  set style(input: StyleInput) {
    const styles = this.styles;
    const record = this.part.cell(this.row, this.col);
    const current = this.styleIndex();
    const next = changeStyle(styles, current, input);
    if (next === current) return;
    this.part.setCell(this.row, this.col, record?.value ?? EMPTY, next);
  }

  /**
   * Whether the cell carries a format of its own (`c@s` in the file), rather
   * than showing the one its row or its column sets. A cell with a format of
   * its own keeps it when the row's or the column's changes.
   */
  get hasOwnStyle(): boolean {
    return this.part.cell(this.row, this.col)?.style !== undefined;
  }

  /**
   * @internal Whether the cell carries a format of its own that is not the
   * workbook's plain one (`s="0"`). LibreOffice writes that one on the empty
   * cells of a row, where it says nothing.
   */
  get formatted(): boolean {
    return (this.part.cell(this.row, this.col)?.style ?? 0) !== 0;
  }

  private styleIndex(): number {
    return (
      this.part.cell(this.row, this.col)?.style ??
      this.part.inheritedStyle(this.row, this.col)
    );
  }

  /** Removes the value and the style. */
  clear(): void {
    this.part.deleteCell(this.row, this.col);
  }

  /**
   * Everything the sheet holds for this cell, to put back with
   * {@link restore}: not only the value and the style but the markup
   * xcelljs does not model, such as the comments written inside `<f>`.
   * Reading a cell and writing it again does not carry those.
   */
  snapshot(): CellState {
    return {
      part: this.part,
      row: this.row,
      col: this.col,
      state: this.part.cellState(this.row, this.col),
      // A link does not live in the cell but in the sheet's own table,
      // and it is taken with the cell: a write that removed one and was
      // undone would otherwise leave a link written again from nothing —
      // new markup, a new relationship id — where the file had its own.
      link: this.part.hyperlinks.snapshotOwn(this.row, this.col),
    };
  }

  /**
   * Puts back exactly what {@link Cell.snapshot} took, a cell that was not
   * stored at all included. Nothing is checked, so this is for undoing a
   * write the sheet has already allowed — not for making one.
   */
  restore(snapshot: CellState): void {
    if (
      snapshot.part !== this.part ||
      snapshot.row !== this.row ||
      snapshot.col !== this.col
    )
      throw new XcellError(
        `a cell can only be put back where it was taken from, not on ${this.address}`,
      );
    this.part.putCellState(this.row, this.col, snapshot.state);
    this.part.hyperlinks.restoreOwn(this.row, this.col, snapshot.link);
  }
}

/** What a cell held, as {@link Cell.snapshot} took it. */
export interface CellState {
  /** @internal */
  readonly part: WorksheetPart;
  /** @internal */
  readonly row: number;
  /** @internal */
  readonly col: number;
  /** @internal */
  readonly state: CellRecord | undefined;
  /** @internal The link the cell carried itself, if any. */
  readonly link: OwnHyperlink;
}
