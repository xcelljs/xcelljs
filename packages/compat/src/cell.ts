import type { Cell as CoreCell } from '@xcelljs/core';
import type { ExcelDate } from '@xcelljs/core';
import type { StyleInput } from '@xcelljs/core';

import type { CompatFont } from './font';
import type { CompatNote, CompatNoteObject, CompatNoteRead } from './note';
import type {
  CompatAlignment,
  CompatBorders,
  CompatFillLike,
  CompatProtection,
  CompatStyle,
} from './style';
import type { CompatDataValidation } from './validation';
import type {
  CompatCellValue,
  CompatFormulaValue,
  CompatRichTextValue,
  CompatSharedFormulaValue,
} from './value';
import type { FormulaTypeValue, ValueTypeValue } from './value-type';
import type { Workbook } from './workbook';
import type { Worksheet } from './worksheet';

import { XcellError, columnName, parseRange } from '@xcelljs/core';

import { type CompatCellModel, modelOf, writeCellModel } from './cell-model';
import { Place, type Writable } from './live';
import { LiveStyle, type PartName, patchOf } from './live-style';
import { fromCoreNote, toCoreNote } from './note';
import { definePending } from './pending';
import { fullPatch, numFmtOf, toCoreStyle } from './style';
import {
  fromCoreValidation,
  sameValidation,
  toCoreValidation,
} from './validation';
import {
  fromCoreValue,
  isHyperlinkValue,
  isSharedFormulaValue,
  isSharedMasterValue,
  toCoreValue,
} from './value';
import { FormulaType, ValueType } from './value-type';

export { FormulaType, ValueType } from './value-type';
export type { FormulaTypeValue, ValueTypeValue } from './value-type';

/** The characters ExcelJS's `html` replaces, in the order it replaces them. */
const ESCAPED: readonly (readonly [RegExp, string])[] = [
  [/&/g, '&amp;'],
  [/</g, '&lt;'],
  [/>/g, '&gt;'],
  [/"/g, '&quot;'],
  [/'/g, '&apos;'],
];

/**
 * An in-workbook target, which ExcelJS writes as `location` rather than a
 * relationship: `Sheet2!D3` (ExcelJS `hyperlink-xform.js`).
 */
const INTERNAL = /^[^!]+![a-zA-Z]+\d+$/;

/**
 * A cell, with the surface ExcelJS code uses. It holds nothing of its own:
 * every read and write goes to the core cell, so two handles on one cell
 * always agree.
 */
export class Cell {
  /** @internal */
  constructor(
    private readonly core: CoreCell,
    private readonly sheet: Worksheet,
  ) {}

  get address(): string {
    return this.core.address;
  }

  get row(): number {
    return this.core.row;
  }

  get col(): number {
    return this.core.col;
  }

  /**
   * The names the cell is in (`wb.definedNames` says the same thing of
   * it). Assigning says the whole list: the cell is taken out of the
   * names it was in and put into these — a name that covers other cells
   * keeps them.
   */
  get names(): string[] {
    return this.sheet.definedNames.getNamesEx(this.where);
  }

  set names(value: readonly string[]) {
    // ExcelJS walks the value, so anything but a list is a `TypeError`
    // there; here it is said in words.
    if (!Array.isArray(value))
      throw new XcellError(`a cell’s names must be an array: ${String(value)}`);
    this.sheet.definedNames.setNamesOf(this.where, value);
  }

  /**
   * The first name the cell is in, or `undefined` for none. Assigning is
   * assigning that one name to {@link names}; `undefined` and `''` take
   * them all off (ExcelJS writes a name called `undefined`,
   * apps/docs/migration.md).
   */
  get name(): string | undefined {
    return this.names[0];
  }

  set name(value: string | undefined) {
    this.names = value === undefined || value === '' ? [] : [value];
  }

  /** Puts the cell into one more name, leaving the rest as they are. */
  addName(name: string): void {
    this.sheet.definedNames.addEx(this.where, name);
  }

  /** Takes the cell out of one name. */
  removeName(name: string): void {
    this.sheet.definedNames.removeEx(this.where, name);
  }

  /** Takes the cell out of every name it is in. */
  removeAllNames(): void {
    this.sheet.definedNames.removeAllNames(this.where);
  }

  /**
   * The sheet the cell is in. A streaming write or read holds its rows
   * in a buffer sheet, which carries the name and the id of the sheet
   * the file names; ExcelJS gives the writer's or reader's own sheet
   * there (4.4.0 measured, 2026-12-14, apps/docs/migration.md).
   */
  get worksheet(): Worksheet {
    return this.sheet;
  }

  /** The workbook the cell is in, as {@link Worksheet.workbook}. */
  get workbook(): Workbook {
    return this.sheet.workbook;
  }

  /** The address with both parts pinned, `$B$2`. */
  get $col$row(): string {
    return `$${columnName(this.col)}$${this.row}`;
  }

  /** Where the cell is, sheet name and all (ExcelJS's `fullAddress`). */
  get fullAddress(): CellFullAddress {
    return this.where;
  }

  /**
   * The cell as one field of a CSV line: text is wrapped in quotes with
   * the quotes in it doubled, a number goes as it is, a boolean as 1 or
   * 0 (and as a number, which is what ExcelJS gives), a date as ISO
   * text written from what the cell holds, a link as its address, an
   * error as its text, and a cell with nothing in it — one a merge
   * covers included — as empty text.
   *
   * A formula goes as its cached result, and as empty text where the
   * file holds no result for it. That result and a link's address are
   * wrapped in quotes only where they hold a `,`, a `"` or a line
   * break, which would otherwise make one value two fields of the line;
   * ExcelJS hands both back as they are.
   *
   * Two places where ExcelJS gives something else (4.4.0 measured,
   * 2026-12-14): a formula whose result is `0` comes back as empty text
   * there, since it writes `${result || ''}`, and rich text throws
   * (`Cannot read properties of undefined`). Here a zero is a zero, and
   * rich text goes as the text it shows.
   */
  toCsvString(): string | number {
    if (this.master !== this) return '';
    // A cell that carries a link goes as its address whatever it holds,
    // which is what `type` says of it and what ExcelJS gives (a number
    // with a link measured 2026-12-14).
    const link = this.linkTarget;
    if (link !== undefined) return field(link);
    const value = this.core.value;
    switch (value.kind) {
      case 'empty':
        return '';
      case 'number':
        return String(value.value);
      case 'boolean':
        return value.value ? 1 : 0;
      case 'date':
        // Written from what the cell holds, not through a JS `Date`:
        // Excel's 1900-02-29 is no day of the calendar a `Date` keeps,
        // and going through one would call it 1900-03-01.
        return isoOf(value.value);
      case 'error':
        return field(value.code);
      case 'formula':
        // The cached result as it reads, in quotes only where the text
        // would otherwise break the line in two.
        return value.result === undefined ? '' : field(this.core.text);
      default:
        return quoted(this.text);
    }
  }

  /** The cell as the defined names speak of one (ExcelJS's `fullAddress`). */
  private get where(): CellFullAddress {
    return {
      sheetName: this.sheet.name,
      address: this.core.address,
      row: this.row,
      col: this.col,
    };
  }

  /**
   * The cell's value. A cell that carries a link reads back as ExcelJS
   * writes one, `{text, hyperlink}`, because ExcelJS keeps the link in the
   * value while the core keeps it beside the cell. Assigning any other value
   * therefore takes the link off.
   */
  get value(): CompatCellValue {
    const link = this.master.core.hyperlink;
    const target = this.linkTarget;
    if (target === undefined) {
      const value = this.master.plainValue;
      if (!isRichText(value)) return value;
      const { master } = this;
      return (master.rich ??= new Place<CompatRichTextValue>({
        mark: () => this.marked(master.plainValue),
        write: (changed) => master.putValue(changed),
        name: () => `the value of ${this.address}`,
      })).give(() => value);
    }
    return {
      text: this.master.core.text,
      hyperlink: target,
      ...(link?.tooltip === undefined ? {} : { tooltip: link.tooltip }),
    };
  }

  private rich: Place<CompatRichTextValue> | undefined;

  /** What the cell itself holds, without a link. */
  private get plainValue(): CompatCellValue {
    return fromCoreValue(this.core.value, (index) =>
      this.sheet.sharedAnchor(index),
    );
  }

  /** What a {@link Home} compares: this, and where the cells are. */
  private marked(held: unknown): string {
    return `${this.sheet.core.moves} ${JSON.stringify(held)}`;
  }

  /**
   * The cell a merge is written on: its top-left. Excel keeps the value of
   * a merged block there, and ExcelJS writes and reads through it from any
   * cell of the block (measured with ExcelJS 4.4.0, 2026-11-26), so a
   * value put on a covered cell would be invisible in Excel and would hide
   * the one already in the block.
   */
  get master(): Cell {
    const merge = this.core.merge;
    const range = merge === undefined ? undefined : parseRange(merge);
    if (
      range === undefined ||
      (range.top === this.row && range.left === this.col)
    )
      return this;
    return this.sheet.cellAt(range.top, range.left);
  }

  /**
   * Where the cell's link points, which is what ExcelJS puts in the value:
   * an address outside the workbook, or a place inside it. A link the file
   * holds with neither is no link to ExcelJS, so the cell reads as its own
   * value.
   */
  private get linkTarget(): string | undefined {
    const link = this.master.core.hyperlink;
    return link?.url ?? link?.location;
  }

  set value(value: CompatCellValue) {
    const { master } = this;
    master.putValue(value);
    master.rich?.assigned(value);
  }

  /** Writes a value to this cell, which no merge covers. */
  private putValue(value: CompatCellValue): void {
    this.sheet.stillHere(this.core.row);
    // The two values that write a shared formula group reach further
    // than this cell — the anchor's `ref` grows, the cells a `ref` names
    // are written — so they are written together or not at all.
    if (isSharedFormulaValue(value) || isSharedMasterValue(value)) {
      this.writeShared(value);
      return;
    }
    // Everything that can be refused is worked out before anything is
    // written, so a refused value leaves the cell as it was.
    const core = toCoreValue(value);
    const link = isHyperlinkValue(value)
      ? {
          ...(INTERNAL.test(value.hyperlink)
            ? { location: value.hyperlink }
            : { url: value.hyperlink }),
          ...(value.tooltip === undefined ? {} : { tooltip: value.tooltip }),
        }
      : undefined;
    // The core refuses things of its own — text past 32,767 characters, a
    // link it cannot write — and it refuses them while writing, so the old
    // value goes back when the link that follows it is turned down.
    // Taken before the write, since writing a value gives the cell the
    // style record it was showing, which is not a format of its own.
    const owned = this.core.hasOwnStyle;
    const before = this.core.value;
    try {
      this.core.value = core;
      if (link !== undefined) this.core.hyperlink = link;
      // Only a link the cell itself carries: one on a range holding the
      // cell is not this cell's to take off, and writing a value into a
      // cell Excel links as part of a range does not take it off there
      // either.
      else if (this.core.hasOwnHyperlink) this.core.hyperlink = undefined;
    } catch (error) {
      // A cell of a shared formula group is put back as it was: such a
      // value is never written by hand. Anything else goes back the way
      // it was written, so an empty cell is cleared away again.
      if (before.kind === 'formula' && before.shared !== undefined)
        this.core.putAsRead(before);
      else this.core.value = before;
      throw error;
    }
    // After the value, so a refused one leaves no format behind.
    this.own(owned);
    const { row, col } = this.core;
    if (value === null || value === undefined) this.sheet.cellEmptied(row, col);
    else this.sheet.cellWritten(row, col, false);
  }

  /**
   * Writes one of the two values that make a shared formula group: the
   * cell reads another's formula (`{sharedFormula}`), or holds a formula
   * and says which cells read it (`{formula, shareType: 'shared', ref}`).
   * Either can reach cells of its own, so every cell it could touch goes
   * back where any part of it is refused.
   */
  private writeShared(
    value: CompatSharedFormulaValue | (CompatFormulaValue & { ref: string }),
  ): void {
    const owned = this.core.hasOwnStyle;
    const reach: [number, number][] = [[this.core.row, this.core.col]];
    if (isSharedFormulaValue(value)) {
      const anchor = this.sheet.getCell(value.sharedFormula);
      reach.push([anchor.row, anchor.col]);
    } else {
      const box = parseRange(value.ref);
      if (!box) throw new XcellError(`invalid range: ${value.ref}`);
      for (let row = box.top; row <= box.bottom; row++)
        for (let col = box.left; col <= box.right; col++)
          reach.push([row, col]);
    }
    const before = this.sheet.snapshotCells(reach, true);
    try {
      if (isSharedFormulaValue(value))
        this.sheet.shareFormula(
          value.sharedFormula,
          this.core.row,
          this.core.col,
          value.result,
        );
      else {
        const { ref, shareType: _shared, ...own } = value;
        this.core.value = toCoreValue(own);
        this.sheet.core.shareFormula(this.address, ref);
      }
      // A link the cell carried is not this value's, as for any other
      // value written here.
      if (this.core.hasOwnHyperlink) this.core.hyperlink = undefined;
    } catch (error) {
      this.sheet.restoreCells(before);
      throw error;
    }
    this.own(owned);
    // Every cell the group was written over, not only this one: what the
    // sheet keeps of where its cells are would go on without the others.
    for (const [row, col] of reach) this.sheet.cellWritten(row, col, false);
  }

  /**
   * The text ExcelJS shows for the cell. A date is the JS `Date`'s own
   * `toString()`, which is what ExcelJS 4.4.0 gives (measured 2026-11-26),
   * and so reads in the machine's time zone; everything else is the value
   * as the file holds it.
   */
  get text(): string {
    const master = this.master.core;
    const value = master.value;
    return value.kind === 'date' ? String(fromCoreValue(value)) : master.text;
  }

  /**
   * The formula as the file stores it, without its `=`; `undefined` when
   * the cell holds a value. It is the stored form, `_xlfn.` prefixes and
   * all, which is what ExcelJS gives — the core's own `cell.formula` gives
   * the form Excel displays instead. A cell that shares another's formula
   * says what that formula reads where this cell is, as ExcelJS does
   * (4.4.0 measured, 2026-12-11: `A1*2` shared into the row below reads
   * `A2*2`).
   */
  get formula(): string | undefined {
    return this.core.storedFormula;
  }

  /** The cached result of a formula; `undefined` when the file has none. */
  get result(): CompatCellValue {
    const value = this.core.value;
    if (value.kind !== 'formula' || value.result === undefined)
      return undefined;
    return fromCoreValue(value.result);
  }

  get type(): ValueTypeValue {
    // A cell a merge covers is the merge, as ExcelJS has it.
    if (this.master !== this) return ValueType.Merge;
    if (this.linkTarget !== undefined) return ValueType.Hyperlink;
    switch (this.core.value.kind) {
      case 'empty':
        return ValueType.Null;
      case 'number':
        return ValueType.Number;
      case 'string':
        return ValueType.String;
      case 'date':
        return ValueType.Date;
      case 'boolean':
        return ValueType.Boolean;
      case 'error':
        return ValueType.Error;
      case 'richText':
        return ValueType.RichText;
      case 'formula':
        return ValueType.Formula;
    }
  }

  /**
   * What the cell really holds: the same as {@link type}, except that a
   * formula reads as the kind of its **cached result** and a cell a merge
   * covers reads as the top-left cell's. ExcelJS looks at the result
   * itself, so a result it has no kind for — a boolean, an error — is
   * `Null` there, and that is what this says too (4.4.0 measured,
   * 2026-12-06).
   */
  get effectiveType(): ValueTypeValue {
    if (this.master !== this) return this.master.effectiveType;
    if (this.linkTarget !== undefined) return ValueType.Hyperlink;
    const value = this.core.value;
    if (value.kind !== 'formula') return this.type;
    switch (value.result?.kind) {
      case 'number':
        return ValueType.Number;
      case 'string':
        return ValueType.String;
      case 'date':
        return ValueType.Date;
      default:
        return ValueType.Null;
    }
  }

  /**
   * Whether the cell holds a formula's own text (`Master`), shares one
   * written elsewhere (`Shared`), or holds a formula with no text at all
   * (`None`). A cell holding no formula gives `undefined`, as ExcelJS
   * does — only its formula values answer this — and so does a cell a
   * merge covers, whatever the top-left cell holds (4.4.0 measured,
   * 2026-12-06).
   */
  get formulaType(): FormulaTypeValue | undefined {
    if (this.master !== this) return undefined;
    const value = this.core.value;
    if (value.kind !== 'formula') return undefined;
    if (value.formula !== '') return FormulaType.Master;
    return this.sheet.sharedAnchor(value.shared?.index ?? -1) === undefined
      ? FormulaType.None
      : FormulaType.Shared;
  }

  /**
   * {@link text} with the five characters XML marks replaced, which is
   * what ExcelJS's `html` gives. It escapes what it is given each time,
   * so text that already holds an entity comes back escaped twice
   * (`&amp;` reads as `&amp;amp;`, 4.4.0 measured, 2026-12-06). The
   * escaping is ExcelJS's, the text is compat's: where {@link text}
   * differs from ExcelJS — a formula's date, boolean or error result —
   * so does this (apps/docs/migration.md).
   */
  get html(): string {
    let html = this.text;
    for (const [mark, named] of ESCAPED) html = html.replace(mark, named);
    return html;
  }

  /** Where the cell's link points, as ExcelJS's read-only `hyperlink` gives it. */
  get hyperlink(): string | undefined {
    return this.linkTarget;
  }

  get isHyperlink(): boolean {
    return this.linkTarget !== undefined;
  }

  // ===== style =============================================================

  /**
   * The cell's format. As in ExcelJS it holds only what the cell has of
   * its own: a part that looks exactly like the workbook's default is not
   * in here, and each part read back is `null` rather than missing.
   */
  get style(): CompatStyle {
    return this.live.style();
  }

  /**
   * The format the cell shows. A cell with none of its own shows its row's
   * and its column's put together, as ExcelJS does when it makes the cell.
   */
  private get shown() {
    return this.sheet.effectiveStyle(this.core);
  }

  /**
   * Writes onto the cell what it already shows, so that a change to one
   * part leaves the rest as it was. Without it a cell whose row and column
   * each set a format would lose the column's part the moment it is given
   * one of its own.
   */
  private own(owned = this.core.hasOwnStyle): void {
    this.sheet.materialize(this.core, owned);
  }

  /**
   * Writes one part of the format. The patch is worked out first, so an
   * angle or a fill the core turns down leaves the cell untouched, and
   * what {@link own} put on the cell to keep its row's and its column's
   * parts together comes off again if the write is refused after all.
   *
   * A cell a merge covers is not written on its own: ExcelJS hands every
   * cell of a merge the same style object, so one part written into any of
   * them shows on all (4.4.0 measured, 2026-11-26). Assigning the whole
   * `style` is the one that does not — there it replaces the object rather
   * than reaching into it, and only that cell changes.
   */
  private write(input: StyleInput): void {
    this.sheet.stillHere(this.core.row);
    const cells = this.block();
    const before = cells.map(
      (cell) =>
        [
          cell,
          this.sheet.core.hasCell(cell.row, cell.col) ? cell.style : undefined,
        ] as const,
    );
    try {
      for (const cell of cells) {
        this.sheet.materialize(cell);
        cell.style = input;
        this.sheet.cellStyled(cell.row, cell.col);
      }
    } catch (error) {
      for (const [cell, style] of before) {
        if (style === undefined) cell.clear();
        else cell.style = fullPatch(style);
      }
      throw error;
    }
  }

  /** Every cell that shows this one's format object, or just this one. */
  private block(): CoreCell[] {
    const shared = this.sheet.sharedWith(this.core.row, this.core.col);
    return shared === undefined ? [this.core] : [...this.sheet.cellsAt(shared)];
  }

  /**
   * Replaces the whole format; what is left out goes back to the default.
   * In ExcelJS this puts a new object in place of the one the cell held,
   * so a cell of a merge stops sharing the master's and changes alone
   * from then on (4.4.0 measured, 2026-11-26).
   */
  set style(style: CompatStyle | null | undefined) {
    this.sheet.stillHere(this.core.row);
    this.core.style = toCoreStyle(style ?? {}, this.sheet.defaultStyle);
    this.sheet.cellStyled(this.core.row, this.core.col);
    this.sheet.unshare(this.core.row, this.core.col);
    this.held?.styleAssigned(style);
  }

  /** Writes one part of the format, and lets go of the one handed over. */
  private put(name: PartName, value: CompatStyle[PartName] | null): void {
    this.write(patchOf(name, value, this.sheet.defaultStyle));
    this.held?.assigned(name, value);
  }

  /** The format as it is handed over, kept so that it is the same object. */
  private get live(): LiveStyle {
    return (this.held ??= new LiveStyle({
      shown: () => this.shown,
      fallback: () => this.sheet.defaultStyle,
      moves: () => this.sheet.core.moves,
      name: () => this.address,
      changed: (_, patch) => this.write(patch),
      assign: (name, value) =>
        this.write(patchOf(name, value, this.sheet.defaultStyle)),
    }));
  }

  private held: LiveStyle | undefined;

  get numFmt(): string | null {
    return numFmtOf(this.shown, this.sheet.defaultStyle);
  }

  set numFmt(numFmt: string | null | undefined) {
    this.put('numFmt', numFmt);
  }

  get font(): CompatFont | null {
    return this.live.part('font');
  }

  set font(font: CompatFont | null | undefined) {
    this.put('font', font);
  }

  get alignment(): CompatAlignment | null {
    return this.live.part('alignment');
  }

  set alignment(alignment: CompatAlignment | null | undefined) {
    this.put('alignment', alignment);
  }

  get border(): CompatBorders | null {
    return this.live.part('border');
  }

  set border(border: CompatBorders | null | undefined) {
    this.put('border', border);
  }

  get fill(): CompatFillLike | null {
    return this.live.part('fill');
  }

  set fill(fill: CompatFillLike | null | undefined) {
    this.put('fill', fill);
  }

  get protection(): CompatProtection | null {
    return this.live.part('protection');
  }

  set protection(protection: CompatProtection | null | undefined) {
    this.put('protection', protection);
  }

  /**
   * The rule saying what may be typed here, or `undefined` for none.
   * ExcelJS puts a rule on the cell it is given, merge or no merge: a
   * covered cell keeps its own (4.4.0 measured, 2026-11-26).
   */
  get dataValidation(): Writable<CompatDataValidation> | undefined {
    const rule = this.core.dataValidation;
    if (rule === undefined) return undefined;
    return (this.rule ??= new Place<Writable<CompatDataValidation>>({
      mark: () => this.marked(this.core.dataValidation),
      write: (changed) => this.putValidation(changed),
      name: () => `the data validation of ${this.address}`,
    })).give(() => fromCoreValidation(rule, this.sheet.dateSystem));
  }

  private rule: Place<Writable<CompatDataValidation>> | undefined;

  set dataValidation(rule: CompatDataValidation | null | undefined) {
    this.putValidation(rule);
    this.rule?.assigned(rule);
  }

  private putValidation(rule: CompatDataValidation | null | undefined): void {
    this.sheet.stillHere(this.core.row);
    const core = this.sheet.core;
    if (rule === null || rule === undefined) {
      core.removeDataValidation(this.address);
      return;
    }
    const converted = toCoreValidation(rule);
    const held = this.core.dataValidation;
    const already = held && fromCoreValidation(held, this.sheet.dateSystem);
    // A rule read from the sheet and put straight back changes nothing,
    // and must change nothing in the file either: a rule laid over a
    // range counts its relative references from the range's top-left
    // cell, so cutting one cell out of it would move what that cell
    // checks (apps/docs/migration.md).
    if (already !== undefined && sameValidation(already, rule)) return;
    // One call, so a refusal — a sheet already holding every rule Excel
    // reads has no room for the one more that splitting a range makes —
    // leaves the rule that was there exactly as it was.
    core.setDataValidation(this.address, converted);
  }

  /**
   * The cell's note (Excel's "Note", the yellow box on hover). Text, or
   * the runs it is written in; `undefined` removes it, which — unlike
   * ExcelJS — takes the note out of the file rather than leaving an
   * empty box behind (apps/docs/migration.md).
   */
  get note(): CompatNoteRead | undefined {
    const note = this.core.note && fromCoreNote(this.core.note);
    if (typeof note !== 'object') return note;
    return (this.box ??= new Place<Writable<CompatNoteObject>>({
      mark: () => this.marked(this.core.note),
      write: (changed) => this.putNote(changed),
      name: () => `the note of ${this.address}`,
    })).give(() => note);
  }

  private box: Place<Writable<CompatNoteObject>> | undefined;

  set note(note: CompatNote | undefined) {
    this.putNote(note);
    this.box?.assigned(note);
  }

  private putNote(note: CompatNote | undefined): void {
    this.sheet.stillHere(this.core.row);
    this.core.note = note === undefined ? undefined : toCoreNote(note);
  }

  get isMerged(): boolean {
    return this.core.merge !== undefined;
  }

  /**
   * Whether this cell is one a merge covers and `master` is the cell that
   * merge is written on. The top-left cell itself says no, as it does in
   * ExcelJS: it holds the block rather than being held by it (4.4.0
   * measured, 2026-12-06).
   */
  isMergedTo(master: Cell): boolean {
    const mine = this.master;
    if (mine === this) return false;
    return (
      master.sheet === this.sheet &&
      master.core.row === mine.core.row &&
      master.core.col === mine.core.col
    );
  }

  /**
   * Puts the cell into the master cell's merge, growing that merge to
   * reach it — `B1.merge(A1)` merges `A1:B1`, and a cell further out
   * takes in everything between, which is the block ExcelJS writes for
   * the same calls (4.4.0 measured, 2026-12-06). The cell takes the
   * master's format unless `ignoreStyle` says to leave its own.
   *
   * Two merges may not overlap in a file, so where ExcelJS would write
   * overlapping blocks — a master that is itself covered by another
   * merge, a cell already in one — this is refused by name instead.
   */
  merge(master: Cell, ignoreStyle = false): void {
    if (master.sheet !== this.sheet)
      throw new XcellError(
        `cannot merge ${this.core.address} into ${master.core.address}: they are on different sheets`,
      );
    this.sheet.mergeInto(master.core, this.core, ignoreStyle === true);
  }

  /**
   * Whether the link the cell shows is its own, or one the file hangs
   * on a range that holds it.
   *
   * @internal
   */
  get hasOwnHyperlink(): boolean {
    return this.core.hasOwnHyperlink;
  }

  /**
   * Turns down a format or a note the sheet could not take, before
   * anything is written. The sheet is asked with the very checks its
   * writes run first, so what passes here is taken — which is what lets
   * a whole model go in as one piece with nothing to put back. Putting
   * a note back is not free: written again it says the same thing with
   * the markup the file holds around it gone.
   *
   * @internal
   */
  checkModelParts(style: CompatStyle, note: CompatNote | undefined): void {
    this.sheet.stillHere(this.core.row);
    this.core.checkStyle(toCoreStyle(style, this.sheet.defaultStyle));
    if (note !== undefined) this.core.checkNote(toCoreNote(note));
  }

  /**
   * The cell as ExcelJS holds it. Like ExcelJS's, this is a **handle**
   * on the cell rather than a copy — `cell.model.value = 2` reaches the
   * file — and which keys it has is the cell's type now.
   */
  get model(): CompatCellModel {
    return modelOf(this);
  }

  set model(model: CompatCellModel) {
    this.sheet.stillHere(this.core.row);
    writeCellModel(this, model);
  }

  toString(): string {
    return this.text;
  }
}

/** ExcelJS members of a cell that compat does not carry yet. */
export const PENDING_CELL = ['destroy', 'unmerge'] as const;

definePending(Cell.prototype, PENDING_CELL);

/** Where a cell is, as `cell.fullAddress` says it. */
export interface CellFullAddress {
  sheetName: string;
  address: string;
  row: number;
  col: number;
}

/** The field as a CSV line holds text: in quotes, with quotes doubled. */
function quoted(text: string): string {
  return `"${text.replaceAll('"', '""')}"`;
}

/**
 * A field a CSV line can hold as it is, in quotes where the text would
 * otherwise end the field or the line. ExcelJS hands these back as they
 * are, so one value of its own can become two fields (4.4.0 measured,
 * 2026-12-14).
 */
function field(text: string): string {
  return /[",\r\n]/.test(text) ? quoted(text) : text;
}

/** An Excel date as ISO text, written from what the cell holds. */
function isoOf(date: ExcelDate): string {
  const pad = (value: number, width = 2): string =>
    String(value).padStart(width, '0');
  return (
    `${pad(date.year, 4)}-${pad(date.month)}-${pad(date.day)}` +
    `T${pad(date.hour)}:${pad(date.minute)}:${pad(date.second)}` +
    `.${pad(date.millisecond, 3)}Z`
  );
}

function isRichText(value: CompatCellValue): value is CompatRichTextValue {
  return typeof value === 'object' && value !== null && 'richText' in value;
}
