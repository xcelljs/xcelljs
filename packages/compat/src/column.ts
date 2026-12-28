import type { Protection, StyleInput } from '@xcelljs/core';
import type { Column as CoreColumn } from '@xcelljs/core';

import type { Cell } from './cell';
import type { CompatColumnDefn } from './column-defn';
import type { CompatFont } from './font';
import type { EachCellOptions } from './row';
import type {
  CompatAlignment,
  CompatBorders,
  CompatFillLike,
  CompatStyle,
} from './style';
import type { CompatCellValue } from './value';
import type { Worksheet } from './worksheet';

import { columnName } from '@xcelljs/core';

import { defnOf, writeColumnDefn } from './column-defn';
import { definePending } from './pending';
import {
  alignmentOf,
  borderOf,
  fillOf,
  fontOf,
  fromCoreStyle,
  numFmtOf,
  protectionOf,
  replacedAlignment,
  replacedBorder,
  replacedFont,
  replacedProtection,
  sameStyle,
  toCoreFill,
  toCoreStyle,
} from './style';

/** The width ExcelJS gives a column defined without one. */
export const DEFAULT_COLUMN_WIDTH = 9;

/** A column definition as `worksheet.columns = [...]` takes one. */
export interface ColumnDefinition {
  header?: string | string[];
  key?: string;
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
  /** The format every cell of the column takes (ExcelJS README, Styles). */
  style?: CompatStyle;
}

type EachCell = (cell: Cell, rowNumber: number) => void;

/**
 * A column, with the surface ExcelJS code uses. The width, hidden flag and
 * outline level are the file's; the header and the key are ExcelJS's own
 * building aids, so compat keeps them beside the sheet for as long as the
 * workbook is open (ExcelJS does the same — only the header text it writes
 * into the first rows is in the file).
 */
export class Column {
  /** @internal */
  constructor(
    private readonly sheet: Worksheet,
    readonly number: number,
  ) {}

  get worksheet(): Worksheet {
    return this.sheet;
  }

  /** The core column, which carries its own properties and format. */
  private get own(): CoreColumn {
    return this.sheet.coreColumn(this.number);
  }

  private apply(input: StyleInput): void {
    this.sheet.styleColumn(this.number, input);
  }
  // ===== style =============================================================

  /** The format the column carries, as ExcelJS reads one: only its own. */
  get style(): CompatStyle {
    return fromCoreStyle(this.own.style, this.sheet.defaultStyle);
  }

  /**
   * Replaces the format the column carries, and only that: the cells it
   * already holds keep theirs. ExcelJS's `style` is a plain property, so
   * assigning it reaches the cells typed into the column afterwards and no
   * others — only the one-part setters below touch the cells that are
   * there (measured with ExcelJS 4.4.0, 2026-11-26).
   */
  set style(style: CompatStyle | null | undefined) {
    this.sheet.ownColumnStyle(
      this.number,
      toCoreStyle(style ?? {}, this.sheet.defaultStyle),
    );
  }

  get numFmt(): string | null {
    return numFmtOf(this.own.style, this.sheet.defaultStyle);
  }

  set numFmt(numFmt: string | null | undefined) {
    this.apply({
      numberFormat: numFmt ?? this.sheet.defaultStyle.numberFormat,
    });
  }

  get font(): CompatFont | null {
    return fontOf(this.own.style, this.sheet.defaultStyle);
  }

  set font(font: CompatFont | null | undefined) {
    this.apply({ font: replacedFont(font, this.sheet.defaultStyle) });
  }

  get alignment(): CompatAlignment | null {
    return alignmentOf(this.own.style);
  }

  set alignment(alignment: CompatAlignment | null | undefined) {
    this.apply({ alignment: replacedAlignment(alignment) });
  }

  get border(): CompatBorders | null {
    return borderOf(this.own.style, this.sheet.defaultStyle);
  }

  set border(border: CompatBorders | null | undefined) {
    this.apply({ border: replacedBorder(border) });
  }

  get fill(): CompatFillLike | null {
    return fillOf(this.own.style, this.sheet.defaultStyle);
  }

  set fill(fill: CompatFillLike | null | undefined) {
    this.apply({
      fill:
        fill === null || fill === undefined
          ? this.sheet.defaultStyle.fill
          : toCoreFill(fill),
    });
  }

  get protection(): Protection | null {
    return protectionOf(this.own.style);
  }

  set protection(protection: Protection | null | undefined) {
    this.apply({ protection: replacedProtection(protection) });
  }

  /**
   * @internal The sheet this column is on, for the definition to take
   * it and put it back through.
   */
  sheetOfColumn(): Worksheet {
    return this.sheet;
  }

  /**
   * The column as ExcelJS holds it (`column.defn`). Unlike a cell's
   * model this is a fresh object each time, as ExcelJS's is, so
   * `defn.width = 40` reaches nothing (4.4.0 measured, 2026-12-07).
   */
  get defn(): CompatColumnDefn {
    return defnOf(this);
  }

  /**
   * Takes a whole definition, as ExcelJS's setter does — what it leaves
   * out the column loses, so a part is enough to give.
   */
  set defn(defn: Partial<CompatColumnDefn> | null | undefined) {
    writeColumnDefn(this, defn);
  }

  get letter(): string {
    return columnName(this.number);
  }

  get width(): number | undefined {
    return this.sheet.ownColumnWidth(this.number);
  }

  set width(width: number | undefined) {
    this.sheet.changeColumn(this.number).width = width;
    this.sheet.layoutWritten(0, this.number, width === undefined);
  }

  get isCustomWidth(): boolean {
    return this.width !== undefined && this.width !== DEFAULT_COLUMN_WIDTH;
  }

  get hidden(): boolean {
    return this.sheet.coreColumn(this.number).hidden;
  }

  set hidden(hidden: boolean) {
    this.sheet.changeColumn(this.number).hidden = hidden;
    this.sheet.layoutWritten(0, this.number, !hidden);
  }

  get outlineLevel(): number {
    return this.sheet.coreColumn(this.number).outlineLevel;
  }

  set outlineLevel(level: number) {
    this.sheet.changeColumn(this.number).outlineLevel = level;
    this.sheet.layoutWritten(0, this.number, level === 0);
  }

  get key(): string | undefined {
    return this.sheet.definitionOf(this.number)?.key;
  }

  set key(key: string | undefined) {
    this.sheet.keyColumn(this.number, key);
  }

  get header(): string | string[] | undefined {
    return this.sheet.definitionOf(this.number)?.header;
  }

  /** Setting a header writes its text into the first rows, as ExcelJS does. */
  set header(header: string | string[] | undefined) {
    const definition = this.sheet.columnDefinition(this.number);
    if (header === undefined) delete definition.header;
    else definition.header = header;
    if (header === undefined) return;
    (Array.isArray(header) ? header : [header]).forEach((text, index) => {
      this.sheet.getCell(index + 1, this.number).value = text;
    });
  }

  get headers(): (string | undefined)[] {
    const header = this.header;
    return Array.isArray(header) ? header : [header];
  }

  /**
   * How many header rows the column has. A column with no header still
   * counts one, since ExcelJS wraps the missing header in a list of its
   * own and counts that (4.4.0, 2026-12-06).
   */
  get headerCount(): number {
    return this.headers.length;
  }

  /**
   * Whether the column carries nothing of its own: no width, not hidden,
   * in no group and with no format. A header or a key does not count —
   * neither is in the `<col>` element, and a header's text goes into the
   * cells of the first rows. The default width is no width of its own,
   * as {@link isCustomWidth} says; ExcelJS writes no `<cols>` at all for
   * such a column, where compat writes the width it was told.
   */
  get isDefault(): boolean {
    if (this.isCustomWidth || this.hidden || this.outlineLevel > 0)
      return false;
    const style = this.style;
    return ![
      style.font,
      style.numFmt,
      style.alignment,
      style.border,
      style.fill,
      style.protection,
    ].some(Boolean);
  }

  /**
   * Whether the column is folded away under the group beside it; read
   * off the sheet, not out of the file, the way {@link Row.collapsed} is.
   */
  get collapsed(): boolean {
    const level = this.outlineLevel;
    return level > 0 && level >= this.sheet.columnOutline;
  }

  /**
   * Whether the two columns would be drawn alike: the same width, hidden
   * flag, group depth and format. The header and the key are left out,
   * as ExcelJS leaves them out — neither is in the `<col>` element.
   */
  equivalentTo(other: Column): boolean {
    return (
      this.width === other.width &&
      this.hidden === other.hidden &&
      this.outlineLevel === other.outlineLevel &&
      sameStyle(this.style, other.style)
    );
  }

  /** The column's values as a sparse array, indexed by row number. */
  get values(): CompatCellValue[] {
    const values: CompatCellValue[] = [];
    for (const [row, cell] of this.sheet.columnCells(this.number))
      values[row] = cell.value;
    return values;
  }

  /**
   * Fills the column. As with a row, an array whose index 0 is set starts
   * at row 1, and one without it carries its own row numbers. Unlike a
   * row, this is additive: ExcelJS writes the values given and leaves the
   * rest of the column alone.
   */
  set values(values: CompatCellValue[] | null | undefined) {
    if (values === null || values === undefined) return;
    const offset = Object.hasOwn(values, '0') ? 1 : 0;
    values.forEach((value, index) => {
      this.sheet.getCell(index + offset, this.number).value = value;
    });
  }

  /** Every cell of the column that holds something, or every cell down to the last. */
  eachCell(options: EachCellOptions | EachCell, callback?: EachCell): void {
    const each = callback ?? (options as EachCell);
    const opts = callback ? (options as EachCellOptions) : undefined;
    if (opts?.includeEmpty) {
      const last = this.sheet.rowCount;
      for (let row = 1; row <= last; row++)
        each(this.sheet.getCell(row, this.number), row);
      return;
    }
    for (const [row, cell] of this.sheet.columnCells(this.number))
      each(cell, row);
  }
}

/** ExcelJS members of a column that compat does not carry yet. */
export const PENDING_COLUMN = [] as const;

definePending(Column.prototype, PENDING_COLUMN);
