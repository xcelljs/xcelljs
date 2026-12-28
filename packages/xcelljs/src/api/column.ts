import type { StylesPart } from '../codec/styles';
import type { WorksheetPart } from '../codec/worksheet';
import type { CellStyle } from '../model/style';
import type { XmlAttribute } from '../xml';
import type { StyleInput } from './input';

import { getAttribute, isTrue, withAttribute } from '../codec/attributes';
import { FALLBACK_COLUMN_WIDTH } from '../codec/columns';
import { columnName } from '../model/address';
import {
  MAX_COLUMN_CHARACTERS,
  characterWidth,
  columnCharacters,
  maxColumnWidth,
} from '../model/units';
import { XcellError } from '../util/errors';
import { Cell } from './cell';
import { checkOutlineLevel, checkSize } from './input';
import { changeStyle } from './style-change';

/**
 * Excel's widest column, in characters — what its own box takes, and the
 * limit on {@link Column.characters}. A stored {@link Column.width} may be a
 * little larger, because it counts the padding in (`maxColumnWidth`).
 */
export const MAX_COLUMN_WIDTH = MAX_COLUMN_CHARACTERS;

export { FALLBACK_COLUMN_WIDTH };

/**
 * A handle to one column's properties. Columns live in ranges (`<col min max>`);
 * changing one column splits its range and keeps the others as they were.
 */
export class Column {
  /** @internal */
  constructor(
    private readonly styles: StylesPart,
    private readonly part: WorksheetPart,
    /** 1-based column number. */
    readonly index: number,
  ) {}

  /** `A`-style column letters. */
  get letter(): string {
    return columnName(this.index);
  }

  private get(name: string): string | undefined {
    return getAttribute(this.part.columnAttributes(this.index), name);
  }

  /**
   * The stored width (`col@width`): digit widths of the default font, with
   * the padding around the text counted in; `undefined` when the column has
   * no width of its own and takes the sheet's {@link
   * Worksheet.defaultColumnWidth}. {@link characters} is the number Excel's
   * own box shows.
   *
   * A width of 0 hides the column, as the `hidden` flag does.
   */
  get width(): number | undefined {
    const width = this.get('width');
    return width === undefined ? undefined : Number(width);
  }

  /**
   * Whether the width is one somebody asked for. A `<col>` must carry a
   * width, so a column given only a `hidden` or an `outlineLevel` is
   * written with the sheet's default; {@link width} says what is written,
   * and this says whether it was asked for.
   *
   * The file is what answers, so a read back answers the same. A width
   * is the column's own where `customWidth` says it was set by hand, or
   * `bestFit` says Excel measured it to fit, or it is simply not the
   * width the sheet gives a column with none.
   */
  get hasOwnWidth(): boolean {
    const width = this.width;
    if (width === undefined) return false;
    if (isTrue(this.get('customWidth')) || isTrue(this.get('bestFit')))
      return true;
    // As numbers: a sheet may write its default `12.50` where the
    // column carrying it reads back as `12.5`.
    return width !== this.defaultWidth;
  }

  /** The width the sheet gives a column that asks for none. */
  private get defaultWidth(): number {
    const written = this.part.sheetFormatAttribute('defaultColWidth');
    return written === undefined ? FALLBACK_COLUMN_WIDTH : Number(written);
  }

  set width(width: number | undefined) {
    if (width !== undefined)
      checkSize('column width', width, maxColumnWidth(this.styles.digitWidth));
    this.update((a) =>
      width === undefined
        ? withAttribute(
            withAttribute(a, 'width', undefined),
            'customWidth',
            undefined,
          )
        : withAttribute(
            withAttribute(a, 'width', String(width)),
            'customWidth',
            '1',
          ),
    );
  }

  /**
   * The width Excel's own "Column Width" box shows: how many digits of the
   * default font fit beside the padding Excel leaves around them. The stored
   * {@link width} counts that padding in, which is why a column set to 8
   * characters is written as 8.7109375.
   *
   * Excel draws columns in whole pixels, so a width is read back snapped to
   * one: at the default digit width, setting 12.5 reads back as
   * 12.428571428571429, which is the 12.43 Excel's own box rounds it to. The
   * count also depends on the digit width itself, which the workbook's
   * `digitWidth` says.
   *
   * Like {@link width}, this is the column's own width: `undefined` when it
   * has none and takes the sheet's default, whatever that default is. A count
   * of 0 hides the column.
   */
  get characters(): number | undefined {
    const width = this.width;
    return width === undefined
      ? undefined
      : columnCharacters(width, this.styles.digitWidth);
  }

  set characters(characters: number | undefined) {
    if (characters === undefined) {
      this.width = undefined;
      return;
    }
    checkSize('column width in characters', characters, MAX_COLUMN_WIDTH);
    // The widest column Excel takes stores more than 255, because the stored
    // width counts the padding in; `width` allows exactly up to that.
    this.width = characterWidth(characters, this.styles.digitWidth);
  }

  /**
   * Whether Excel draws the column at all: its `hidden` flag, or a stored
   * {@link width} of 0, which hides a column just as the flag does.
   *
   * Unhiding clears both, so the column takes the sheet's default width.
   * That is what Excel's own Unhide does: it gave a column stored `width="0"`
   * the default width rather than its own (16.115, 2026-11-25).
   */
  get hidden(): boolean {
    return isTrue(this.get('hidden')) || this.width === 0;
  }

  set hidden(hidden: boolean) {
    if (typeof hidden !== 'boolean')
      throw new TypeError('hidden must be true or false');
    const unhide = !hidden && this.width === 0;
    this.update((a) => {
      const next = withAttribute(a, 'hidden', hidden ? '1' : undefined);
      return unhide
        ? withAttribute(
            withAttribute(next, 'width', undefined),
            'customWidth',
            undefined,
          )
        : next;
    });
  }

  /** Outline (grouping) level, 0–7. */
  get outlineLevel(): number {
    return Number(this.get('outlineLevel') ?? 0);
  }

  set outlineLevel(level: number) {
    checkOutlineLevel(level);
    this.update((a) =>
      withAttribute(a, 'outlineLevel', level === 0 ? undefined : String(level)),
    );
  }

  /**
   * Everything the sheet holds for this column, to put back with
   * {@link restore}: its `<col>` attributes exactly as written, the ones
   * xcelljs does not model included, and whether the width is the
   * column's own or the sheet's written out for it. Reading the
   * properties one by one and setting them again does not carry those.
   */
  snapshot(): ColumnState {
    return {
      part: this.part,
      index: this.index,
      attributes: [...this.part.columnAttributes(this.index)],
      synthetic: this.part.isSyntheticWidth(this.index),
    };
  }

  /**
   * Puts back exactly what {@link Column.snapshot} took. Nothing is checked, so
   * this is for undoing a write the sheet has already allowed.
   */
  restore(snapshot: ColumnState): void {
    if (snapshot.part !== this.part || snapshot.index !== this.index)
      throw new XcellError(
        `a column can only be put back where it was taken from, not on ${columnName(this.index)}`,
      );
    this.part.updateColumn(this.index, () => [...snapshot.attributes]);
    this.part.setSyntheticWidth(this.index, snapshot.synthetic);
  }

  /**
   * The column's default style: what its empty cells show, and what a cell
   * typed into the column starts with. Cells with their own style keep it.
   */
  get style(): CellStyle {
    return this.styles.resolve(Number(this.get('style') ?? 0));
  }

  set style(input: StyleInput) {
    const styles = this.styles;
    const current = Number(this.get('style') ?? 0);
    const next = changeStyle(styles, current, input);
    this.update((a) =>
      withAttribute(a, 'style', next === 0 ? undefined : String(next)),
    );
  }

  /**
   * Whether the column sets a format of its own (`col@style`), which its
   * cells show unless they, or their row, set one.
   */
  get hasOwnStyle(): boolean {
    return Number(this.get('style') ?? 0) !== 0;
  }

  cell(row: number): Cell {
    return new Cell(this.styles, this.part, row, this.index);
  }

  /**
   * Applies a change. A column that gains properties but has no width gets the
   * sheet's default width, so Excel does not draw it zero-wide; that synthesized
   * width is dropped again when nothing else is left. A width read from the
   * file (or set explicitly) is never dropped.
   */
  private update(
    change: (attributes: readonly XmlAttribute[]) => XmlAttribute[],
  ): void {
    let synthetic = this.part.isSyntheticWidth(this.index);
    this.part.updateColumn(this.index, (attributes) => {
      let next = change(attributes);
      const widthOnly = next.every((a) => a.name === 'width');
      if (next.length === 0 || (widthOnly && synthetic)) {
        synthetic = false;
        return [];
      }
      if (getAttribute(next, 'width') === undefined) {
        const fallback =
          this.part.sheetFormatAttribute('defaultColWidth') ??
          String(FALLBACK_COLUMN_WIDTH);
        next = [{ name: 'width', value: fallback }, ...next];
        synthetic = true;
      } else if (getAttribute(next, 'customWidth') !== undefined) {
        synthetic = false; // an explicit width
      }
      return next;
    });
    this.part.setSyntheticWidth(this.index, synthetic);
  }
}

/** What a column held, as {@link Column.snapshot} took it. */
export interface ColumnState {
  /** @internal */
  readonly part: WorksheetPart;
  /** @internal */
  readonly index: number;
  /** @internal */
  readonly attributes: readonly XmlAttribute[];
  /** @internal */
  readonly synthetic: boolean;
}
