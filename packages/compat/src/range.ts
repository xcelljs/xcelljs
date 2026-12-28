import type { CellRange } from '@xcelljs/core';

import { MAX_COLUMNS, MAX_ROWS, XcellError, columnName } from '@xcelljs/core';

import { decodeRange } from './defined-names';

/** The four edges and the sheet, as ExcelJS's `range.model` holds them. */
export interface RangeModel {
  top: number;
  left: number;
  bottom: number;
  right: number;
  sheetName?: string | undefined;
}

/** A row as {@link Range.expandRow} reads one. */
interface RowLike {
  readonly number: number;
  readonly dimensions: { min: number; max: number } | null;
}

/** Anything with edges: a {@link Range} or the model of one. */
type RangeLike = Pick<RangeModel, 'top' | 'left' | 'bottom' | 'right'> & {
  readonly sheetName?: string | undefined;
};

/** A cell as {@link Range.containsEx} is given one. */
interface AddressLike {
  readonly sheetName?: string | undefined;
  readonly row?: number | undefined;
  readonly col?: number | undefined;
}

function zeros(): RangeModel {
  return { top: 0, left: 0, bottom: 0, right: 0 };
}

/**
 * A block of cells, as ExcelJS's `Range` says one (`ws.dimensions`). It
 * holds the four edges and says them in every shape ExcelJS does: the
 * numbers, the corners (`B2`, `D5`), the range (`B2:D5`) and how many
 * cells it covers. A sheet with no cell at all is the empty range, whose
 * model is zeros while its edges read as 1 — ExcelJS answers `A1:A1`
 * there (4.4.0 measured, 2026-12-01).
 *
 * It is made the way ExcelJS makes one: `new Range()`, `new Range('B2:D5')`,
 * `new Range(2, 2, 5, 4)`, `new Range('B2', 'D5')`, a model, another
 * range, or an array of any of those argument lists. Where ExcelJS reads
 * an address it cannot make sense of and carries on with a half-filled
 * model, compat says so instead (apps/docs/migration.md).
 */
export class Range {
  /** The edges, as ExcelJS holds them: writable, and zeros for nothing. */
  model: RangeModel = zeros();

  constructor(...args: unknown[]) {
    this.decode(args);
  }

  /** The range a block of cells covers, as ExcelJS reads one. */
  static of(block: CellRange | undefined): Range {
    const range = new Range();
    if (block)
      range.model = {
        top: block.top,
        left: block.left,
        bottom: block.bottom,
        right: block.right,
      };
    return range;
  }

  /**
   * Reads one of the argument lists the constructor takes. Called with
   * the arguments themselves, as ExcelJS calls it: `decode([2, 2, 5, 4])`.
   */
  decode(argv: unknown[]): void {
    switch (argv.length) {
      case 0:
        this.model = zeros();
        return;
      case 1:
        this.decodeOne(argv[0]);
        return;
      case 2:
      case 3:
        this.setTLBR(
          asAddress(argv[0]),
          asAddress(argv[1]),
          asSheetName(argv[2]),
        );
        return;
      case 4:
      case 5:
        this.setTLBR(
          asRow(argv[0]),
          asCol(argv[1]),
          asRow(argv[2]),
          asCol(argv[3]),
          asSheetName(argv[4]),
        );
        return;
      default:
        throw new XcellError(
          `a range is made from at most 5 arguments, not ${argv.length}`,
        );
    }
  }

  private decodeOne(value: unknown): void {
    if (value instanceof Range) {
      this.model = { ...value.model };
      return;
    }
    if (Array.isArray(value)) {
      this.decode(value);
      return;
    }
    if (typeof value === 'string') {
      // An address compat cannot read whole — `nope`, `B:D`, `A0` —
      // is named here. ExcelJS keeps whatever its own reader gave back,
      // holes and all, and answers `A1:A1` or worse out of it afterwards
      // (4.4.0 measured, 2026-12-06).
      const read = decodeRange(value);
      if (read === undefined) throw new XcellError(`invalid range: ${value}`);
      this.model = {
        top: read.top ?? read.row!,
        left: read.left ?? read.col!,
        bottom: read.bottom ?? read.row!,
        right: read.right ?? read.col!,
        sheetName: read.sheetName,
      };
      return;
    }
    const model = value as Partial<RangeModel> | null | undefined;
    if (
      model === null ||
      typeof model !== 'object' ||
      typeof model.top !== 'number' ||
      typeof model.left !== 'number' ||
      typeof model.bottom !== 'number' ||
      typeof model.right !== 'number'
    )
      throw new XcellError(
        `a range is made from a range, a model, an address or an array of them, not ${describe(value)}`,
      );
    this.model = {
      top: asRow(model.top),
      left: asCol(model.left),
      bottom: asRow(model.bottom),
      right: asCol(model.right),
      sheetName: asSheetName(model.sheetName),
    };
  }

  /**
   * The edges, as four numbers or as two corners. The corners may be
   * given either way round; so may the numbers, which are sorted into
   * top-left and bottom-right.
   */
  setTLBR(t: string, l: string, b?: string): void;
  setTLBR(t: number, l: number, b: number, r: number, s?: string): void;
  setTLBR(
    t: string | number,
    l: string | number,
    b?: string | number,
    r?: number,
    s?: string,
  ): void {
    if (typeof t === 'string' || typeof l === 'string') {
      // One corner written and the other not is neither shape, so the
      // one that is not an address is named.
      const tl = cellOf(asAddress(t));
      const br = cellOf(asAddress(l));
      // The sheet name given here goes: ExcelJS writes it and then calls
      // itself with the four numbers and no name, which writes over it
      // (4.4.0 measured, 2026-12-06 — `new Range('B2', 'D5', 'S')` has
      // no `sheetName`). The third argument is taken and dropped.
      void b;
      this.setTLBR(tl.row, tl.col, br.row, br.col);
      return;
    }
    // Called straight, not through {@link decode}, the numbers have
    // been nowhere near a check yet: a missing one would write `NaN`
    // edges and say nothing, and one off the sheet would write a range
    // Excel cannot open.
    const top = asRow(t);
    const left = asCol(l);
    const bottom = asRow(b);
    const right = asCol(r);
    this.model = {
      top: Math.min(top, bottom),
      left: Math.min(left, right),
      bottom: Math.max(top, bottom),
      right: Math.max(left, right),
      sheetName: asSheetName(s),
    };
  }

  get top(): number {
    return this.model.top || 1;
  }

  set top(value: number) {
    this.model.top = asRow(value);
  }

  get left(): number {
    return this.model.left || 1;
  }

  set left(value: number) {
    this.model.left = asCol(value);
  }

  get bottom(): number {
    return this.model.bottom || 1;
  }

  set bottom(value: number) {
    this.model.bottom = asRow(value);
  }

  get right(): number {
    return this.model.right || 1;
  }

  set right(value: number) {
    this.model.right = asCol(value);
  }

  get sheetName(): string | undefined {
    return this.model.sheetName;
  }

  set sheetName(name: string | undefined) {
    this.model.sheetName = name;
  }

  /**
   * The sheet as the range writes it before an address: nothing where
   * there is none, and quoted unless the name is letters and digits
   * alone. That is ExcelJS's rule, and it is not a formula's — `it's`
   * comes back as `'it's'`, with the quote inside left as it is.
   */
  private get written(): string {
    const name = this.model.sheetName;
    if (!name) return '';
    return /^[a-zA-Z0-9]*$/.test(name) ? `${name}!` : `'${name}'!`;
  }

  /** The top-left cell (`B2`). */
  get tl(): string {
    return `${columnName(this.left)}${this.top}`;
  }

  /** The top-left cell, written absolute (`$B$2`). */
  get $t$l(): string {
    return `$${columnName(this.left)}$${this.top}`;
  }

  /** The bottom-right cell (`D5`). */
  get br(): string {
    return `${columnName(this.right)}${this.bottom}`;
  }

  /** The bottom-right cell, written absolute (`$D$5`). */
  get $b$r(): string {
    return `$${columnName(this.right)}$${this.bottom}`;
  }

  get range(): string {
    return `${this.written}${this.tl}:${this.br}`;
  }

  /** The range, written absolute (`'S'!$B$2:$D$5`). */
  get $range(): string {
    return `${this.written}${this.$t$l}:${this.$b$r}`;
  }

  /** The range, written as one cell where that is all it is. */
  get shortRange(): string {
    return this.count > 1 ? this.range : `${this.written}${this.tl}`;
  }

  /** The same, written absolute. */
  get $shortRange(): string {
    return this.count > 1 ? this.$range : `${this.written}${this.$t$l}`;
  }

  /** How many cells it covers. */
  get count(): number {
    return (this.bottom - this.top + 1) * (this.right - this.left + 1);
  }

  toString(): string {
    return this.range;
  }

  /**
   * Grows the range to take these edges in. Each edge is weighed against
   * its own — a `left` further right does not move the left edge — and
   * an empty range takes all four as they are.
   */
  expand(top: number, left: number, bottom: number, right: number): void {
    // All four are weighed before any is written, so a range turned
    // down is the range it was.
    asRow(top);
    asCol(left);
    asRow(bottom);
    asCol(right);
    // These four lines are ExcelJS's (MIT, see NOTICE).
    if (!this.model.top || top < this.top) this.top = top;
    if (!this.model.left || left < this.left) this.left = left;
    if (!this.model.bottom || bottom > this.bottom) this.bottom = bottom;
    if (!this.model.right || right > this.right) this.right = right;
  }

  /** Grows the range to take in the cells a row holds, if it holds any. */
  expandRow(row: RowLike | null | undefined): void {
    const held = row?.dimensions;
    if (row && held) this.expand(row.number, held.min, row.number, held.max);
  }

  /**
   * Grows the range to take a cell in. A sheet named in the address is
   * read and dropped, as ExcelJS drops it: only the cell counts.
   */
  expandToAddress(address: string): void {
    const cell = cellOf(address);
    this.expand(cell.row, cell.col, cell.row, cell.col);
  }

  /**
   * Whether the two ranges share a cell. Ranges on sheets named
   * differently never do; a range with no sheet name is on any of them.
   */
  intersects(other: RangeLike): boolean {
    // The other range is read as it is handed over, not made into a
    // `Range` first: a `Range` answers `1` for an edge of the empty
    // range and a bare model answers `0`, so the empty range meets
    // `A1` as a range and misses it as a model. That is ExcelJS's own
    // answer to both (4.4.0 measured, 2026-12-06).
    if (other.sheetName && this.sheetName && other.sheetName !== this.sheetName)
      return false;
    return (
      other.bottom >= this.top &&
      other.top <= this.bottom &&
      other.right >= this.left &&
      other.left <= this.right
    );
  }

  /** Whether the cell at this address is in the range. */
  contains(address: string): boolean {
    const cell = cellOf(address);
    return this.containsEx({ ...cell, sheetName: sheetOf(address) });
  }

  /** The same, from a cell already taken apart. */
  containsEx(address: AddressLike): boolean {
    if (
      address.sheetName &&
      this.sheetName &&
      address.sheetName !== this.sheetName
    )
      return false;
    const { row, col } = address;
    if (row === undefined || col === undefined) return false;
    return (
      row >= this.top &&
      row <= this.bottom &&
      col >= this.left &&
      col <= this.right
    );
  }

  /** Every cell of the range, column by column, as ExcelJS walks them. */
  forEachAddress(
    each: (address: string, row: number, col: number) => void,
  ): void {
    for (let col = this.left; col <= this.right; col++)
      for (let row = this.top; row <= this.bottom; row++)
        each(`${columnName(col)}${row}`, row, col);
  }
}

/** One cell of an address, with the sheet name left aside. */
function cellOf(address: string): { row: number; col: number } {
  const read = decodeRange(address);
  // A cell read whole has both numbers, so the row says it for the two.
  if (read?.row === undefined)
    throw new XcellError(`invalid address: ${describe(address)}`);
  return { row: read.row, col: read.col! };
}

/** The sheet an address names, if it names one. */
function sheetOf(address: string): string | undefined {
  return decodeRange(address)?.sheetName;
}

function asAddress(value: unknown): string {
  if (typeof value !== 'string')
    throw new XcellError(`invalid address: ${describe(value)}`);
  return value;
}

/**
 * One edge of a range: a whole number inside the sheet, or `0`, which
 * is how the empty range holds all four. ExcelJS takes any number at
 * all here and writes `A1:A1048577` or `NaN:B3` out of it
 * (apps/docs/migration.md).
 */
function asEdge(value: unknown, what: string, most: number): number {
  if (
    typeof value !== 'number' ||
    !Number.isInteger(value) ||
    value < 0 ||
    value > most
  )
    throw new XcellError(`invalid ${what} number: ${describe(value)}`);
  return value;
}

function asRow(value: unknown): number {
  return asEdge(value, 'row', MAX_ROWS);
}

function asCol(value: unknown): number {
  return asEdge(value, 'column', MAX_COLUMNS);
}

function asSheetName(value: unknown): string | undefined {
  if (value === undefined || typeof value === 'string') return value;
  throw new XcellError(`invalid sheet name: ${describe(value)}`);
}

function describe(value: unknown): string {
  return typeof value === 'string'
    ? value
    : (JSON.stringify(value) ?? 'undefined');
}
