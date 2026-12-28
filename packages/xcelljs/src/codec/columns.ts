import type { AxisEdit } from '../model/shift';
import type { XmlAttribute } from '../xml';
import type { Spelling } from './namespace';

import { MAX_COLUMNS } from '../model/address';
import { escapeAttribute } from '../xml';

export { FALLBACK_COLUMN_WIDTH } from '../model/units';

/** One `<col>` element: a column range and its other attributes, kept raw. */
export interface ColumnRange {
  readonly min: number;
  readonly max: number;
  /** Every attribute except `min` and `max`, in file order. */
  readonly attributes: readonly XmlAttribute[];
  /**
   * Which `<cols>` element it was read from. A worksheet may hold several
   * (CT_Worksheet allows it), each with namespace declarations of its own,
   * so each is rewritten from its own entries, and an entry never moves
   * from one to another.
   */
  readonly block: number;
}

/**
 * Markup inside `<cols>` that is not a `<col>`: an element of some other
 * namespace. Excel reads past it along with everything in it — one wrapping
 * a `<col>` of its own left that column at the default width, declared
 * `mc:Ignorable` or not (16.115, 2026-11-25) — so xcelljs keeps the text as
 * it was written and puts it back where it stood, between the same `<col>`
 * elements.
 */
export interface KeptMarkup {
  readonly raw: string;
  /** The `<cols>` element it was read from; see {@link ColumnRange.block}. */
  readonly block: number;
}

/** What `<cols>` is made of: `<col>` ranges and markup kept as it was. */
export type ColumnsEntry = ColumnRange | KeptMarkup;

function isRange(entry: ColumnsEntry): entry is ColumnRange {
  return !('raw' in entry);
}

function sameEntry(a: ColumnsEntry, b: ColumnsEntry): boolean {
  if (!isRange(a) || !isRange(b)) return a === b;
  return a.min === b.min && a.max === b.max;
}

/** Which `<cols>` element an entry belongs to; the only one by default. */
function blockOf(entry: ColumnsEntry | undefined): number {
  return entry?.block ?? 0;
}

/** The `<cols>` element a new range joins: the one its neighbour is in. */

/**
 * The `<cols>` element of a worksheet. Ranges read from the file are kept as
 * they are (never merged, overlaps never "fixed"); editing one column splits
 * the range that holds it into at most three, each keeping the original's
 * attributes. Markup that is not a `<col>` rides along
 * as {@link KeptMarkup}, in place.
 */
export class Columns {
  private list: ColumnsEntry[];
  private changed = false;

  constructor(entries: readonly ColumnsEntry[] = []) {
    this.list = [...entries];
  }

  /** The `<col>` ranges, in file order. */
  get ranges(): readonly ColumnRange[] {
    return this.list.filter(isRange);
  }

  /** Whether `<cols>` holds markup that is not a `<col>`. */
  get hasKept(): boolean {
    return this.list.some((entry) => !isRange(entry));
  }

  /**
   * Whether a `<cols>` element would be left holding kept markup and no
   * `<col>` at all, which is a schema violation Excel will not open.
   */
  private get stranded(): boolean {
    const blocks = new Map<number, boolean>();
    for (const entry of this.list) {
      const block = blockOf(entry);
      blocks.set(block, (blocks.get(block) ?? false) || isRange(entry));
    }
    return [...blocks.values()].includes(false);
  }

  get isModified(): boolean {
    return this.changed;
  }

  /** The first range holding `col`, as Excel resolves overlapping ranges. */
  find(col: number): ColumnRange | undefined {
    return this.list.find(
      (e): e is ColumnRange => isRange(e) && col >= e.min && col <= e.max,
    );
  }

  /**
   * Replaces column `col`'s attributes with `update(current)`. An empty result
   * removes the column's `<col>` entry. Returns `false`, changing nothing,
   * when that would leave kept markup alone in `<cols>`: an element with no
   * `<col>` is a schema violation that Excel will not open (16.115,
   * 2026-11-25).
   */
  update(
    col: number,
    update: (attributes: readonly XmlAttribute[]) => readonly XmlAttribute[],
  ): boolean {
    const index = this.list.findIndex(
      (e) => isRange(e) && col >= e.min && col <= e.max,
    );
    if (index === -1) {
      const attributes = update([]);
      if (attributes.length === 0) return true;
      const found = this.list.findIndex((e) => isRange(e) && e.min > col);
      const at = found === -1 ? this.list.length : found;
      this.list.splice(at, 0, {
        min: col,
        max: col,
        attributes,
        block: blockOf(this.list[at] ?? this.list.at(-1)),
      });
      this.changed = true;
      return true;
    }
    const range = this.list[index] as ColumnRange;
    const pieces: ColumnRange[] = [];
    if (range.min < col) pieces.push({ ...range, max: col - 1 });
    const attributes = update(range.attributes);
    if (attributes.length > 0)
      pieces.push({ min: col, max: col, attributes, block: range.block });
    if (range.max > col) pieces.push({ ...range, min: col + 1 });
    const was = this.list;
    this.list = [...was.slice(0, index), ...pieces, ...was.slice(index + 1)];
    // Only a range that disappears can strand the markup beside it.
    if (pieces.length === 0 && this.stranded) {
      this.list = was;
      return false;
    }
    this.changed = true;
    return true;
  }

  /**
   * Whether `shift(edit)` would leave a `<cols>` element holding kept markup
   * and no `<col>`.
   */
  wouldStrand(edit: AxisEdit): boolean {
    const copy = new Columns(this.list);
    copy.shift(edit);
    return copy.stranded;
  }

  /**
   * Moves the ranges as columns are inserted or deleted (a column edit;
   * `edit.axis` is `'col'`). A range the insert lands inside splits around
   * the new columns, which get no properties (Excel would copy the left
   * column's); one pushed past the last column stops there or goes. A
   * delete shrinks ranges and drops the ones it covers. Returns whether
   * anything changed.
   */
  shift(edit: AxisEdit): boolean {
    const { at, count } = edit;
    const next: ColumnsEntry[] = [];
    for (const range of this.list) {
      if (!isRange(range)) {
        next.push(range);
        continue;
      }
      const { min, max } = range;
      if (count > 0) {
        if (max < at) next.push(range);
        else {
          if (min < at) next.push({ ...range, max: at - 1 });
          const from = Math.max(min, at) + count;
          if (from <= MAX_COLUMNS)
            next.push({
              ...range,
              min: from,
              max: Math.min(max + count, MAX_COLUMNS),
            });
        }
        continue;
      }
      const n = -count;
      const last = at + n - 1;
      const lo = min < at ? min : min > last ? min - n : at;
      const hi = max > last ? max - n : max < at ? max : at - 1;
      if (lo <= hi) next.push({ ...range, min: lo, max: hi });
    }
    const changed =
      next.length !== this.list.length ||
      next.some((entry, i) => !sameEntry(entry, this.list[i]!));
    if (changed) {
      this.list = next;
      this.changed = true;
    }
    return changed;
  }

  /** What one `<cols>` element holds, in order: its `<col>`s and its markup. */
  body(ns: Spelling, block = 0): string {
    const q = (local: string) => ns.qualify(local);
    return this.list
      .filter((entry) => blockOf(entry) === block)
      .map((entry) =>
        isRange(entry)
          ? `<${q('col')} min="${entry.min}" max="${entry.max}"` +
            entry.attributes
              .map((a) => ` ${a.name}="${escapeAttribute(a.value)}"`)
              .join('') +
            '/>'
          : entry.raw,
      )
      .join('');
  }

  /** Whether a `<cols>` element still holds anything to write. */
  holds(block: number): boolean {
    return this.list.some((entry) => blockOf(entry) === block);
  }

  /** A new `<cols>` element, or `''` when there are no ranges (an empty `<cols>` is invalid). */
  serialize(ns: Spelling): string {
    if (this.ranges.length === 0) return '';
    return `<${ns.qualify('cols')}>${this.body(ns)}</${ns.qualify('cols')}>`;
  }
}
