import type { CellRange } from '../model/address';

/**
 * The overlap index is a set of grids. Grid (r, c) has buckets of
 * 16·2^r rows by 8·2^c columns, and each range goes into the grid whose
 * buckets are just large enough for it, so it touches at most 2×2 buckets.
 * Indexed items (merges, data validations) do not overlap, and every range
 * above the first level is more than half a bucket long on that axis, so a
 * bucket holds only a few of them whatever their sizes.
 */
const ROW_SHIFT = 4;
const COL_SHIFT = 3;
/**
 * Bucket column indexes stay below this. Columns are 1-based, so XFD
 * (16,384) falls in bucket 16,384 / 8 = 2,048: the bound must exceed it.
 */
const COL_KEYS = 1 << (15 - COL_SHIFT);

/** Something indexed by its range. */
export interface Ranged {
  readonly range: CellRange;
}

/**
 * Finds items overlapping a range, near constant time per query when items
 * do not overlap each other (merges, data validations): see the grids
 * above. Items that do overlap (as read from a file) are still found, at
 * worst more slowly.
 */
export class RangeIndex<T extends Ranged> {
  /** Grids by `r * 32 + c`. */
  private readonly grids = new Map<number, Grid<T>>();

  add(item: T): void {
    const { grid: id, keys } = placementOf(item.range);
    let grid = this.grids.get(id);
    if (!grid) this.grids.set(id, (grid = new Grid(id)));
    for (const key of keys) grid.add(key, item);
  }

  remove(item: T): void {
    const { grid: id, keys } = placementOf(item.range);
    const grid = this.grids.get(id)!;
    for (const key of keys) grid.remove(key, item);
    if (grid.buckets.size === 0) this.grids.delete(id);
  }

  /** An item overlapping `range`, if any. */
  overlapping(range: CellRange): T | undefined {
    for (const grid of this.grids.values()) {
      const hit = grid.overlapping(range);
      if (hit) return hit;
    }
    return undefined;
  }

  /** An item with exactly this range, if any. */
  exact(range: CellRange): T | undefined {
    // An exact match lives in the grid and buckets `range` itself belongs to.
    const { grid: id, keys } = placementOf(range);
    for (const item of this.grids.get(id)?.buckets.get(keys[0]!) ?? [])
      if (same(item.range, range)) return item;
    return undefined;
  }

  /** Whether nothing is indexed (every grid is dropped once empty). */
  get isEmpty(): boolean {
    return this.grids.size === 0;
  }
}

/** Levels of the per-grid summary: level L counts buckets in blocks of 8^L × 8^L. */
const SUMMARY_LEVELS = 6;

/**
 * One grid of the index: buckets of merges, plus counts of non-empty buckets
 * in blocks of 8×8, 64×64, … buckets. An overlap search walks down from the
 * largest blocks, skipping empty ones, and stops at the first block that lies
 * inside the range and holds anything. So a large range costs about its
 * outline, not its area or the number of merges.
 */
class Grid<T extends Ranged> {
  readonly buckets = new Map<number, Set<T>>();
  private readonly counts: Map<number, number>[] = [];
  private readonly rowShift: number;
  private readonly colShift: number;

  constructor(id: number) {
    this.rowShift = ROW_SHIFT + (id >> 5);
    this.colShift = COL_SHIFT + (id & 31);
    for (let level = 0; level <= SUMMARY_LEVELS; level++)
      this.counts.push(new Map());
  }

  add(key: number, item: T): void {
    let bucket = this.buckets.get(key);
    if (!bucket) {
      this.buckets.set(key, (bucket = new Set()));
      this.count(key, 1);
    }
    bucket.add(item);
  }

  remove(key: number, item: T): void {
    const bucket = this.buckets.get(key)!;
    bucket.delete(item);
    if (bucket.size > 0) return;
    this.buckets.delete(key);
    this.count(key, -1);
  }

  /** An item in this grid overlapping `range`, if any. */
  overlapping(range: CellRange): T | undefined {
    const query = {
      top: range.top >> this.rowShift,
      bottom: range.bottom >> this.rowShift,
      left: range.left >> this.colShift,
      right: range.right >> this.colShift,
    };
    const shift = 3 * SUMMARY_LEVELS;
    for (let r = query.top >> shift; r <= query.bottom >> shift; r++)
      for (let c = query.left >> shift; c <= query.right >> shift; c++) {
        const hit = this.search(SUMMARY_LEVELS, r, c, query, range);
        if (hit) return hit;
      }
    return undefined;
  }

  private search(
    level: number,
    r: number,
    c: number,
    query: CellRange,
    range: CellRange,
  ): T | undefined {
    if (level === 0) {
      for (const item of this.buckets.get(r * COL_KEYS + c) ?? [])
        if (overlaps(item.range, range)) return item;
      return undefined;
    }
    if (!this.counts[level]!.get(r * COL_KEYS + c)) return undefined;
    const span = 3 * level;
    // A block strictly inside the query's buckets lies inside `range`, so
    // any item in it overlaps.
    if (
      r << span > query.top &&
      ((r + 1) << span) - 1 < query.bottom &&
      c << span > query.left &&
      ((c + 1) << span) - 1 < query.right
    )
      return this.any(level, r, c);
    const below = 3 * (level - 1);
    const rowFrom = Math.max(r << 3, query.top >> below);
    const rowTo = Math.min((r << 3) + 7, query.bottom >> below);
    const colFrom = Math.max(c << 3, query.left >> below);
    const colTo = Math.min((c << 3) + 7, query.right >> below);
    for (let rr = rowFrom; rr <= rowTo; rr++)
      for (let cc = colFrom; cc <= colTo; cc++) {
        const hit = this.search(level - 1, rr, cc, query, range);
        if (hit) return hit;
      }
    return undefined;
  }

  /** Some item in a non-empty block. */
  private any(level: number, r: number, c: number): T {
    for (let l = level; l > 0; l--) {
      found: for (let rr = r << 3; rr < (r << 3) + 8; rr++)
        for (let cc = c << 3; cc < (c << 3) + 8; cc++)
          if (
            l === 1
              ? this.buckets.has(rr * COL_KEYS + cc)
              : this.counts[l - 1]!.get(rr * COL_KEYS + cc)
          ) {
            r = rr;
            c = cc;
            break found;
          }
    }
    return this.buckets
      .get(r * COL_KEYS + c)!
      .values()
      .next().value!;
  }

  /** Keeps the block counts in step with a bucket coming or going. */
  private count(key: number, delta: number): void {
    const row = Math.floor(key / COL_KEYS);
    const col = key % COL_KEYS;
    for (let level = 1; level <= SUMMARY_LEVELS; level++) {
      const span = 3 * level;
      const block = (row >> span) * COL_KEYS + (col >> span);
      const counts = this.counts[level]!;
      const next = (counts.get(block) ?? 0) + delta;
      if (next === 0) counts.delete(block);
      else counts.set(block, next);
    }
  }
}

/** The grid a range belongs to, and the (at most four) bucket keys it covers there. */
function placementOf(range: CellRange): { grid: number; keys: number[] } {
  const r = levelFor(range.bottom - range.top + 1, ROW_SHIFT);
  const c = levelFor(range.right - range.left + 1, COL_SHIFT);
  const rows = ROW_SHIFT + r;
  const cols = COL_SHIFT + c;
  const keys = [];
  for (let row = range.top >> rows; row <= range.bottom >> rows; row++)
    for (let col = range.left >> cols; col <= range.right >> cols; col++)
      keys.push(row * COL_KEYS + col);
  return { grid: r * 32 + c, keys };
}

/** The smallest level whose buckets (2^(shift + level)) are at least `span` long. */
function levelFor(span: number, shift: number): number {
  let level = 0;
  while (1 << (shift + level) < span) level++;
  return level;
}

function overlaps(a: CellRange, b: CellRange): boolean {
  return (
    a.top <= b.bottom &&
    b.top <= a.bottom &&
    a.left <= b.right &&
    b.left <= a.right
  );
}

export function same(a: CellRange, b: CellRange): boolean {
  return (
    a.top === b.top &&
    a.left === b.left &&
    a.bottom === b.bottom &&
    a.right === b.right
  );
}
