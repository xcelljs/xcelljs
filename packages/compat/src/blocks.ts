/**
 * The rectangles a set of cells makes. Both the places compat has to
 * say "these cells" as ranges — a defined name's formula and a data
 * validation's `sqref` — grow them the same way, which is ExcelJS's own
 * (`lib/doc/defined-names.js`, MIT): take each cell in turn, grow it
 * down as far as it goes, then sideways while every row of the new
 * column is in the set.
 */

/** A rectangle of cells, by its corners. */
export interface Block {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** The columns of a set of cells, by row. */
export type CellRows = ReadonlyMap<number, ReadonlySet<number>>;

/**
 * The rectangles those cells make, in reading order. The set is read,
 * never changed: the cells taken are struck off a copy.
 */
export function blocksOf(rows: CellRows): Block[] {
  const blocks: Block[] = [];
  const left = new Map<number, Set<number>>();
  for (const [row, columns] of rows)
    if (columns.size > 0) left.set(row, new Set(columns));
  const has = (row: number, col: number): boolean =>
    left.get(row)?.has(col) ?? false;
  for (const row of [...left.keys()].sort((a, b) => a - b))
    for (const col of [...left.get(row)!].sort((a, b) => a - b)) {
      if (!has(row, col)) continue;
      // Rows and columns are walked in order and every cell taken is
      // struck off, so nothing above or to the left of this one is
      // left to grow into: the block only grows down and right.
      const top = row;
      let bottom = row;
      while (has(bottom + 1, col)) bottom++;
      const whole = (column: number): boolean => {
        for (let y = top; y <= bottom; y++) if (!has(y, column)) return false;
        return true;
      };
      const first = col;
      let last = col;
      while (whole(last + 1)) last++;
      for (let y = top; y <= bottom; y++)
        for (let x = first; x <= last; x++) left.get(y)!.delete(x);
      blocks.push({ top, left: first, bottom, right: last });
    }
  return blocks;
}
