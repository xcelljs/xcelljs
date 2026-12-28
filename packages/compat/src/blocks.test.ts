import { describe, expect, it } from 'vitest';

import { blocksOf } from './blocks';

function rows(cells: readonly [number, number][]): Map<number, Set<number>> {
  const map = new Map<number, Set<number>>();
  for (const [row, col] of cells) {
    const columns = map.get(row) ?? new Set<number>();
    map.set(row, columns);
    columns.add(col);
  }
  return map;
}

describe('the blocks a set of cells makes', () => {
  it('grows each block down and then sideways', () => {
    // B2:C3 whole, so one block.
    expect(
      blocksOf(
        rows([
          [2, 2],
          [2, 3],
          [3, 2],
          [3, 3],
        ]),
      ),
    ).toEqual([{ top: 2, left: 2, bottom: 3, right: 3 }]);
    // An L is the tall side and then the rest, as ExcelJS splits one.
    expect(
      blocksOf(
        rows([
          [1, 1],
          [2, 1],
          [3, 1],
          [3, 2],
        ]),
      ),
    ).toEqual([
      { top: 1, left: 1, bottom: 3, right: 1 },
      { top: 3, left: 2, bottom: 3, right: 2 },
    ]);
  });

  it('says nothing for no cells, and reads the set without changing it', () => {
    expect(blocksOf(new Map())).toEqual([]);
    // A row left empty is no row at all.
    const held = rows([[1, 1]]);
    held.set(2, new Set());
    expect(blocksOf(held)).toEqual([{ top: 1, left: 1, bottom: 1, right: 1 }]);
    expect([...held.get(1)!]).toEqual([1]);
  });
});
