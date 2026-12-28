import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { toFilterRange } from './merge';

describe('the options a sheet may be protected with', () => {
  it('are the ones ExcelJS’s README names', async () => {
    const ws = new Workbook().addWorksheet('S');
    // Every name in the README's table, all at once.
    await ws.protect('p', {
      selectLockedCells: false,
      selectUnlockedCells: false,
      formatCells: true,
      formatColumns: true,
      formatRows: true,
      insertRows: true,
      insertColumns: true,
      insertHyperlinks: true,
      deleteRows: true,
      deleteColumns: true,
      sort: true,
      autoFilter: true,
      pivotTables: true,
      spinCount: 10,
    });
    expect(ws.core.protection).toMatchObject({
      selectLockedCells: false,
      formatCells: true,
      pivotTables: true,
      hasPassword: true,
    });
  });
});

describe('a filtered range', () => {
  it('reads the corners ExcelJS takes', () => {
    const square = { top: 3, left: 1, bottom: 5, right: 12 };
    expect(
      toFilterRange({
        from: { row: 3, column: 1 },
        to: { row: 5, column: 12 },
      }),
    ).toEqual(square);
    expect(toFilterRange({ from: 'A3', to: { row: 5, column: 12 } })).toEqual(
      square,
    );
    expect(toFilterRange({ from: { row: 5, column: 12 }, to: 'A3' })).toEqual(
      square,
    );
    expect(toFilterRange({ from: 'A3', to: 'L5' })).toEqual(square);
  });
});
