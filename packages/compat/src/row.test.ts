import type { Cell } from './cell';

import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('Row', () => {
  it('says the first and last column of the row holding a value', () => {
    // ExcelJS 4.4.0 (2026-12-06): row 1 gave `{min: 1, max: 3}` with A1
    // and C1 filled, and a row holding nothing gave `null`.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getCell('C1').value = 3;
    expect(ws.getRow(1).dimensions).toEqual({ min: 1, max: 3 });
    ws.getRow(4).height = 30;
    expect(ws.getRow(4).dimensions).toBeNull();
  });

  it('reads a row as collapsed off the sheet, not out of the file', () => {
    // ExcelJS 4.4.0 (2026-12-06): with `outlineLevelRow` 1, a row in a
    // group one deep was collapsed and a row in none was not. It is the
    // sheet's level that decides, so raising it uncollapses the row
    // without the row changing.
    const ws = sheet();
    ws.properties.outlineLevelRow = 1;
    ws.getRow(1).outlineLevel = 1;
    expect([ws.getRow(1).collapsed, ws.getRow(3).collapsed]).toEqual([
      true,
      false,
    ]);
    ws.properties.outlineLevelRow = 2;
    expect(ws.getRow(1).collapsed).toBe(false);
  });

  it('gives a sparse array of values, as ExcelJS does', () => {
    // ExcelJS 4.4.0 gave `[null, 1, "a"]` for this row (2026-11-26): index 0
    // is never a column, so it is always a hole.
    const ws = sheet();
    const row = ws.getRow(2);
    row.values = [1, 'a'];
    expect(row.values).toEqual([undefined, 1, 'a']);
    expect(row.number).toBe(2);
    expect(row.worksheet).toBe(ws);
  });

  it('fills from column A or from the index, by what the array holds', () => {
    const ws = sheet();
    // An array with an index 0 is contiguous and starts at column A.
    ws.getRow(1).values = ['a', 'b'];
    expect(ws.getCell('A1').value).toBe('a');
    expect(ws.getCell('B1').value).toBe('b');
    // One without it carries its own column numbers.
    const sparse: (string | undefined)[] = [];
    sparse[2] = 'c';
    ws.getRow(2).values = sparse;
    expect(ws.getCell('B2').value).toBe('c');
    expect(ws.getCell('A2').value).toBeNull();
  });

  it('clears what the row held before, and takes nothing for nothing', () => {
    const ws = sheet();
    ws.getRow(1).values = ['a', 'b', 'c'];
    ws.getRow(1).values = ['x'];
    expect(ws.getRow(1).values).toEqual([undefined, 'x']);
    ws.getRow(1).values = null;
    expect(ws.getRow(1).values).toEqual([]);
    ws.getRow(1).values = undefined;
    expect(ws.getRow(1).values).toEqual([]);
  });

  it('writes an object by the keys the columns define', () => {
    const ws = sheet();
    ws.columns = [
      { header: 'Id', key: 'id' },
      { header: 'Name', key: 'name' },
    ];
    ws.getRow(2).values = { name: 'a', nope: 'ignored' };
    expect(ws.getRow(2).values).toEqual([undefined, undefined, 'a']);
  });

  it('counts and walks its cells', () => {
    const ws = sheet();
    ws.getRow(1).values = ['a', undefined, 'c'];
    const row = ws.getRow(1);
    expect([row.cellCount, row.actualCellCount, row.hasValues]).toEqual([
      3,
      2,
      true,
    ]);
    const seen: [number, unknown][] = [];
    row.eachCell((cell: Cell, col: number) => seen.push([col, cell.value]));
    expect(seen).toEqual([
      [1, 'a'],
      [3, 'c'],
    ]);
    const all: number[] = [];
    row.eachCell({ includeEmpty: true }, (_cell, col) => all.push(col));
    expect(all).toEqual([1, 2, 3]);
    expect(ws.getRow(9).hasValues).toBe(false);
    expect(ws.getRow(9).cellCount).toBe(0);
  });

  it('gets a cell by number, letter or key', () => {
    const ws = sheet();
    ws.columns = [{ key: 'id' }, { key: 'name' }];
    ws.getRow(1).values = ['a', 'b'];
    expect(ws.getRow(1).getCell(2).value).toBe('b');
    expect(ws.getRow(1).getCell('A').value).toBe('a');
    expect(ws.getRow(1).getCell('name').value).toBe('b');
  });

  it('carries the row properties the file holds', () => {
    const row = sheet().getRow(3);
    expect([row.height, row.hidden, row.outlineLevel]).toEqual([
      undefined,
      false,
      0,
    ]);
    row.height = 24;
    row.hidden = true;
    row.outlineLevel = 2;
    expect([row.height, row.hidden, row.outlineLevel]).toEqual([24, true, 2]);
    row.outlineLevel = undefined; // none, as in ExcelJS
    expect(row.outlineLevel).toBe(0);
    row.height = undefined;
    expect(row.height).toBeUndefined();
  });
});

describe('the cells a row holds', () => {
  it('finds one where it has it, and nothing where it has none', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('B2').value = 'x';
    const row = ws.getRow(2);
    expect(row.findCell(2)?.value).toBe('x');
    expect(row.findCell(5)).toBeUndefined();
    expect(ws.getRow(9).findCell(2)).toBeUndefined();
    // A column key names a column here, as it does for `getCell`.
    // ExcelJS reads the argument as a column number alone, so a key
    // finds nothing there (4.4.0 measured, 2026-12-14).
    ws.columns = [{ key: 'id' }, { key: 'name' }];
    expect(row.findCell('name')?.value).toBe('x');
    expect(row.findCell('id')).toBeUndefined();
    // A cell a merge covers is one the row holds.
    ws.mergeCells('C2:D2');
    expect(row.findCell(4)?.address).toBe('D2');
  });
});
