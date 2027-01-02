import { describe, expect, it } from 'vitest';

import { DEFAULT_COLUMN_WIDTH } from './column';
import { Workbook } from './workbook';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('Column', () => {
  it('counts a header row even where the column has no header', () => {
    // ExcelJS 4.4.0 (2026-12-06): a column with no header gave
    // `headers` `[null]` and `headerCount` 1, since it wraps the missing
    // header in a list of its own; two headers gave 2. compat says
    // `undefined` where ExcelJS says `null` for a header it does not
    // have, as its `header` has all along.
    const ws = sheet();
    const column = ws.getColumn(4);
    expect([column.headers, column.headerCount]).toEqual([[undefined], 1]);
    column.header = ['a', 'b'];
    expect(column.headerCount).toBe(2);
  });

  it('is default until the file would draw it differently', () => {
    // ExcelJS 4.4.0 (2026-12-06): the default width itself is no width of
    // the column's own, so `width = 9` stayed default — ExcelJS wrote no
    // `<cols>` for it at all. A format, a hidden flag and a group each
    // ended it; a header did not, since it is not in the `<col>` element.
    const ws = sheet();
    expect(ws.getColumn(1).isDefault).toBe(true);
    ws.getColumn(1).width = DEFAULT_COLUMN_WIDTH;
    expect(ws.getColumn(1).isDefault).toBe(true);
    ws.getColumn(1).header = 'a';
    expect(ws.getColumn(1).isDefault).toBe(true);
    ws.getColumn(2).width = 20;
    ws.getColumn(3).numFmt = '0.00';
    ws.getColumn(4).hidden = true;
    ws.getColumn(5).outlineLevel = undefined; // none, as in ExcelJS
    expect(ws.getColumn(5).outlineLevel).toBe(0);
    ws.getColumn(5).outlineLevel = 2;
    expect([2, 3, 4, 5].map((c) => ws.getColumn(c).isDefault)).toEqual([
      false,
      false,
      false,
      false,
    ]);
  });

  it('matches another column by what the file would draw', () => {
    // ExcelJS 4.4.0 (2026-12-06): a column carrying only headers matched
    // an untouched one, and a width ended the match.
    const ws = sheet();
    ws.getColumn(4).header = ['a', 'b'];
    expect(ws.getColumn(4).equivalentTo(ws.getColumn(5))).toBe(true);
    ws.getColumn(5).width = 10;
    expect(ws.getColumn(4).equivalentTo(ws.getColumn(5))).toBe(false);
    ws.getColumn(4).width = 10;
    expect(ws.getColumn(4).equivalentTo(ws.getColumn(5))).toBe(true);
    ws.getColumn(4).numFmt = '0.00';
    expect(ws.getColumn(4).equivalentTo(ws.getColumn(5))).toBe(false);
  });

  it('reads a column as collapsed off the sheet, not out of the file', () => {
    // ExcelJS 4.4.0 (2026-12-06): with `outlineLevelCol` 1, a column in a
    // group one deep was collapsed and a column in none was not.
    const ws = sheet();
    ws.properties.outlineLevelCol = 1;
    ws.getColumn(1).outlineLevel = 1;
    expect([ws.getColumn(1).collapsed, ws.getColumn(2).collapsed]).toEqual([
      true,
      false,
    ]);
    ws.properties.outlineLevelCol = 2;
    expect(ws.getColumn(1).collapsed).toBe(false);
  });

  it('takes no definition from being asked about one', () => {
    // `ws.columns` runs to the last column that has a definition, so a
    // getter that made one would stretch it: before 2026-12-06 `header`
    // and `key` read through `columnDefinition`, which makes one, and
    // asking column 50 for its header took `columns.length` to 50.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    expect(ws.columns.length).toBe(1);
    expect([ws.getColumn(50).header, ws.getColumn(60).key]).toEqual([
      undefined,
      undefined,
    ]);
    expect([ws.getColumn(50).headerCount, ws.getColumn(50).isDefault]).toEqual([
      1,
      true,
    ]);
    expect(ws.columns.length).toBe(1);
  });

  it('tells where it is', () => {
    const ws = sheet();
    const column = ws.getColumn(28);
    expect([column.number, column.letter]).toEqual([28, 'AB']);
    expect(column.worksheet).toBe(ws);
  });

  it('writes the width ExcelJS writes', () => {
    // ExcelJS 4.4.0 gave widths [10, 9] for these two definitions
    // (2026-11-26): a column defined without one takes ExcelJS's default.
    const ws = sheet();
    ws.columns = [{ width: 10 }, {}];
    expect(ws.columns.map((c) => c.width)).toEqual([10, DEFAULT_COLUMN_WIDTH]);
    expect(ws.getColumn(1).isCustomWidth).toBe(true);
    expect(ws.getColumn(2).isCustomWidth).toBe(false);
    ws.getColumn(1).width = undefined;
    expect(ws.getColumn(1).width).toBeUndefined();
    expect(ws.getColumn(1).isCustomWidth).toBe(false);
  });

  it('writes a header into the first rows', () => {
    const ws = sheet();
    ws.getColumn(2).header = 'Name';
    expect(ws.getCell('B1').value).toBe('Name');
    expect(ws.getColumn(2).header).toBe('Name');
    expect(ws.getColumn(2).headers).toEqual(['Name']);
    ws.getColumn(3).header = ['One', 'Two'];
    expect([ws.getCell('C1').value, ws.getCell('C2').value]).toEqual([
      'One',
      'Two',
    ]);
    expect(ws.getColumn(3).headers).toEqual(['One', 'Two']);
    ws.getColumn(3).header = undefined;
    expect(ws.getColumn(3).header).toBeUndefined();
    expect(ws.getColumn(3).headers).toEqual([undefined]);
    // Taking the header off leaves the text it wrote, as in ExcelJS.
    expect(ws.getCell('C1').value).toBe('One');
  });

  it('keeps a key that names the column', () => {
    const ws = sheet();
    ws.getColumn(2).key = 'name';
    expect(ws.getColumn('name').number).toBe(2);
    expect(ws.getColumn(2).key).toBe('name');
    ws.getColumn(2).key = 'label';
    expect(ws.getColumnKey('name')).toBeUndefined();
    expect(ws.getColumnKey('label')?.number).toBe(2);
    ws.getColumn(2).key = undefined;
    expect(ws.getColumnKey('label')).toBeUndefined();
  });

  it('carries the column properties the file holds', () => {
    const column = sheet().getColumn(1);
    expect([column.hidden, column.outlineLevel]).toEqual([false, 0]);
    column.hidden = true;
    column.outlineLevel = 1;
    expect([column.hidden, column.outlineLevel]).toEqual([true, 1]);
  });

  it('fills the column, and takes nothing for nothing', () => {
    const ws = sheet();
    // ExcelJS 4.4.0 put [1,2,3,4,5] in F1:F5 for this (2026-11-26).
    ws.getColumn(6).values = [1, 2, 3, 4, 5];
    expect([ws.getCell('F1').value, ws.getCell('F5').value]).toEqual([1, 5]);
    const sparse: (number | undefined)[] = [];
    sparse[2] = 7;
    ws.getColumn(7).values = sparse;
    expect(ws.getCell('G2').value).toBe(7);
    ws.getColumn(6).values = null;
    ws.getColumn(6).values = undefined;
    expect(ws.getCell('F1').value).toBe(1);
  });

  it('gives its values and walks its cells', () => {
    const ws = sheet();
    ws.getCell('B1').value = 'a';
    // A row that holds something, but nothing in this column.
    ws.getCell('A2').value = 'elsewhere';
    ws.getCell('B3').value = 'c';
    const column = ws.getColumn(2);
    expect(column.values).toEqual([undefined, 'a', undefined, 'c']);
    const seen: [number, unknown][] = [];
    column.eachCell((cell, row) => seen.push([row, cell.value]));
    // The row holds something, so its cell is handed over, empty or not
    // (ExcelJS 4.4.0, 2027-01-02).
    expect(seen).toEqual([
      [1, 'a'],
      [2, null],
      [3, 'c'],
    ]);
    const all: number[] = [];
    column.eachCell({ includeEmpty: true }, (_cell, row) => all.push(row));
    expect(all).toEqual([1, 2, 3]);
  });
});
