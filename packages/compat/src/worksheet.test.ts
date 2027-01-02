import type { Row } from './row';

import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';
import { rowOf } from './worksheet';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('Worksheet', () => {
  it('fills a range with one formula the cells share', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.fillFormula('B2:C3', 'A1', [1, 2, 3, 4]);
    expect(ws.getCell('B2').value).toEqual({
      formula: 'A1',
      result: 1,
      shareType: 'shared',
      ref: 'B2:C3',
    });
    expect(ws.getCell('C3').value).toEqual({
      sharedFormula: 'B2',
      result: 4,
    });
    // ExcelJS reads the results row by row, calling a function with the
    // row and the column of each cell (4.4.0 measured, 2026-12-11).
    const seen: string[] = [];
    const other = new Workbook().addWorksheet('S');
    other.fillFormula('B2:C3', 'A1', (row, column) => {
      seen.push(`${row},${column}`);
      return row * 10 + column;
    });
    expect(seen).toEqual(['2,2', '2,3', '3,2', '3,3']);
    expect(other.getCell('C2').value).toEqual({
      sharedFormula: 'B2',
      result: 23,
    });
    // A list shorter than the range leaves the rest without a cached
    // value, and a longer one has its tail ignored, as ExcelJS does.
    const short = new Workbook().addWorksheet('S');
    short.fillFormula('A1:A3', 'B1+1', [7]);
    expect(short.getCell('A1').value).toMatchObject({
      formula: 'B1+1',
      result: 7,
    });
    expect(short.getCell('A3').value).toEqual({ sharedFormula: 'A1' });
    const long = new Workbook().addWorksheet('S');
    long.fillFormula('A1:A2', 'B1+1', [1, 2, 3, 4]);
    expect(long.getCell('A2').value).toEqual({
      sharedFormula: 'A1',
      result: 2,
    });
    // With no results at all, Excel works them out when it opens the file.
    const bare = new Workbook().addWorksheet('S');
    bare.fillFormula('A1:A2', 'B1+1');
    expect(bare.getCell('A1').formula).toBe('B1+1');
    expect(bare.getCell('A1').result).toBeUndefined();
    expect(bare.getCell('A2').value).toEqual({ sharedFormula: 'A1' });
    // One cell is a group of one: the cell holds the text and no other
    // reads it.
    const one = new Workbook().addWorksheet('S');
    one.fillFormula('A1', 'B1+1', [3]);
    expect(one.getCell('A1').value).toEqual({
      formula: 'B1+1',
      result: 3,
      shareType: 'shared',
      ref: 'A1',
    });
  });

  it('writes nothing where a cell of the fill is refused', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = { text: 'site', hyperlink: 'https://e.com' };
    // `XFD1` read one column to the right is off the sheet.
    expect(() => ws.fillFormula('B1:C1', 'XFD1')).toThrow(
      /would point off the sheet/,
    );
    const link = { text: 'site', hyperlink: 'https://e.com' };
    expect(ws.getCell('B1').value).toEqual(link);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('B1').value).toEqual(link);
    // The same for a cell asking to read one.
    ws.getCell('D1').value = { formula: 'XFD1' };
    ws.getCell('E1').value = 'kept';
    expect(() => {
      ws.getCell('E1').value = { sharedFormula: 'D1' };
    }).toThrow(/would point off the sheet/);
    expect(ws.getCell('D1').value).toEqual({ formula: 'XFD1' });
    expect(ws.getCell('E1').value).toBe('kept');
  });

  it('empties the cells an array formula fills that have no result', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('C1').value = 'old';
    // ExcelJS writes the result into every cell the formula covers, which
    // empties one where the results run out (4.4.0 measured, 2026-12-11).
    ws.fillFormula('B1:C1', 'A1', [1], 'array');
    expect(ws.getCell('C1').value).toBeNull();
  });

  it('writes a row that reads a formula from a row above it', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = { formula: 'A1*2' };
    // The row is written on a sheet of its own first, to see whether it
    // can be written at all; the cell it reads has to be there too.
    ws.insertRow(2, [undefined, { sharedFormula: 'B1', result: 9 }]);
    expect(ws.getCell('B2').value).toEqual({
      sharedFormula: 'B1',
      result: 9,
    });
    expect(ws.getCell('B2').formula).toBe('A2*2');
    // A cell with no formula in it is nothing to read, and the row is
    // turned down before anything moves.
    expect(() => {
      ws.insertRow(2, [undefined, { sharedFormula: 'Z1' }]);
    }).toThrow(/Z1 holds no formula to share/);
    expect(ws.getCell('B3').value).toBeNull();
  });

  it('takes the results a list of rows gives, as ExcelJS reads them', () => {
    const ws = new Workbook().addWorksheet('S');
    // ExcelJS takes a result per cell or a row of results per row of the
    // range (4.4.0 measured, 2026-12-11).
    ws.fillFormula('B1:C2', 'A1', [
      [1, 2],
      [3, 4],
    ]);
    expect(ws.getCell('C2').value).toEqual({ sharedFormula: 'B1', result: 4 });
    expect(ws.getCell('B2').value).toEqual({ sharedFormula: 'B1', result: 3 });
  });

  it('fills a range with an array formula where it is asked to', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.fillFormula('A2:B3', 'A1', [1, 1, 1, 1], 'array');
    expect(ws.getCell('A2').value).toEqual({
      formula: 'A1',
      shareType: 'array',
      ref: 'A2:B3',
      result: 1,
    });
    // The cells it fills hold the values Excel last computed there, and
    // no formula of their own — the same cells ExcelJS writes (4.4.0
    // measured, 2026-12-11).
    expect(ws.getCell('B3').value).toBe(1);
    expect(ws.getCell('B3').formula).toBeUndefined();
    const bare = new Workbook().addWorksheet('S');
    bare.fillFormula('A2:B3', 'A1', undefined, 'array');
    expect(bare.getCell('A2').value).toEqual({
      formula: 'A1',
      shareType: 'array',
      ref: 'A2:B3',
    });
  });

  it('finds a row and a cell only where the sheet holds one', () => {
    // ExcelJS 4.4.0 for this sheet (2026-12-06): `findRow` gave rows for
    // 1, 3, 5, 7 and 9 and nothing for 2; `findCell` gave A1, C1 and the
    // merged B9, and nothing for A2, B1 or Z9.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getCell('C1').value = 3;
    ws.getCell('B3').value = 'b3';
    ws.getCell('D5').value = '';
    ws.getCell('E7').font = { bold: true };
    ws.mergeCells('A9:C9');
    expect([1, 2, 3, 5, 7, 9].map((r) => ws.findRow(r)?.number)).toEqual([
      1,
      undefined,
      3,
      5,
      7,
      9,
    ]);
    expect(ws.findCell('A1')?.address).toBe('A1');
    expect(ws.findCell(1, 3)?.address).toBe('C1');
    expect(ws.findCell('B9')?.address).toBe('B9');
    expect(ws.findCell('A2')).toBeUndefined();
    expect(ws.findCell('B1')).toBeUndefined();
    expect(ws.findCell('Z9')).toBeUndefined();
  });

  it('finds nothing where the sheet was only asked for a row', () => {
    // ExcelJS 4.4.0 keeps the row object `getRow` made, so `findRow(11)`
    // gave row 11 (2026-12-06) — but writing the sheet put no row 11 in
    // the file, and reading it back gave nothing. compat writes nothing
    // for a row that was only asked for, so there is nothing to find.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getRow(11);
    expect(ws.findRow(11)).toBeUndefined();
    expect(ws.rowCount).toBe(11);
    expect(ws.findRow(0)).toBeUndefined();
    expect(ws.findRow(1.5)).toBeUndefined();
  });

  it('slices the rows the way ExcelJS slices its own array', () => {
    // ExcelJS 4.4.0 (2026-12-06). One row: (0, 2) and (1, 5) each gave
    // row 1, (2, 2) gave nothing. Nine rows: (0, 3) gave nothing, because
    // a start under 1 counts back from the last row and lands past the
    // window's end; (8, 3) gave two entries with row 9 second; (9, 5)
    // gave row 9. A row the sheet does not hold leaves a hole.
    const read = (rows: (Row | undefined)[]): (number | 'hole')[] =>
      Array.from({ length: rows.length }, (_, i) =>
        i in rows ? rows[i]!.number : 'hole',
      );
    const ws = sheet();
    ws.getCell('A1').value = 1;
    expect(read(ws.findRows(0, 2))).toEqual([1]);
    expect(read(ws.findRows(1, 5))).toEqual([1]);
    expect(read(ws.findRows(2, 2))).toEqual([]);
    ws.getCell('A9').value = 9;
    expect(read(ws.findRows(0, 3))).toEqual([]);
    expect(read(ws.findRows(8, 3))).toEqual(['hole', 9]);
    expect(read(ws.findRows(9, 5))).toEqual([9]);
    expect(read(ws.findRows(1, 3))).toEqual([1, 'hole', 'hole']);
    expect(read(ws.findRows(1, 0))).toEqual([]);
  });

  it('counts the columns holding a value and names the last', () => {
    // ExcelJS 4.4.0 (2026-12-06): an empty sheet gave columnCount 0,
    // actualColumnCount 0 and no lastColumn; with A1 and D2 it gave 4, 2
    // and column D. A column given only a width is in none of the three.
    const ws = sheet();
    expect([ws.columnCount, ws.actualColumnCount, ws.lastColumn]).toEqual([
      0,
      0,
      undefined,
    ]);
    ws.getColumn(8).width = 20;
    expect([ws.columnCount, ws.actualColumnCount, ws.lastColumn]).toEqual([
      0,
      0,
      undefined,
    ]);
    ws.getCell('A1').value = 1;
    ws.getCell('D2').value = 4;
    expect([
      ws.columnCount,
      ws.actualColumnCount,
      ws.lastColumn?.letter,
    ]).toEqual([4, 2, 'D']);
  });

  it('leaves the empty corner of a merge out, as ExcelJS does', () => {
    // ExcelJS 4.4.0 for `A1:C1` with nothing in A1 (2026-12-06): the
    // corner is a `Null` cell to it and only the rest read as the merge.
    const ws = sheet();
    ws.mergeCells('A1:C1');
    ws.mergeCells('E1:E3');
    const seen = () => {
      const cells: string[] = [];
      ws.eachRow((row) => row.eachCell((cell) => cells.push(cell.address)));
      return cells;
    };
    expect(ws.getRow(1).dimensions).toEqual({ min: 2, max: 3 });
    expect([
      ws.getRow(1).actualCellCount,
      ws.actualColumnCount,
      ws.columnCount,
      ws.lastColumn?.letter,
    ]).toEqual([2, 3, 5, 'E']);
    expect(seen()).toEqual(['B1', 'C1', 'E2', 'E3']);
    ws.getCell('A1').value = 'v';
    expect(seen()).toEqual(['A1', 'B1', 'C1', 'E2', 'E3']);
    ws.getCell('A1').value = null;
    expect(seen()).toEqual(['B1', 'C1', 'E2', 'E3']);
    // The corner is covered once the block grows past it.
    ws.getCell('D3').merge(ws.getCell('E1'));
    expect(seen()).toEqual(['B1', 'C1', 'E1', 'D2', 'E2', 'D3', 'E3']);
  });

  it('says how far the values reach, formats aside', () => {
    // ExcelJS 4.4.0 gives `B2:C3` (2027-01-02).
    const ws = sheet();
    expect(ws.dimensions.range).toBe('A1:A1');
    ws.getCell('C2').value = 1;
    ws.getCell('B3').value = 1;
    ws.getCell('F9').font = { bold: true };
    expect(ws.dimensions.range).toBe('B2:C3');
  });

  it('counts a formatted cell at the end of a row that holds a value', () => {
    // ExcelJS 4.4.0 (2026-12-06) for a file where A1 holds a value, H1
    // only a format and M3 only a format: columnCount 8 and column H
    // last, since the widest row holding a value reaches H; cellCount 8
    // for row 1 and 13 for row 3, since a formatted cell is one of the
    // row's cells; and columns.length 13, which counts them all.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getCell('H1').font = { bold: true };
    ws.getCell('M3').font = { bold: true };
    expect([
      ws.columnCount,
      ws.lastColumn?.letter,
      ws.actualColumnCount,
      ws.columns.length,
    ]).toEqual([8, 'H', 1, 13]);
    expect([
      ws.getRow(1).cellCount,
      ws.getRow(3).cellCount,
      ws.getRow(3).hasValues,
    ]).toEqual([8, 13, false]);
    // Without the format the cell says nothing, and a file that is read
    // leaves it out in ExcelJS too. Until it is read, ExcelJS gives 8.
    ws.getCell('H1').font = null;
    expect([ws.columnCount, ws.getRow(1).cellCount]).toEqual([1, 1]);
    ws.getRow(1).splice(8, 1);
    expect([ws.columnCount, ws.getRow(1).cellCount]).toEqual([1, 1]);
    // A format in a row the sheet knew nothing of until now.
    ws.getCell('C50').font = { bold: true };
    expect([ws.getRow(50).cellCount, ws.columns.length]).toEqual([3, 13]);
  });

  it('cuts a slice of rows where the language cuts one', () => {
    // ExcelJS 4.4.0 over three rows (2026-12-06): `slice` reads each
    // bound on its own, cutting a fraction towards zero and taking
    // anything that is not a number as 0, so (1, 1.5) gave row 1,
    // (1.5, 2) rows 1 and 2, (2.7, 1) row 2, and NaN gave nothing.
    const ws = sheet();
    ws.addRow([1]);
    ws.addRow([2]);
    ws.addRow([3]);
    const read = (rows: Row[]): (number | undefined)[] =>
      Array.from({ length: rows.length }, (_, i) => rows[i]?.number);
    expect(read(ws.findRows(1, 1.5))).toEqual([1]);
    expect(read(ws.findRows(1.5, 2))).toEqual([1, 2]);
    expect(read(ws.findRows(2.7, 1))).toEqual([2]);
    expect(read(ws.findRows(1, 2.5))).toEqual([1, 2]);
    expect(read(ws.findRows(NaN, 2))).toEqual([]);
    expect(read(ws.findRows(1, NaN))).toEqual([]);
  });

  it('tells its name, id and visibility', () => {
    const ws = sheet();
    expect([ws.name, ws.id, ws.state]).toEqual(['S', 1, 'visible']);
  });

  it('is hidden and shown, from addWorksheet too', async () => {
    const wb = new Workbook();
    wb.addWorksheet('Lists', { state: 'hidden' });
    const data = wb.addWorksheet('Data');
    const late = wb.addWorksheet('Late', { state: 'visible' });
    late.state = 'veryHidden';
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.worksheets.map((ws) => ws.state)).toEqual([
      'hidden',
      'visible',
      'veryHidden',
    ]);
    // Excel shows one again by itself; ExcelJS writes the file all the same.
    data.state = 'hidden';
    await expect(wb.xlsx.writeBuffer()).rejects.toThrow(/not hidden/);
  });

  it('is renamed, with everything that named it following', async () => {
    const wb = new Workbook();
    const data = wb.addWorksheet('Data');
    const other = wb.addWorksheet('Other');
    data.getCell('A1').value = 1;
    other.getCell('A1').value = { formula: 'Data!A1', result: 1 };
    wb.definedNames.add('Data!$A$1', 'rate');
    data.name = 'Sales';
    expect([data.name, wb.getWorksheet('Sales')!.id]).toEqual(['Sales', 1]);
    // ExcelJS renames the sheet and leaves both of these naming a sheet
    // that is not there any more (4.4.0 measured, apps/docs/migration.md).
    expect(other.getCell('A1').value).toEqual({
      formula: 'Sales!A1',
      result: 1,
    });
    expect(wb.definedNames.model).toEqual([
      { name: 'rate', ranges: ['Sales!$A$1'] },
    ]);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.worksheets.map((s) => s.name)).toEqual(['Sales', 'Other']);
  });

  it('says no to a name Excel would not take', () => {
    const wb = new Workbook();
    const data = wb.addWorksheet('Data');
    wb.addWorksheet('Other');
    // ExcelJS says "Worksheet name already exists"; it also refuses a
    // sheet's own name spelled another way, and cuts a long name down
    // to 31 characters instead of saying so (apps/docs/migration.md).
    expect(() => {
      data.name = 'OTHER';
    }).toThrow(/already exists/);
    expect(() => {
      data.name = 'x'.repeat(32);
    }).toThrow(/longer than 31 characters/);
    data.name = 'DATA';
    expect(wb.worksheets.map((s) => s.name)).toEqual(['DATA', 'Other']);
  });

  it('says the block of cells it holds something in', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // Each of these is what ExcelJS 4.4.0 answered for the same sheet
    // (measured 2026-12-01): a sheet with nothing in it says the empty
    // range, whose model is zeros while its edges read as 1.
    const empty = ws.dimensions;
    expect([empty.model, String(empty), empty.count]).toEqual([
      { top: 0, left: 0, bottom: 0, right: 0 },
      'A1:A1',
      1,
    ]);
    ws.getCell('B2').value = 1;
    ws.getCell('D5').value = 2;
    const held = ws.dimensions;
    expect([
      held.model,
      held.top,
      held.left,
      held.bottom,
      held.right,
      held.tl,
      held.br,
      held.range,
      held.shortRange,
      held.count,
      String(held),
    ]).toEqual([
      { top: 2, left: 2, bottom: 5, right: 4 },
      2,
      2,
      5,
      4,
      'B2',
      'D5',
      'B2:D5',
      'B2:D5',
      12,
      'B2:D5',
    ]);
    // One cell is written as one cell, not as a range of itself.
    const one = wb.addWorksheet('One');
    one.getCell('C3').value = 1;
    expect([one.dimensions.shortRange, one.dimensions.range]).toEqual([
      'C3',
      'C3:C3',
    ]);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(String(back.getWorksheet('S')!.dimensions)).toBe('B2:D5');
  });

  it('gets a cell by address, or by row and column', () => {
    const ws = sheet();
    ws.getCell('B3').value = 'x';
    expect(ws.getCell(3, 2).value).toBe('x');
    expect(ws.getCell(3, 'B').value).toBe('x');
    ws.getColumn(2).key = 'name';
    expect(ws.getCell(3, 'name').value).toBe('x');
    expect(() => ws.getCell(1)).toThrow(/address or a row and a column/);
    expect(() => ws.getCell('B3', 1)).toThrow(/invalid row/);
    expect(() => ws.getCell(1, '??')).toThrow(/invalid column/);
  });

  it('adds rows after the last one, counting rows handed out', () => {
    // Measured with ExcelJS 4.4.0 (2026-11-26): a row fetched with getRow
    // counts as part of the sheet, so addRow goes after it.
    const ws = sheet();
    ws.getRow(5).getCell(1).value = 'x';
    expect(ws.addRow(['y']).number).toBe(6);
    const empty = sheet();
    empty.getRow(5);
    expect(empty.addRow(['y']).number).toBe(6);
  });

  it('adds rows by array and by column key', () => {
    // ExcelJS 4.4.0 put the headers in row 1 and the first added row in
    // row 2, and gave widths [10, 9] (2026-11-26).
    const ws = sheet();
    ws.columns = [
      { header: 'Id', key: 'id', width: 10 },
      { header: 'Name', key: 'name' },
    ];
    const row = ws.addRow({ id: 1, name: 'a' });
    expect(row.number).toBe(2);
    expect(ws.getRow(1).values).toEqual([undefined, 'Id', 'Name']);
    expect(ws.getRow(2).values).toEqual([undefined, 1, 'a']);
    expect(
      ws.addRows([[2, 'b'], { id: 3, name: 'c' }]).map((r) => r.number),
    ).toEqual([3, 4]);
    expect(ws.getRow(4).values).toEqual([undefined, 3, 'c']);
  });

  it('counts rows and columns the way ExcelJS does', () => {
    const ws = sheet();
    ws.columns = [{ header: 'Id', key: 'id' }, { header: 'Name' }];
    ws.addRow({ id: 1 });
    expect([ws.rowCount, ws.actualRowCount, ws.columnCount]).toEqual([2, 2, 2]);
    expect(ws.lastRow?.number).toBe(2);
    expect(sheet().lastRow).toBeUndefined();
    expect(sheet().rowCount).toBe(0);
  });

  it('walks the rows that hold something, or all of them', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'a';
    ws.getCell('A3').value = 'c';
    const seen: number[] = [];
    ws.eachRow((_row, number) => seen.push(number));
    expect(seen).toEqual([1, 3]);
    const all: number[] = [];
    ws.eachRow({ includeEmpty: true }, (_row, number) => all.push(number));
    expect(all).toEqual([1, 2, 3]);
  });

  it('passes over a cell that has only a style', () => {
    // ExcelJS skips a cell whose type is Null in `eachRow`/`eachCell`, and
    // the core keeps such a cell because it carries a style.
    const ws = sheet();
    ws.core.cell('B2').style = { font: { bold: true } };
    // The row exists because the style put it there, as in ExcelJS; it
    // just holds nothing.
    expect([ws.rowCount, ws.actualRowCount, ws.columnCount]).toEqual([2, 0, 0]);
    ws.getCell('A1').value = 'x';
    expect(ws.getRow(2).hasValues).toBe(false);
  });

  it('follows a row or column given properties after it was measured', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'x';
    expect([ws.rowCount, ws.columns.length]).toEqual([1, 1]);
    // The sheet was already measured; giving a row a height and a column a
    // width has to push its reach out rather than go unnoticed.
    ws.getRow(10).height = 40;
    ws.getColumn(5).width = 20;
    expect([ws.rowCount, ws.columns.length]).toEqual([10, 5]);
    // Taking them off pulls it back.
    ws.getRow(10).height = undefined;
    ws.getColumn(5).width = undefined;
    expect([ws.rowCount, ws.columns.length]).toEqual([10, 1]);
  });

  it('gives rows and sheet values in one go', () => {
    const ws = sheet();
    ws.getRow(1).values = ['a'];
    expect(ws.getRows(1, 2)?.map((r) => r.number)).toEqual([1, 2]);
    expect(ws.getRows(1, 0)).toBeUndefined();
    expect(ws.getSheetValues()).toEqual([undefined, [undefined, 'a']]);
  });

  it('lists the columns it has definitions or cells for', () => {
    const ws = sheet();
    expect(ws.columns).toEqual([]);
    ws.columns = [{ key: 'a', hidden: true, outlineLevel: 1 }, { key: 'b' }];
    expect(ws.columns.map((c) => c.number)).toEqual([1, 2]);
    expect([ws.getColumn(1).hidden, ws.getColumn(1).outlineLevel]).toEqual([
      true,
      1,
    ]);
    ws.getCell('D1').value = 'x';
    expect(ws.columns.map((c) => c.number)).toEqual([1, 2, 3, 4]);
    // Defining columns again drops the keys the sheet had.
    ws.columns = [{ key: 'c' }];
    expect(ws.getColumnKey('a')).toBeUndefined();
    expect(ws.getColumnKey('c')?.number).toBe(1);
  });
  it('keeps the keys its columns go by, as ExcelJS keeps them', () => {
    const ws = sheet();
    ws.columns = [{ key: 'a' }, { key: 'b' }];
    // ExcelJS takes the key first and the column after
    // (`setColumnKey(key, value)`, 4.4.0 measured 2026-12-01).
    ws.setColumnKey('c', ws.getColumn(3));
    expect([ws.getColumnKey('c')?.number, ws.getColumn('c').number]).toEqual([
      3, 3,
    ]);
    // A column goes by one key: giving it another lets the first go.
    ws.setColumnKey('bee', ws.getColumn(2));
    expect([ws.getColumnKey('b'), ws.getColumn(2).key]).toEqual([
      undefined,
      'bee',
    ]);
    const keyed: string[] = [];
    // In the order the keys were given, as `Object.keys` walks the bag
    // ExcelJS holds them in.
    ws.eachColumnKey((column, key) => keyed.push(`${key}=${column.number}`));
    expect(keyed).toEqual(['a=1', 'c=3', 'bee=2']);
    ws.deleteColumnKey('a');
    // The column no longer says the key either; ExcelJS leaves it
    // saying a key the sheet has forgotten.
    expect([ws.getColumnKey('a'), ws.getColumn(1).key]).toEqual([
      undefined,
      undefined,
    ]);
    // Taking away a key nothing goes by does nothing.
    ws.deleteColumnKey('a');
    expect(ws.getColumnKey('c')?.number).toBe(3);
  });

  it('gives a key away to another column without losing it', () => {
    const ws = sheet();
    ws.getColumn(1).key = 'x';
    // The key now stands for the second column, and the first lets go
    // of it (ExcelJS leaves the first saying a key it no longer has;
    // compat does not, 4.4.0 measured 2026-12-01).
    ws.setColumnKey('x', ws.getColumn(2));
    expect([ws.getColumnKey('x')?.number, ws.getColumn(1).key]).toEqual([
      2,
      undefined,
    ]);
    // Keying the first column again must not take the key the second
    // one now goes by with it.
    ws.getColumn(1).key = 'y';
    expect([
      ws.getColumnKey('x')?.number,
      ws.getColumnKey('y')?.number,
    ]).toEqual([2, 1]);
    // The same move written as the key setter, which is the way
    // ExcelJS code writes it.
    ws.getColumn(3).key = 'x';
    expect([ws.getColumnKey('x')?.number, ws.getColumn(2).key]).toEqual([
      3,
      undefined,
    ]);
  });

  it('turns down a column key written the way it used to be', () => {
    const ws = sheet();
    // compat's streaming sheet took `(column, key)` until 2026-12-01.
    expect(() =>
      (
        ws as unknown as { setColumnKey(a: unknown, b: unknown): void }
      ).setColumnKey(2, 'who'),
    ).toThrow(/takes the key and then the column/);
    expect(() =>
      (
        ws as unknown as { setColumnKey(a: unknown, b: unknown): void }
      ).setColumnKey('who', undefined),
    ).toThrow(/takes the key and then the column/);
  });
  it('reads the row out of the address a note or a link is listed by', () => {
    expect(rowOf('B2')).toBe(2);
    expect(rowOf('AMJ1048576')).toBe(1048576);
    // Nothing is at an address that names no cell, so nothing matches it.
    expect(rowOf('nope')).toBeUndefined();
  });
});

describe('what a sheet says about where it is', () => {
  it('names its workbook and carries the deprecated tab colour', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    expect(ws.workbook).toBe(wb);
    expect(ws.tabColor).toBeUndefined();
    // ExcelJS deprecated `ws.tabColor` for `ws.properties.tabColor` and
    // warns on every read and write (4.4.0 measured, 2026-12-14); it is
    // the one colour either way.
    ws.tabColor = { argb: 'FFFF0000' };
    expect(ws.properties.tabColor).toEqual({ argb: 'FFFF0000' });
    ws.properties.tabColor = { argb: 'FF00FF00' };
    expect(ws.tabColor).toEqual({ argb: 'FF00FF00' });
    ws.tabColor = undefined;
    expect([ws.tabColor, ws.properties.tabColor]).toEqual([
      undefined,
      undefined,
    ]);
  });
});
