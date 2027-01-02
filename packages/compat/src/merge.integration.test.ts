/**
 * Merging through the compat surface, against what ExcelJS 4.4.0 gave for
 * the same code (measured 2026-11-26).
 */
import { describe, expect, it } from 'vitest';

import { ValueType } from './cell';
import { Workbook } from './index';
import { Range } from './range';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('merging a range', () => {
  it('keeps the top-left cell and covers the rest with it', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').value = 'gone';
    ws.getCell('B2').font = { italic: true };
    ws.mergeCells('A1:B2');

    // ExcelJS gave the master's value, type Merge, the master's address
    // and the master's font for every covered cell.
    for (const address of ['A1', 'B1', 'A2', 'B2']) {
      const cell = ws.getCell(address);
      expect(cell.value).toBe('tl');
      expect(cell.isMerged).toBe(true);
      expect(cell.master.address).toBe('A1');
      expect(cell.font).toEqual({ bold: true });
    }
    expect(ws.getCell('A1').type).toBe(ValueType.String);
    expect(ws.getCell('B1').type).toBe(ValueType.Merge);
    expect(ws.hasMerges).toBe(true);

    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.hasMerges).toBe(true);
    expect(back.getCell('B1').value).toBe('tl');
    expect(back.getCell('B1').master.address).toBe('A1');
    expect(back.getCell('B1').font).toEqual({ bold: true });
    // The covered cell's own value is gone from the file, as in ExcelJS.
    expect(back.core.cell('B1').value.kind).toBe('empty');
  });

  it('leaves the covered cells’ format alone when told to', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').font = { italic: true };
    ws.mergeCellsWithoutStyle('A1:B1');
    // ExcelJS gave `{italic: true}` here.
    expect(ws.getCell('B1').font).toEqual({ italic: true });
    expect(ws.getCell('B1').value).toBeNull();
  });

  it('counts the rows and columns it spans', async () => {
    // A covered cell is not empty to ExcelJS — it reads as the merge — so
    // a sheet holding only `A1:B5` gave rowCount 5, actualRowCount 5 and
    // columnCount 2, and `addRow` went to row 6 (4.4.0, 2026-11-26).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'Title';
    ws.mergeCells('A1:B5');
    expect([ws.rowCount, ws.actualRowCount, ws.columnCount]).toEqual([5, 5, 2]);
    let rows = 0;
    ws.eachRow(() => rows++);
    expect(rows).toBe(5);
    expect(ws.addRow(['next']).number).toBe(6);
    // Writing into row 2 would have gone to the top-left cell and taken
    // the title with it.
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').value).toBe('Title');
    expect(back.getCell('A6').value).toBe('next');
  });

  it('counts them again after the file has been read back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'Title';
    ws.mergeCells('A1:B5');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([back.rowCount, back.columnCount]).toEqual([5, 2]);
    expect(back.addRow(['next']).number).toBe(6);
  });

  it('takes the format the row and the column give the top-left cell', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    ws.mergeCells('A1:B2');
    // ExcelJS makes the top-left cell with the row's and the column's
    // formats already put together, and the covered cells copy that.
    expect(ws.getCell('B2').style).toEqual({
      numFmt: '0.00%',
      font: { bold: true },
    });
  });

  it('takes a covered cell’s link off with its value', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('B1').value = { text: 'go', hyperlink: 'https://example.com' };
    ws.mergeCells('A1:B1');
    // ExcelJS replaced the whole value, link and all; the reloaded cell
    // was no hyperlink.
    expect(ws.getCell('B1').value).toBe('tl');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('B1').isHyperlink).toBe(false);
    expect(back.core.cell('B1').hyperlink).toBeUndefined();
  });

  it('takes the range as a reference, two corners or four numbers', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.mergeCells('A1:B2');
    ws.mergeCells('D1', 'C2');
    ws.mergeCells(1, 5, 2, 6);
    ws.mergeCells(['A4:B5']);
    ws.mergeCells({ top: 4, left: 3, bottom: 5, right: 4 });
    ws.mergeCells(new Range('E4:F5'));
    expect(ws.core.merges).toEqual([
      'A1:B2',
      'C1:D2',
      'E1:F2',
      'A4:B5',
      'C4:D5',
      'E4:F5',
    ]);
  });

  it('keeps its value when a row is written through it', () => {
    // ExcelJS 4.4.0 keeps both (2027-01-02): a row's own cells are made
    // anew, and the `null` beside a title says nothing to the title.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('C2').value = 'block';
    ws.mergeCells('C2:C6');
    ws.mergeCells('A9:B9');
    ws.getRow(3).values = ['y'];
    ws.getRow(4).values = [1, 2, null, 4];
    ws.insertRow(5, ['z', null, null]);
    ws.getRow(10).values = ['title', null, 'x'];
    expect(ws.core.merges).toEqual(['C2:C7', 'A10:B10']);
    expect(ws.getCell('C2').value).toBe('block');
    expect([ws.getCell('D4').value, ws.getCell('A5').value]).toEqual([4, 'z']);
    expect(ws.getRow(10).values).toEqual([undefined, 'title', 'title', 'x']);
    // A value that is there is the block's, and goes back with the row.
    ws.getRow(3).values = ['y', null, 'new'];
    expect(ws.getCell('C2').value).toBe('new');
    expect(
      () => (ws.getRow(3).values = ['y', null, 'no', 'x'.repeat(40_000)]),
    ).toThrow(/32767/);
    expect(ws.getCell('C2').value).toBe('new');
    // And so for a column.
    ws.getCell('F1').value = 'wide';
    ws.mergeCells('F1:H1');
    ws.spliceColumns(7, 0, [null, 'below']);
    expect([ws.getCell('F1').value, ws.getCell('G2').value]).toEqual([
      'wide',
      'below',
    ]);
  });

  it('refuses a range it cannot read', () => {
    const ws = new Workbook().addWorksheet('S');
    for (const args of [
      [],
      ['A1', 'B2', 'Sheet2'],
      [{ top: 1, left: 1, bottom: 2 }],
      [1, 2, 3],
    ] as unknown[][])
      expect(() => ws.mergeCells(...(args as never[]))).toThrow(
        /takes a range/,
      );
    expect(() => ws.mergeCells('nope')).toThrow(/invalid range/);
    expect(() => ws.mergeCells('nope', 'B2')).toThrow(/invalid cell address/);
    expect(() => ws.mergeCells(0, 1, 2, 2)).toThrow(/invalid row/);
    expect(() => ws.mergeCells(1, 0, 2, 2)).toThrow(/invalid column/);
    expect(() => ws.mergeCells(1, 1, 2.5, 2)).toThrow(/invalid row/);
    expect(() => ws.mergeCells(1, 1, 2, -2)).toThrow(/invalid column/);
    // A reference names no cell outside the sheet, and neither may the
    // numbers: `'A1:XFE1'` and `1, 1, 1, 16385` are the same range.
    expect(() => ws.mergeCells('A1:XFE1')).toThrow(/invalid range/);
    expect(() => ws.mergeCells(1, 1, 1, 16_385)).toThrow(/invalid column/);
    expect(() => ws.mergeCells(1, 1, 1_048_577, 2)).toThrow(/invalid row/);
  });

  it('does nothing for one cell, as the file would hold no such merge', () => {
    // ExcelJS keeps `E5:E5` in memory but writes no `<mergeCell>` for it,
    // and reads the cell back as unmerged (4.4.0 measured, 2026-11-26).
    const ws = new Workbook().addWorksheet('S');
    ws.mergeCells('E5');
    expect(ws.core.merges).toEqual([]);
    expect(ws.getCell('E5').isMerged).toBe(false);
  });

  it('refuses a range that overlaps a merge already there', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('C3').value = 'kept';
    ws.mergeCells('A1:B2');
    expect(() => ws.mergeCells('B2:C3')).toThrow(/overlaps the merged range/);
    // Nothing of the refused merge is left behind.
    expect(ws.core.merges).toEqual(['A1:B2']);
    expect(ws.getCell('C3').value).toBe('kept');
  });

  it('leaves everything as it was when a covered cell cannot be emptied', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // An array formula's inner cells cannot be given a format of their
    // own, which is what covering them with a merge would do.
    ws.core.cell('B1').value = {
      kind: 'formula',
      formula: 'ROW(B1:B2)',
      array: { ref: 'B1:B2' },
    };
    ws.getCell('A2').value = 'tl';
    ws.getCell('A2').font = { bold: true };
    ws.getCell('C2').value = 'kept';
    expect(() => ws.mergeCells('A2:C2')).toThrow(/array formula/);
    expect(ws.core.merges).toEqual([]);
    expect(ws.getCell('C2').value).toBe('kept');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual([]);
    expect(back.getCell('C2').value).toBe('kept');
  });

  it('leaves no top-left cell behind when it is turned down', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // The top-left cell is empty, and its row and its column each set a
    // format, so making the merge would give it one of its own.
    ws.getRow(2).font = { bold: true };
    ws.getColumn(1).numFmt = '0.0';
    ws.core.cell('B1').value = {
      kind: 'formula',
      formula: 'ROW(B1:B3)',
      array: { ref: 'B1:B3' },
    };
    expect(() => ws.mergeCells('A2:C2')).toThrow(/array formula/);
    expect(ws.core.hasCell(2, 1)).toBe(false);
    expect((await reread(wb)).getWorksheet('S')!.core.hasCell(2, 1)).toBe(
      false,
    );
  });

  it('leaves the covered cells alone when the core turns the merge down', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('B1').value = 'kept';
    ws.getCell('B1').font = { italic: true };
    ws.core.addTable({ name: 'T', ref: 'A5:B6', headerRow: true });
    // A merge may not cut into a table, which the core refuses.
    expect(() => ws.mergeCells('A1:B6')).toThrow();
    expect(ws.core.merges).toEqual([]);
    expect(ws.getCell('B1').value).toBe('kept');
    expect(ws.getCell('B1').font).toEqual({ italic: true });
  });
});

describe('a format written into a merged block', () => {
  it('shows on every cell of it, as ExcelJS’s shared style object does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B2');
    ws.getCell('B2').font = { italic: true };
    for (const address of ['A1', 'B1', 'A2', 'B2'])
      expect(ws.getCell(address).font).toEqual({ italic: true });
    const back = (await reread(wb)).getWorksheet('S')!;
    for (const address of ['A1', 'B1', 'B2'])
      expect(back.getCell(address).font).toEqual({ italic: true });
  });

  it('stays on the one cell when the merge kept the formats', () => {
    // `mergeCellsWithoutStyle` leaves each cell its own format object, so
    // nothing is shared (ExcelJS `cell.js`; measured 4.4.0, 2026-11-26).
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').font = { bold: true };
    ws.mergeCellsWithoutStyle('A1:B1');
    ws.getCell('B1').font = { italic: true };
    expect(ws.getCell('A1').font).toEqual({ bold: true });
    expect(ws.getCell('B1').font).toEqual({ italic: true });
  });

  it('leaves the cell that was given a whole format out of it', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B2');
    ws.getCell('B2').style = { font: { italic: true } };
    ws.getCell('A1').font = { underline: true };
    // ExcelJS: the three still sharing follow A1; B2 keeps its own.
    for (const address of ['A1', 'B1', 'A2'])
      expect(ws.getCell(address).font).toEqual({ underline: true });
    expect(ws.getCell('B2').font).toEqual({ italic: true });
  });

  it('is reached over the cells the sheet stores nothing for', async () => {
    // Only A1 holds anything, so the file keeps no cell for B1, A2 or B2;
    // ExcelJS still put the row's and the column's font on all four.
    for (const [put, name] of [
      [
        (ws: ReturnType<Workbook['addWorksheet']>) => {
          ws.getRow(2).font = { bold: true };
        },
        'row',
      ],
      [
        (ws: ReturnType<Workbook['addWorksheet']>) => {
          ws.getColumn(2).font = { bold: true };
        },
        'column',
      ],
    ] as const) {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      ws.getCell('A1').value = 'x';
      ws.mergeCells('A1:B2');
      put(ws);
      const back = (await reread(wb)).getWorksheet('S')!;
      for (const address of ['A1', 'B1', 'A2', 'B2'])
        expect(back.getCell(address).font, `${name} ${address}`).toEqual({
          bold: true,
        });
    }
  });

  it('is reached from the row and the column too', () => {
    for (const put of [
      (ws: ReturnType<Workbook['addWorksheet']>) => {
        ws.getRow(1).font = { italic: true };
      },
      (ws: ReturnType<Workbook['addWorksheet']>) => {
        ws.getColumn(1).font = { italic: true };
      },
    ]) {
      const ws = new Workbook().addWorksheet('S');
      ws.getCell('A1').font = { bold: true };
      ws.mergeCells('A1:B2');
      put(ws);
      // A row's or a column's part setter writes through the same shared
      // object, so it reaches the whole block — row 2 and column B too.
      for (const address of ['A1', 'B1', 'A2', 'B2'])
        expect(ws.getCell(address).font).toEqual({ italic: true });
    }
  });

  it('lets a row go once every cell of it has left', async () => {
    // ExcelJS gave `{bold:true}` for A2 and B2 only: the two cells that
    // were handed their own format object no longer share row 1's, and
    // row 1's cells keep theirs (4.4.0 measured, 2026-11-26).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { underline: true };
    ws.mergeCells('A1:B2');
    ws.getCell('A2').style = { font: { italic: true } };
    ws.getCell('B2').style = { font: { italic: true } };
    ws.getRow(2).font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').font).toEqual({ underline: true });
    expect(back.getCell('B1').font).toEqual({ underline: true });
    expect(back.getCell('A2').font).toEqual({ bold: true });
    expect(back.getCell('B2').font).toEqual({ bold: true });
  });

  it('lets a column go once every cell of it has left', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { underline: true };
    ws.mergeCells('A1:B2');
    ws.getCell('B1').style = { font: { italic: true } };
    ws.getCell('B2').style = { font: { italic: true } };
    ws.getColumn(2).font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').font).toEqual({ underline: true });
    expect(back.getCell('A2').font).toEqual({ underline: true });
    expect(back.getCell('B1').font).toEqual({ bold: true });
    expect(back.getCell('B2').font).toEqual({ bold: true });
  });

  it('is gone once the workbook has been read back', async () => {
    // ExcelJS puts a loaded file's merges back with
    // `mergeCellsWithoutStyle`, so nothing is shared any more.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B2');
    const back = (await reread(wb)).getWorksheet('S')!;
    back.getCell('B2').font = { italic: true };
    expect(back.getCell('A1').font).toEqual({ bold: true });
    expect(back.getCell('B2').font).toEqual({ italic: true });
  });

  it('stays on the one cell when the whole format is assigned', () => {
    // ExcelJS replaces the object there instead of reaching into it, so
    // the block stops sharing (4.4.0 measured, 2026-11-26).
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B2');
    ws.getCell('B2').style = { font: { italic: true } };
    expect(ws.getCell('A1').font).toEqual({ bold: true });
    expect(ws.getCell('B1').font).toEqual({ bold: true });
    expect(ws.getCell('B2').font).toEqual({ italic: true });
  });

  it('leaves the block as it was when the format is refused', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B2');
    expect(() => {
      ws.getCell('B2').font = { color: { argb: 'not a colour' } };
    }).toThrow();
    for (const address of ['A1', 'B1', 'A2', 'B2'])
      expect(ws.getCell(address).font).toEqual({ bold: true });
    expect(ws.getCell('A1').value).toBe('x');
  });
});

describe('unmerging', () => {
  it('takes every merge the range touches apart, whole', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B2');
    ws.mergeCells('C1:D1');
    // ExcelJS unmerged both blocks here, though the range names one cell
    // of each.
    ws.unMergeCells('B2:C1');
    expect(ws.core.merges).toEqual([]);
    expect(ws.hasMerges).toBe(false);
    expect(ws.getCell('A1').value).toBe('tl');
    expect(ws.getCell('B1').value).toBeNull();
    expect(ws.getCell('B1').isMerged).toBe(false);
    expect(ws.getCell('B1').master.address).toBe('B1');
  });

  it('lets the cells be written one at a time again', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B1');
    ws.unMergeCells('A1');
    ws.getCell('B1').font = { italic: true };
    expect(ws.getCell('A1').font).toEqual({ bold: true });
    expect(ws.getCell('B1').font).toEqual({ italic: true });
  });

  it('takes the top-left cell’s format off the rest', () => {
    // ExcelJS's README: "unmerging the cells breaks the style links".
    // It gave `undefined` for B1's font here, and the row's font when the
    // row had one.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').font = { italic: true };
    ws.mergeCells('A1:B1');
    ws.unMergeCells('A1');
    expect(ws.getCell('A1').font).toEqual({ bold: true });
    expect(ws.getCell('B1').font).toBeUndefined();

    const other = new Workbook().addWorksheet('S');
    other.getRow(1).font = { bold: true };
    other.getCell('A1').font = { underline: true };
    other.mergeCells('A1:B1');
    other.unMergeCells('A1');
    expect(other.getCell('B1').font).toEqual({ bold: true });
  });

  it('breaks the link even when the merge kept the formats', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').font = { italic: true };
    ws.mergeCellsWithoutStyle('A1:B1');
    ws.unMergeCells('A1');
    // ExcelJS gave `undefined`: unmerging resets the cell either way.
    expect(ws.getCell('B1').font).toBeUndefined();
  });

  it('leaves the merge in place when a covered cell cannot be reset', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A2').value = 'tl';
    ws.mergeCells('A2:C2');
    ws.getRow(2).font = { bold: true };
    ws.getColumn(2).numFmt = '0.0';
    ws.core.cell('B1').value = {
      kind: 'formula',
      formula: 'ROW(B1:B3)',
      array: { ref: 'B1:B3' },
    };
    expect(() => ws.unMergeCells('A2')).toThrow(/array formula/);
    expect(ws.core.merges).toEqual(['A2:C2']);
    expect(ws.getCell('A2').value).toBe('tl');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['A2:C2']);
    expect(back.getCell('B1').formula).toBe('ROW(B1:B3)');
  });

  it.each(['mergeCells', 'mergeCellsWithoutStyle'] as const)(
    'puts back the merges it had already taken apart (%s)',
    async (how) => {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      ws.getCell('D1').value = 'd';
      ws[how]('D1:E1');
      ws.getCell('A2').value = 'tl';
      ws.mergeCells('A2:C2');
      ws.getRow(2).font = { bold: true };
      ws.getColumn(2).numFmt = '0.0';
      ws.core.cell('B1').value = {
        kind: 'formula',
        formula: 'ROW(B1:B3)',
        array: { ref: 'B1:B3' },
      };
      // The first merge comes apart, the second cannot: both stay, and
      // the first goes back to sharing a format or not, as it was.
      expect(() => ws.unMergeCells('A1:E2')).toThrow(/array formula/);
      expect([...ws.core.merges].sort()).toEqual(['A2:C2', 'D1:E1']);
      ws.getCell('D1').font = { italic: true };
      expect(ws.getCell('E1').font).toEqual(
        how === 'mergeCells' ? { italic: true } : undefined,
      );
      const back = (await reread(wb)).getWorksheet('S')!;
      expect([...back.core.merges].sort()).toEqual(['A2:C2', 'D1:E1']);
      expect(back.getCell('D1').value).toBe('d');
      expect(back.getCell('E1').value).toBe('d');
    },
  );

  it('puts the share back as it stood, not as the range', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('D1').value = 'd';
    ws.mergeCells('D1:E1');
    // E1 was handed a format of its own, so it had already left.
    ws.getCell('E1').style = { font: { italic: true } };
    ws.getCell('A2').value = 'tl';
    ws.mergeCells('A2:C2');
    ws.getRow(2).font = { bold: true };
    ws.getColumn(2).numFmt = '0.0';
    ws.core.cell('B1').value = {
      kind: 'formula',
      formula: 'ROW(B1:B3)',
      array: { ref: 'B1:B3' },
    };
    expect(() => ws.unMergeCells('A1:E2')).toThrow(/array formula/);
    ws.getCell('D1').font = { bold: true };
    expect(ws.getCell('E1').font).toEqual({ italic: true });
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('D1').font).toEqual({ bold: true });
    expect(back.getCell('E1').font).toEqual({ italic: true });
  });

  it('does nothing where there is no merge', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.mergeCells('A1:B2');
    ws.unMergeCells('Z9');
    expect(ws.core.merges).toEqual(['A1:B2']);
  });

  it('refuses a range outside the sheet, numbers and all', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.mergeCells('A1:B1');
    expect(() => ws.unMergeCells('A1:XFE1')).toThrow(/invalid range/);
    expect(() => ws.unMergeCells(1, 1, 1, 16_385)).toThrow(/invalid column/);
    expect(ws.core.merges).toEqual(['A1:B1']);
  });

  it('lets the cells be written again', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.mergeCells('A1:B2');
    ws.unMergeCells('A1');
    ws.getCell('B2').value = 'own';
    expect(ws.getCell('B2').value).toBe('own');
    expect(ws.getCell('A1').value).toBeNull();
    expect([ws.rowCount, ws.columnCount]).toEqual([2, 2]);
  });
});

describe('what a merge is not', () => {
  it('grows the master’s block to take a cell in', async () => {
    // ExcelJS 4.4.0 (2026-12-06) writes the box around the master and
    // everything merged to it: `B1.merge(A1)` wrote `A1:B1`, and the
    // covered cell read as the master, font and all.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').value = 'gone';
    ws.getCell('B1').merge(ws.getCell('A1'));
    expect([
      ws.getCell('B1').value,
      ws.getCell('B1').type,
      ws.getCell('B1').master.address,
      ws.getCell('B1').font,
      ws.core.merges,
    ]).toEqual(['tl', ValueType.Merge, 'A1', { bold: true }, ['A1:B1']]);
    // A cell further out takes in everything between, and a block
    // already there grows rather than standing beside the new one.
    ws.getCell('C3').merge(ws.getCell('A1'));
    expect(ws.core.merges).toEqual(['A1:C3']);
    expect(ws.getCell('B2').master.address).toBe('A1');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['A1:C3']);
    expect(back.getCell('C3').value).toBe('tl');
  });

  it('leaves the cell its own format where it is told to', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').font = { italic: true };
    ws.getCell('B1').merge(ws.getCell('A1'), true);
    expect([ws.getCell('B1').font, ws.core.merges]).toEqual([
      { italic: true },
      ['A1:B1'],
    ]);
  });

  it('leaves the cells the block already covered as they are', async () => {
    // ExcelJS only touches the cell it is told to merge: a block grown
    // with `C1.merge(A1, true)` left B1 bold and still sharing A1's
    // format object, and one made with `mergeCellsWithoutStyle` left B1
    // italic while C1 took A1's bold (4.4.0 measured, 2026-12-06).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('A1').font = { bold: true };
    ws.mergeCells('A1:B1');
    ws.getCell('C1').font = { italic: true };
    ws.getCell('C1').merge(ws.getCell('A1'), true);
    expect([ws.getCell('B1').font, ws.getCell('C1').font]).toEqual([
      { bold: true },
      { italic: true },
    ]);
    // B1 still shows the master's format object, so a part written into
    // A1 reaches it; C1 kept its own and stays out of the group.
    ws.getCell('A1').font = { bold: true, size: 20 };
    expect([ws.getCell('B1').font, ws.getCell('C1').font]).toEqual([
      { bold: true, size: 20 },
      { italic: true },
    ]);
    const other = wb.addWorksheet('T');
    other.getCell('A1').value = 'tl';
    other.getCell('A1').font = { bold: true };
    other.getCell('B1').font = { italic: true };
    other.mergeCellsWithoutStyle('A1:B1');
    other.getCell('C1').merge(other.getCell('A1'));
    expect([other.getCell('B1').font, other.getCell('C1').font]).toEqual([
      { italic: true },
      { bold: true },
    ]);
    // The cell taken in joins the master's group, which the block that
    // kept each format never had: writing one part into A1 reaches C1
    // and leaves B1 alone — ExcelJS shows the same, since its `merge`
    // hands the cell the master's format object (4.4.0 measured).
    other.getCell('A1').font = { bold: true, size: 20 };
    expect([other.getCell('B1').font, other.getCell('C1').font]).toEqual([
      { italic: true },
      { bold: true, size: 20 },
    ]);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([back.core.merges, back.getCell('B1').font]).toEqual([
      ['A1:C1'],
      { bold: true, size: 20 },
    ]);
  });

  it('keeps the value of the cell it is told to merge to', async () => {
    // The cell `cell.merge` is given holds what the block shows, so it
    // is never one of the cells the merge empties — even when the box
    // around it and the new cell starts somewhere else. ExcelJS leaves
    // its value alone too (4.4.0 measured, 2026-12-06).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').value = 'm';
    ws.getCell('A1').merge(ws.getCell('B2'));
    expect([ws.core.merges, ws.core.cell('B2').value]).toEqual([
      ['A1:B2'],
      { kind: 'string', value: 'm' },
    ]);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([back.core.merges, back.core.cell('B2').value]).toEqual([
      ['A1:B2'],
      { kind: 'string', value: 'm' },
    ]);
  });

  it('leaves the other merges of the file where they were', async () => {
    // A block grows by having its range changed, not by coming apart
    // and being written again: the file keeps the merges in the order
    // it had them, and a refused grow changes nothing at all.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B1');
    ws.getCell('E1').value = 'e';
    ws.mergeCells('E1:F1');
    expect(() => ws.getCell('E1').merge(ws.getCell('A1'))).toThrow(
      /overlaps the merged range E1:F1/,
    );
    expect(ws.core.merges).toEqual(['A1:B1', 'E1:F1']);
    ws.getCell('C1').merge(ws.getCell('A1'));
    expect(ws.core.merges).toEqual(['A1:C1', 'E1:F1']);
    expect((await reread(wb)).getWorksheet('S')!.core.merges).toEqual([
      'A1:C1',
      'E1:F1',
    ]);
  });

  it('gives the new cell the block\u2019s format, not a covered cell\u2019s', () => {
    // `C1.merge(B1)` where B1 is covered: the block grows, so what C1
    // shows is the block's top-left cell — and it is that cell's format
    // object it has to share, not the covered cell's own.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').font = { italic: true };
    ws.mergeCellsWithoutStyle('A1:B1');
    ws.getCell('C1').merge(ws.getCell('B1'));
    expect([ws.getCell('C1').master.address, ws.getCell('C1').font]).toEqual([
      'A1',
      { bold: true },
    ]);
    ws.getCell('B1').font = { italic: true, size: 20 };
    expect(ws.getCell('C1').font).toEqual({ bold: true });
    ws.getCell('A1').font = { bold: true, size: 30 };
    expect(ws.getCell('C1').font).toEqual({ bold: true, size: 30 });
  });

  it('keeps what the block held when it grows up and to the left', async () => {
    // The box around the master and the new cell can start outside the
    // block, and then the merge's top-left cell is not the one holding
    // the value. ExcelJS writes that file too (the value stays in B2,
    // 4.4.0 measured, 2026-12-06) and Excel opens it without repair,
    // showing the top-left cell: empty.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').value = 'm';
    ws.mergeCells('B2:C3');
    ws.getCell('A1').merge(ws.getCell('B2'));
    // The block's cells keep what they hold, so `m` is still in B2 —
    // where nothing shows it, since the merge now reads from A1.
    expect([
      ws.core.merges,
      ws.getCell('C3').value,
      ws.getCell('C3').master.address,
    ]).toEqual([['A1:C3'], null, 'A1']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['A1:C3']);
  });

  it('does nothing where the cell is in the block already', () => {
    // ExcelJS writes the same block again and nothing changes (4.4.0
    // measured, 2026-12-06).
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B2');
    const edits = ws.core.edits;
    ws.getCell('B2').merge(ws.getCell('A1'));
    expect([ws.core.merges, ws.core.edits]).toEqual([['A1:B2'], edits]);
  });

  it('takes the link off a cell the block grows over', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B1');
    ws.getCell('C1').value = { text: 'site', hyperlink: 'https://x.test' };
    ws.getCell('C1').merge(ws.getCell('A1'));
    // A covered cell holds nothing of its own, its link included — the
    // same as one the merge covered from the start.
    expect([ws.getCell('C1').value, ws.getCell('C1').hyperlink]).toEqual([
      'tl',
      undefined,
    ]);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('C1').hyperlink).toBeUndefined();
  });

  it('leaves no merge behind when the first block cannot be made', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A2').value = 'tl';
    ws.getCell('A2').font = { bold: true };
    ws.core.cell('C1').value = {
      kind: 'formula',
      formula: 'ROW(C1:C2)',
      array: { ref: 'C1:C2' },
    };
    // Nothing was merged here before, so the refusal has no block to
    // put back — the merge it had just made goes instead.
    expect(() => ws.getCell('C2').merge(ws.getCell('A2'))).toThrow(
      /array formula/,
    );
    expect([ws.core.merges, ws.getCell('A2').value]).toEqual([[], 'tl']);
    expect((await reread(wb)).getWorksheet('S')!.core.merges).toEqual([]);
  });

  it('puts the block back when a cell it would take in cannot be emptied', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A2').value = 'tl';
    // A format the covered cells have to take, which is what the array
    // formula below turns down.
    ws.getCell('A2').font = { bold: true };
    ws.mergeCells('A2:B2');
    // An array formula's inner cells cannot be given a format of their
    // own, and this one's first cell stays outside the grown block, so
    // the block is turned down half-way through — after the core has
    // taken the old one apart.
    ws.core.cell('C1').value = {
      kind: 'formula',
      formula: 'ROW(C1:C2)',
      array: { ref: 'C1:C2' },
    };
    expect(() => ws.getCell('C2').merge(ws.getCell('A2'))).toThrow(
      /array formula/,
    );
    expect([ws.core.merges, ws.getCell('B2').value]).toEqual([['A2:B2'], 'tl']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['A2:B2']);
  });

  it('says which block a cell is in, and which it is not', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const other = wb.addWorksheet('T');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B2');
    ws.getCell('D1').value = 'alone';
    // The top-left cell holds the block rather than being held by it, so
    // it says no — ExcelJS gives `false` there too (4.4.0 measured).
    expect([
      ws.getCell('B2').isMergedTo(ws.getCell('A1')),
      ws.getCell('A1').isMergedTo(ws.getCell('A1')),
      ws.getCell('B2').isMergedTo(ws.getCell('B1')),
      ws.getCell('D1').isMergedTo(ws.getCell('A1')),
      ws.getCell('B2').isMergedTo(other.getCell('A1')),
    ]).toEqual([true, false, false, false, false]);
  });

  it('refuses the merges a file cannot hold', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const other = wb.addWorksheet('T');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B2');
    ws.getCell('D4').value = 'two';
    ws.mergeCells('D4:E5');
    // Two merges may not overlap. ExcelJS writes both blocks and Excel
    // repairs the file; here the block it had stays as it was.
    expect(() => ws.getCell('B2').merge(ws.getCell('D4'))).toThrow(/overlaps/);
    expect(ws.core.merges).toEqual(['A1:B2', 'D4:E5']);
    expect(ws.getCell('D4').value).toBe('two');
    expect(ws.getCell('E5').master.address).toBe('D4');
    // A cell merged to itself is one cell, which is no merge — ExcelJS
    // writes `A1:A1`, which Excel repairs.
    ws.getCell('G1').value = 'one';
    ws.getCell('G1').merge(ws.getCell('G1'));
    expect(ws.core.merges).toEqual(['A1:B2', 'D4:E5']);
    expect(() => ws.getCell('A1').merge(other.getCell('A1'))).toThrow(
      /different sheets/,
    );
    // The same refusal where the block kept each cell's own format, so
    // there is no shared one to put back either.
    ws.getCell('H1').value = 'three';
    ws.mergeCellsWithoutStyle('H1:I1');
    expect(() => ws.getCell('B2').merge(ws.getCell('H1'))).toThrow(/overlaps/);
    expect(ws.core.merges).toEqual(['A1:B2', 'D4:E5', 'H1:I1']);
    expect(ws.getCell('I1').master.address).toBe('H1');
  });

  it('grows the block a covered master is in, rather than crossing it', () => {
    // ExcelJS wrote `A1:B1` and `B1:C1` here — two blocks sharing B1,
    // which Excel repairs (4.4.0 measured, 2026-12-06). The block B1 is
    // in grows instead, which is the file Excel would have written.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B1');
    ws.getCell('C1').merge(ws.getCell('B1'));
    expect([ws.core.merges, ws.getCell('C1').master.address]).toEqual([
      ['A1:C1'],
      'A1',
    ]);
  });

  it('says so for the parts of a merge compat does not carry', () => {
    const cell = new Workbook().addWorksheet('S').getCell('A1');
    // `cell.unmerge()` takes one covered cell out of its block and
    // leaves the rest merged, which a file cannot say: the block stays
    // written until every covered cell is out. `ws.unMergeCells` takes
    // the block apart, which is what Excel does.
    expect(() => (cell as unknown as Record<string, unknown>).unmerge).toThrow(
      /does not support/,
    );
  });
});
