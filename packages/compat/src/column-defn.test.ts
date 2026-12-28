import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('column.defn', () => {
  it('says what an untouched column carries', () => {
    // ExcelJS 4.4.0 (2026-12-07): the keys in this order, and a column
    // nobody has touched hands over an empty format, not hidden and in
    // no group.
    const ws = sheet();
    const defn = ws.getColumn(2).defn;
    expect(Object.keys(defn)).toEqual([
      'header',
      'key',
      'width',
      'style',
      'hidden',
      'outlineLevel',
    ]);
    expect(defn).toEqual({
      header: undefined,
      key: undefined,
      width: undefined,
      style: {},
      hidden: false,
      outlineLevel: 0,
    });
  });

  it('hands over a fresh object each time, which reaches nothing', () => {
    // ExcelJS 4.4.0 (2026-12-07): unlike a cell's model, a column's
    // definition is built on the spot, so writing to it is lost.
    const ws = sheet();
    const column = ws.getColumn(1);
    column.width = 12;
    const defn = column.defn;
    expect(defn).not.toBe(column.defn);
    defn.width = 40;
    expect(column.width).toBe(12);
  });

  it('carries the column it is read off', () => {
    const ws = sheet();
    const column = ws.getColumn(3);
    column.key = 'amount';
    column.width = 18;
    column.hidden = true;
    column.outlineLevel = 2;
    column.style = { font: { bold: true } };
    column.header = ['Amount', 'KRW'];
    expect(column.defn).toEqual({
      header: ['Amount', 'KRW'],
      key: 'amount',
      width: 18,
      style: { font: { bold: true } },
      hidden: true,
      outlineLevel: 2,
    });
  });

  it('takes a whole definition, format before header', () => {
    // ExcelJS 4.4.0 (2026-12-07): the header's text is written into the
    // first rows after the format is on the column, so those cells show
    // it.
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = {
      header: ['One', 'Two'],
      key: 'id',
      width: 25,
      style: { font: { italic: true } },
      hidden: true,
      outlineLevel: 1,
    };
    expect(column.width).toBe(25);
    expect(column.key).toBe('id');
    expect(column.hidden).toBe(true);
    expect(column.outlineLevel).toBe(1);
    expect(ws.getCell('B1').value).toBe('One');
    expect(ws.getCell('B2').value).toBe('Two');
    expect(ws.getCell('B1').font).toEqual({ italic: true });
  });

  it('takes its own definition back without changing a thing', () => {
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = { header: 'H', key: 'k', style: { font: { bold: true } } };
    const before = column.defn;
    column.defn = before;
    expect(column.defn).toEqual(before);
    // A definition with no width leaves the column with none, as the
    // file does — ExcelJS puts 9 on it in memory and writes no `<col>`.
    expect(column.width).toBeUndefined();
  });

  it('hides the column for anything true-like', () => {
    // ExcelJS 4.4.0 (2026-12-07): the setter is `_hidden = !!value.hidden`.
    const ws = sheet();
    ws.getColumn(2).defn = { hidden: 'yes' as unknown as boolean };
    expect(ws.getColumn(2).hidden).toBe(true);
  });

  it('refuses a definition that is not an object', () => {
    const ws = sheet();
    expect(() => {
      ws.getColumn(1).defn = 5 as never;
    }).toThrow(/is an object/);
  });

  it('takes the definition away, leaving the hiding and the cells', () => {
    // ExcelJS 4.4.0 (2026-12-07): `null` deletes the header, the key and
    // the width, empties the format and flattens the outline; the hidden
    // flag and the header's cells stay as they are.
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = {
      header: 'Head',
      key: 'k',
      width: 30,
      style: { font: { bold: true } },
      hidden: true,
      outlineLevel: 2,
    };
    column.defn = null;
    expect(column.defn).toEqual({
      header: undefined,
      key: undefined,
      width: undefined,
      style: {},
      hidden: true,
      outlineLevel: 0,
    });
    expect(ws.getCell('B1').value).toBe('Head');
  });

  it('empties the column for a definition that says nothing', () => {
    // ExcelJS 4.4.0 (2026-12-07): a bare definition leaves the old
    // header's cells where they are, hiding included in what it clears.
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = {
      header: ['A', 'B'],
      key: 'k',
      width: 30,
      hidden: true,
      outlineLevel: 2,
    };
    column.defn = {};
    expect(column.defn).toEqual({
      header: undefined,
      key: undefined,
      width: undefined,
      style: {},
      hidden: false,
      outlineLevel: 0,
    });
    expect([ws.getCell('B1').value, ws.getCell('B2').value]).toEqual([
      'A',
      'B',
    ]);
  });

  it('leaves the column as it was when the format is refused', () => {
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = { header: 'Head', key: 'k', width: 30, outlineLevel: 1 };
    expect(() => {
      column.defn = {
        header: 'Other',
        style: { numFmt: 5 as unknown as string },
      };
    }).toThrow(/numberFormat/);
    expect(column.defn).toEqual({
      header: 'Head',
      key: 'k',
      width: 30,
      style: {},
      hidden: false,
      outlineLevel: 1,
    });
    expect(ws.getCell('B1').value).toBe('Head');
  });

  it('puts the merge’s own cell back when the header is refused', () => {
    // The header of a covered cell is written through to the merge's
    // cell, which is not in the column at all.
    const ws = sheet();
    ws.getCell('A1').value = 'master';
    ws.mergeCells('A1:B1');
    ws.getCell('A2').value = {
      formula: 'ROW()',
      ref: 'A2:B2',
      shareType: 'array',
      result: 2,
    };
    expect(() => {
      ws.getColumn(2).defn = { header: ['One', 'Two'] };
    }).toThrow(/inside the array formula/);
    expect(ws.getCell('A1').value).toBe('master');
  });

  it('leaves another column’s key alone when it is refused', () => {
    // Giving a column a key takes that key off whichever column had
    // it, so a refusal has to put every key back, not only this
    // column's.
    const ws = sheet();
    ws.getColumn(1).key = 'id';
    expect(() => {
      ws.getColumn(2).defn = { key: 'id', width: -1 };
    }).toThrow(/column width/);
    expect(ws.getColumn(1).key).toBe('id');
    expect(ws.getColumn('id').number).toBe(1);
    ws.addRow({ id: 42 });
    expect(ws.getCell('A1').value).toBe(42);
  });

  it('leaves the sheet’s columns alone when it is refused', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'a';
    expect(() => {
      ws.getColumn(8).defn = { width: -1 };
    }).toThrow(/column width/);
    expect(ws.columns.length).toBe(1);
  });

  it('leaves a header cell that was written over since', () => {
    // ExcelJS 4.4.0 (2026-12-07): its setter writes the header's text
    // into the cells again, so the same definition put straight back
    // turns `B1` into "Old" once more. A definition put back must not
    // throw away what is in the sheet.
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = { header: 'Old' };
    ws.getCell('B1').value = { text: 'Edited', hyperlink: 'https://x.test' };
    const defn = column.defn;
    column.defn = defn;
    expect(ws.getCell('B1').value).toEqual({
      text: 'Edited',
      hyperlink: 'https://x.test',
    });
    // A header that says something else does write.
    column.defn = { header: 'New' };
    expect(ws.getCell('B1').value).toBe('New');
  });

  it('keeps a width of 0, which is how a column is hidden', () => {
    // The core reads `hidden` off a width of `0` as well, so unhiding
    // such a column is what takes the width away. ExcelJS writes
    // `<col customWidth="1"/>` with no width at all here — the 0 is
    // lost either way (4.4.0 measured, 2026-12-07) — so there is no
    // oracle to follow, and keeping what was asked for wins.
    const ws = sheet();
    ws.getColumn(2).defn = { width: 0 };
    expect(ws.getColumn(2).width).toBe(0);
    expect(ws.getColumn(2).hidden).toBe(true);
    // A definition that asks for both still hides it.
    ws.getColumn(3).defn = { width: 0, hidden: true };
    expect([ws.getColumn(3).width, ws.getColumn(3).hidden]).toEqual([0, true]);
    // And one that asks for a width unhides a column hidden by hand.
    ws.getColumn(4).hidden = true;
    ws.getColumn(4).defn = { width: 12 };
    expect(ws.getColumn(4).hidden).toBe(false);
  });

  it('takes the width away with the rest, hiding by hand aside', () => {
    // ExcelJS 4.4.0 (2026-12-07): `defn = null` deletes the width, so a
    // column hidden only by a width of `0` comes back — but one hidden
    // by the flag stays hidden.
    const ws = sheet();
    ws.getColumn(2).width = 0;
    ws.getColumn(2).defn = null;
    expect([ws.getColumn(2).width, ws.getColumn(2).hidden]).toEqual([
      undefined,
      false,
    ]);
    ws.getColumn(3).hidden = true;
    ws.getColumn(3).defn = null;
    expect(ws.getColumn(3).hidden).toBe(true);
  });

  it('writes the hiding a definition asks for beside a width of 0', () => {
    // ExcelJS 4.4.0 (2026-12-08): `{width: 0, hidden: true}` writes
    // `hidden="1"`, and `defn = null` afterwards keeps it. The width of
    // `0` hides the column here too, so what the flag answers for is
    // what is left once the width goes.
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = { width: 0, hidden: true };
    expect(column.hidden).toBe(true);
    column.defn = null;
    expect([column.width, column.hidden]).toEqual([undefined, true]);
    // A column already hidden by a width of `0` alone is the one case
    // this cannot answer: its own definition read back says the same
    // thing, and putting a definition straight back changes nothing.
    const other = ws.getColumn(3);
    other.width = 0;
    other.defn = { width: 0, hidden: true };
    other.defn = null;
    expect([other.width, other.hidden]).toEqual([undefined, false]);
  });

  it('hides a column the written width stops hiding', () => {
    // The column was hidden by a width of `0`, and the definition
    // takes that width away — so the hiding it asks for is the flag's
    // to carry, whatever the column looked like before.
    const ws = sheet();
    const wide = ws.getColumn(2);
    wide.width = 0;
    wide.defn = { width: 12, hidden: true };
    expect([wide.width, wide.hidden]).toEqual([12, true]);
    const bare = ws.getColumn(3);
    bare.width = 0;
    bare.defn = { hidden: true };
    expect([bare.width, bare.hidden]).toEqual([undefined, true]);
  });

  it('puts the format back when the header’s cell is refused', () => {
    const ws = sheet();
    const column = ws.getColumn(2);
    column.defn = { header: 'Head', width: 30 };
    ws.getCell('A2').value = {
      formula: 'ROW()',
      ref: 'A2:B2',
      shareType: 'array',
      result: 1,
    };
    expect(() => {
      column.defn = {
        header: ['Other', 'Second'],
        style: { font: { bold: true } },
      };
    }).toThrow(/inside the array formula/);
    // The format went on the column before the header's cells, so it is
    // the rollback that takes it off again.
    expect(column.defn).toEqual({
      header: 'Head',
      key: undefined,
      width: 30,
      style: {},
      hidden: false,
      outlineLevel: 0,
    });
    expect(ws.getCell('B1').value).toBe('Head');
  });
});
