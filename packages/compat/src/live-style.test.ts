/** What ExcelJS 4.4.0 did with the same lines was measured 2027-01-02. */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

const RED = { argb: 'FFFF0000' };
const GREEN = { argb: 'FF00FF00' };
const font = (size: number) => ({ name: 'Arial', size });
const sheet = () => new Workbook().addWorksheet('S');

describe('a cell’s format changed in place', () => {
  it('reaches the cell, part by part', async () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.font = { ...font(10), color: RED };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: RED };
    cell.border = { top: { style: 'thin' }, left: { style: 'thin' } };
    cell.alignment = { horizontal: 'left' };
    cell.protection = { locked: false };
    cell.font.bold = true;
    cell.font.color!.argb = GREEN.argb;
    (cell.fill as { fgColor: { argb: string } }).fgColor.argb = GREEN.argb;
    cell.border.left!.style = 'thick';
    delete cell.border.top;
    cell.alignment.wrapText = true;
    cell.protection.hidden = true;
    cell.style.numFmt = '0.00';
    const book = new Workbook();
    await book.xlsx.load(await ws.workbook.xlsx.writeBuffer());
    for (const at of [cell, book.getWorksheet('S')!.getCell('A1')])
      expect(at.style).toEqual({
        numFmt: '0.00',
        font: { ...font(10), color: GREEN, bold: true },
        fill: { type: 'pattern', pattern: 'solid', fgColor: GREEN },
        border: { left: { style: 'thick' } },
        alignment: { horizontal: 'left', wrapText: true },
        protection: { locked: false, hidden: true },
      });
  });

  it('is one object for as long as it stands', () => {
    const cell = sheet().getCell('A1');
    cell.font = font(10);
    expect(cell.font).toBe(cell.font);
    expect(cell.style).toBe(cell.style);
    expect(cell.style.font).toBe(cell.font);
    const held = cell.font;
    cell.style = { ...cell.style, numFmt: '0' };
    held.bold = true;
    expect(cell.font).toEqual({ ...font(10), bold: true });
    cell.font = held;
    held.size = 12;
    const { style } = cell;
    cell.style = style;
    cell.style.font!.italic = true;
    expect(cell.font).toEqual({ ...font(12), bold: true, italic: true });
  });

  it('leaves the cell alone once another format is in its place', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.font = font(10);
    const old = cell.font;
    cell.font = font(20);
    old.bold = true;
    expect([old, cell.font]).toEqual([{ ...font(10), bold: true }, font(20)]);
    const { style } = cell;
    cell.style = { font: font(30) };
    style.font!.bold = true;
    style.numFmt = '0';
    delete style.fill;
    expect(style).toEqual({ font: { ...font(20), bold: true }, numFmt: '0' });
    expect(cell.style).toEqual({ font: font(30) });
    // Two cells can so be given each other's.
    const other = ws.getCell('B1');
    other.font = font(5);
    const mine = cell.font;
    cell.font = other.font;
    other.font = mine;
    expect([cell.font, other.font]).toEqual([font(5), font(30)]);
  });

  it('changes only the cell, though it was given another’s', () => {
    const ws = sheet();
    const [a, b] = [ws.getCell('A1'), ws.getCell('B1')];
    a.font = font(10);
    b.font = a.font;
    b.font.bold = true;
    b.style.fill = { type: 'pattern', pattern: 'solid', fgColor: RED };
    expect(a.style).toEqual({ font: font(10) });
    // A row's, too: ExcelJS changes the row and every cell of it here.
    ws.getRow(2).font = font(10);
    ws.getCell('A2').value = ws.getCell('B2').value = 1;
    ws.getCell('A2').font!.bold = true;
    expect(ws.getCell('B2').font).toEqual(font(10));
    expect(ws.getRow(2).font).toEqual(font(10));
  });

  it('goes by the whole style, which follows the parts', () => {
    const cell = sheet().getCell('A1');
    const { style } = cell;
    expect(style).toEqual({});
    style.font = font(10);
    style.numFmt = '0';
    style.font.bold = true;
    expect(cell.font).toEqual({ ...font(10), bold: true });
    cell.font = font(12);
    expect(style.font).toEqual(font(12));
    delete style.numFmt;
    Object.assign(style, { fill: undefined });
    expect(style).toEqual({ font: font(12) });
    expect(cell.numFmt).toBeUndefined();
    // A name no format has is kept on the object, and not in the sheet.
    Object.assign(style, { foo: 1 });
    expect(cell.style).toBe(style);
    expect(Object.assign({}, style)).toEqual({ font: font(12), foo: 1 });
  });

  it('shows on the whole of a merged block', () => {
    const ws = sheet();
    ws.mergeCells('A1:B1');
    ws.getCell('B1').style.font = font(10);
    ws.getCell('B1').font!.bold = true;
    ws.getCell('B1').style.numFmt = '0';
    for (const at of ['A1', 'B1'])
      expect(ws.getCell(at).style).toEqual({
        font: { ...font(10), bold: true },
        numFmt: '0',
      });
  });

  it('is refused, and undone, where the sheet takes no such format', () => {
    const cell = sheet().getCell('A1');
    cell.font = font(10);
    expect(() => (cell.font!.size = 0)).toThrow(/font.size/);
    expect(() => (cell.style.font = { size: 0 })).toThrow(/font.size/);
    expect(cell.style).toEqual({ font: font(10) });
  });

  it('is refused on an object read before the cell changed elsewhere', () => {
    const ws = sheet();
    ws.getCell('A1').font = font(10);
    const held = ws.getCell('A1').font!;
    ws.getCell('A1').font!.bold = true;
    expect(() => (held.italic = true)).toThrow(
      'the font of A1 has changed since this object was read from it',
    );
    // What is read whole goes on, since each part of it is asked anew.
    const cell = ws.getCell('A1');
    const { style } = cell;
    ws.getCell('A1').numFmt = '0';
    expect(cell.style).not.toBe(style);
    style.numFmt = '0.0';
    expect([style.numFmt, cell.numFmt]).toEqual(['0.0', '0.0']);
  });

  it('never lands on the cell that came to be there', () => {
    const ws = sheet();
    for (const row of [1, 2, 3]) {
      ws.getCell(row, 1).value = row;
      ws.getCell(row, 1).font = font(10);
    }
    const cell = ws.getCell('A2');
    const held = cell.font!;
    ws.spliceRows(1, 1);
    expect(() => (held.bold = true)).toThrow(/has changed since/);
    expect(cell.font).toEqual(font(10));
    cell.font!.bold = true;
    expect([1, 2].map((row) => ws.getCell(row, 1).font)).toEqual([
      font(10),
      { ...font(10), bold: true },
    ]);
  });
});

describe.each(['row', 'column'])('a %s’s format changed in place', (kind) => {
  const setUp = () => {
    const ws = sheet();
    const cell = (at: number) =>
      kind === 'row' ? ws.getCell(1, at) : ws.getCell(at, 1);
    for (const at of [1, 2]) cell(at).value = at;
    const holder = kind === 'row' ? ws.getRow(1) : ws.getColumn(1);
    /** The fonts of the two cells, one made now, and the holder's own. */
    const fonts = () => {
      cell(5).value = 5;
      return [cell(1).font, cell(2).font, cell(5).font, holder.font];
    };
    return { cell, holder, fonts };
  };
  const bold = { ...font(10), bold: true };

  it('reaches the cells that have it still', () => {
    const { cell, holder, fonts } = setUp();
    holder.font = font(10);
    cell(2).font = font(20);
    holder.font.bold = true;
    expect(fonts()).toEqual([bold, font(20), bold, bold]);
    holder.alignment = { horizontal: 'left' };
    holder.alignment.wrapText = true;
    expect(cell(1).alignment).toEqual({ horizontal: 'left', wrapText: true });
  });

  it('reaches later cells alone where it is assigned to the style', () => {
    const { holder, fonts } = setUp();
    holder.font = font(10);
    holder.style.font = font(30);
    expect(fonts()).toEqual([font(10), font(10), font(30), font(30)]);
  });

  it('can be taken out of the style', () => {
    const { holder, fonts } = setUp();
    holder.font = font(10);
    holder.style.font!.bold = true;
    delete holder.style.font;
    expect(fonts()).toEqual([bold, bold, undefined, undefined]);
  });

  it('is refused on an object read before it changed elsewhere', () => {
    const { cell, holder } = setUp();
    holder.font = font(10);
    const held = holder.font;
    const ws = cell(1).worksheet;
    (kind === 'row' ? ws.getRow(1) : ws.getColumn(1)).font = font(20);
    expect(() => (held.bold = true)).toThrow(`the font of ${kind} 1 has`);
  });

  it('leaves the cells alone that never had it', () => {
    const { holder, fonts } = setUp();
    holder.style = { font: font(10) };
    holder.font!.bold = true;
    expect(fonts()).toEqual([undefined, undefined, bold, bold]);
  });
});
