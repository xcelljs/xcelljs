import { describe, expect, it } from 'vitest';

import { Order, OrderGlance, inOrder } from './order';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

describe('Order', () => {
  /** Rows as `number: cells`, an empty string for one that says nothing. */
  function said(...rows: [row: string, ...cells: string[]][]) {
    const order = new Order();
    for (const [row, ...cells] of rows) {
      order.rowOpens(row || undefined);
      for (const cell of cells) order.cellOpens(cell || undefined);
    }
    return order.said;
  }

  it('has nothing to say of rows and cells in order', () => {
    expect(
      said(['1', 'A1', 'C1'], ['', '', ''], ['5', '', 'C5'], ['7']),
    ).toBeUndefined();
  });

  it('takes a row written again right after for more of the same', () => {
    expect(said(['5', 'B5'], ['5', 'A5', 'B5'])).toBeUndefined();
  });

  it('measures a row against the highest so far, and counts the rest', () => {
    expect(said(['1'], ['5'], ['2'], ['3'], ['6'])).toEqual({
      where: 'row[@r="2"]',
      message: 'row 2 comes after row 5 (and 1 more like it)',
      plain: true,
    });
  });

  it('measures a cell against the furthest right so far', () => {
    expect(said(['3', 'D3', 'B3', 'E3'])).toEqual({
      where: 'row/c[@r="B3"]',
      message: 'B3 comes after D3',
      plain: true,
    });
  });

  it.each([
    [['D4', 'D4'], 'D4 is written twice'],
    [['A4', 'D4', 'A4'], 'A4 is written twice'],
  ])('will not choose between the values of %j', (cells, message) => {
    expect(said(['4', ...cells])).toMatchObject({ message, plain: false });
  });

  it('counts on from the one before, left out or not', () => {
    expect(said(['5'], ['2'], [''])).toEqual({
      where: 'row[@r="2"]',
      message: 'row 2 comes after row 5 (and 1 more like it)',
      plain: false,
    });
    expect(said(['', 'D1', 'B1', ''])).toMatchObject({
      message: 'B1 comes after D1 (and 1 more like it)',
      plain: false,
    });
    // The first one out of order may be one that says nothing.
    expect(said(['3', 'C3', 'E3', 'D3', ''])?.message).toContain('1 more');
    const order = new Order();
    order.rowOpens('9');
    order.rowOpens('0');
    expect(order.said).toBeUndefined();
  });

  it('names no address where the file has none', () => {
    const order = new Order();
    order.rowOpens('2');
    order.cellOpens('XFD2');
    order.cellOpens('A2');
    order.rowOpens('1');
    expect(order.said?.where).toBe('row/c[@r="A2"]');
    // `x` is no address, so the cell is the one after `A3`, and then `B3`.
    expect(said(['3', 'A3', '', 'B3'])?.where).toBe('row/c[@r="B3"]');
  });

  it('leaves a sheet with a shared formula as it is', () => {
    const order = new Order();
    order.rowOpens('2');
    order.sharedOpens();
    order.rowOpens('1');
    expect(order.said?.plain).toBe(false);
  });
});

describe('OrderGlance', () => {
  function sees(text: string, size = text.length): boolean {
    const glance = new OrderGlance();
    for (let at = 0; at < text.length; at += size)
      if (glance.sees(text.slice(at, at + size))) return true;
    // Whatever was held back ends with the sheet.
    return glance.sees('</worksheet><');
  }

  it.each([
    [
      '<?xml version="1.0"?><cols><col min="1"/></cols><row r="1"><c r="Z1"/><c r="AA1" s="1"><v>1</v></c></row><row r="1"><c r="A1"/></row><x:row r="10"><x:c r="B10"/></x:row>',
      false,
    ],
    ['<row r="5"/><row r="2"/>', true],
    ['<row r="5"><c r="B5"/><c r="A5"/></row>', true],
    ['<row r="5"><c r="AA5"/><c r="B5"/></row>', true],
    ['<row r="5"><c r="B5"/><c r="B5"/></row>', true],
    // Not how it is usually written, so it has to be read to know.
    ['<row spans="1:2" r="5"></row>', true],
    ['<row r="5"><c/></row>', true],
    ["<row r='5'/>", true],
    ['<row r="5"><!-- <row r="6"> --></row>', true],
    ['<row r="5"><?x <row r="6">?></row>', true],
  ])('looks at %s', (text, may) => {
    for (const size of [1, 7, 30, text.length])
      expect([size, sees(text, size)]).toEqual([size, may]);
  });

  it('holds no more than a tag needs', () => {
    const glance = new OrderGlance();
    expect(glance.sees(`<row r="5" s="${'9'.repeat(200)}`)).toBe(false);
    expect(glance.sees('9'.repeat(200))).toBe(false);
    expect(glance.sees('"/><row r="4"/><')).toBe(true);
    // Too long a name to know what it is of.
    expect(new OrderGlance().sees(`<${'p'.repeat(200)}`)).toBe(true);
  });
});

describe('inOrder', () => {
  const sheet = (rows: string) =>
    `<worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData><extLst><row r="1"/></extLst></worksheet>`;

  it('puts rows and cells in each other’s places, and nothing else', () => {
    expect(
      inOrder(
        sheet(
          ' <row r="5" ht="9"><!--a--><c r="C5"><v>3</v></c>\n<c r="A5"/><extLst><c r="A1"/></extLst></row><!--b--><row r="2"/> <row r="5"><c r="B5"/></row>',
        ),
      ),
    ).toBe(
      sheet(
        ' <row r="2"/><!--b--><row r="5" ht="9"><!--a--><c r="A5"/>\n<c r="C5"><v>3</v></c><extLst><c r="A1"/></extLst></row> <row r="5"><c r="B5"/></row>',
      ),
    );
  });

  it('goes by what a prefix stands for', () => {
    const text = (rows: string) =>
      `<x:worksheet xmlns:x="${MAIN}" xmlns:y="urn:y"><x:sheetData>${rows}</x:sheetData></x:worksheet>`;
    expect(inOrder(text('<x:row r="2"/><y:row r="9"/><x:row r="1"/>'))).toBe(
      text('<x:row r="1"/><y:row r="9"/><x:row r="2"/>'),
    );
  });
});
