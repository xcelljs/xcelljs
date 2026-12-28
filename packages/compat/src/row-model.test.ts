import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('row.model', () => {
  it('says nothing of a row with no cells and no height', () => {
    // ExcelJS 4.4.0 (2026-12-07): `null` for an untouched row and for
    // one given only a format, and a model as soon as it has a height.
    const ws = sheet();
    expect(ws.getRow(1).model).toBeNull();
    ws.getRow(1).font = { bold: true };
    expect(ws.getRow(1).model).toBeNull();
    ws.getRow(1).height = 20;
    expect(ws.getRow(1).model).toEqual({
      cells: [],
      number: 1,
      min: 0,
      max: 0,
      height: 20,
      style: { font: { bold: true } },
      hidden: false,
      outlineLevel: 0,
      collapsed: false,
    });
  });

  it('hands over the row as ExcelJS reads one, in that order', () => {
    // ExcelJS 4.4.0 (2026-12-07): the keys in this order, `min` and
    // `max` the first and last column the row stores a cell at — a cell
    // holding only a format of its own counted in.
    const ws = sheet();
    ws.getCell('B3').value = 1;
    ws.getCell('D3').font = { italic: true };
    const row = ws.getRow(3);
    row.height = 15;
    row.hidden = true;
    row.outlineLevel = 2;
    const model = row.model!;
    expect(Object.keys(model)).toEqual([
      'cells',
      'number',
      'min',
      'max',
      'height',
      'style',
      'hidden',
      'outlineLevel',
      'collapsed',
    ]);
    expect([model.number, model.min, model.max]).toEqual([3, 2, 4]);
    expect([model.height, model.hidden, model.outlineLevel]).toEqual([
      15,
      true,
      2,
    ]);
    expect(model.cells.map((cell) => cell.address)).toEqual(['B3', 'D3']);
  });

  it('is a fresh object holding the cells’ own handles', () => {
    // ExcelJS 4.4.0 (2026-12-07): two reads were different objects and
    // `model.height = 40` did nothing, but `model.cells[0].value = 99`
    // reached the cell.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    const row = ws.getRow(1);
    expect(row.model).not.toBe(row.model);
    const model = row.model!;
    model.height = 40;
    expect(row.height).toBeUndefined();
    model.cells[0]!.value = 99;
    expect(ws.getCell('A1').value).toBe(99);
  });

  it('counts the cells a merge covers, as ExcelJS’s row does', () => {
    // ExcelJS 4.4.0 (2026-12-07): the covered cell was in the row as a
    // `MergeValue`, and `max` reached it.
    const ws = sheet();
    ws.getCell('A1').value = 'merged';
    ws.mergeCells('A1:C1');
    const model = ws.getRow(1).model!;
    expect(model.cells.map((cell) => [cell.address, cell.type])).toEqual([
      ['A1', 3],
      ['B1', 1],
      ['C1', 1],
    ]);
    expect(model.max).toBe(3);
  });

  it('is refused when it is another row’s, or no object', () => {
    const ws = sheet();
    ws.getCell('A1').value = 1;
    expect(() => {
      ws.getRow(1).model = 5 as never;
    }).toThrow(/is an object/);
    expect(() => {
      ws.getRow(1).model = { ...ws.getRow(1).model!, number: 2 };
    }).toThrow(/row 2’s, not row 1’s/);
  });

  it('takes its own model back without changing a thing', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'a';
    ws.getCell('C1').font = { bold: true };
    ws.mergeCells('D1:E1');
    ws.getCell('D1').value = 'merged';
    const row = ws.getRow(1);
    row.height = 22;
    const before = JSON.stringify(row.model);
    row.model = row.model!;
    expect(JSON.stringify(row.model)).toBe(before);
    // ExcelJS builds the row's cells afresh and skips the covered ones,
    // so putting the model back throws the merge away (4.4.0 measured,
    // 2026-12-07). A model put straight back must not.
    expect(ws.getCell('E1').master.address).toBe('D1');
  });

  it('puts the row back when a cell is refused by the one before it', () => {
    const ws = sheet();
    ws.getCell('C1').value = 'kept';
    expect(() => {
      ws.getRow(1).model = {
        number: 1,
        cells: [
          {
            address: 'A1',
            type: 6,
            formula: 'ROW(A1:B1)',
            ref: 'A1:B1',
            shareType: 'array',
            result: 1,
            style: {},
          },
          { address: 'B1', type: 2, value: 9, style: {} },
        ],
      } as never;
    }).toThrow(/inside the array formula/);
    // Nothing of the model was asked about the sheet the cell before it
    // left behind, so the row goes back whole: no formula on A1, and the
    // cell the model dropped still there.
    expect(ws.getCell('A1').value).toBeNull();
    expect(ws.getCell('C1').value).toBe('kept');
  });

  it('puts the row back when emptying one of its cells is refused', () => {
    const ws = sheet();
    ws.getCell('A2').value = 'a2';
    ws.getCell('B2').font = { bold: true };
    ws.getCell('B1').value = {
      formula: 'ROW(B1:B2)',
      ref: 'B1:B2',
      shareType: 'array',
      result: 1,
    };
    expect(() => {
      ws.getRow(2).model = { number: 2, cells: [] } as never;
    }).toThrow(/inside the array formula/);
    expect(ws.getCell('A2').value).toBe('a2');
    expect(ws.getCell('B2').font).toEqual({ bold: true });
  });

  it('puts a note back that a refused cell would have said again', () => {
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getCell('A1').note = 'held';
    expect(() => {
      ws.getRow(1).model = {
        number: 1,
        cells: [
          {
            address: 'A1',
            type: 6,
            formula: 'ROW(A1:B1)',
            ref: 'A1:B1',
            shareType: 'array',
            result: 1,
            style: {},
            comment: {
              type: 'note',
              note: { texts: [{ text: 'said again' }] },
            },
          },
          { address: 'B1', type: 2, value: 9, style: {} },
        ],
      } as never;
    }).toThrow(/inside the array formula/);
    // A note does not live in the cell, so putting the cells back would
    // not put it back — it waits until every cell has gone in.
    expect(ws.getCell('A1').note).toBe('held');
    // And it is written once they have.
    ws.getRow(1).model = {
      number: 1,
      cells: [
        {
          address: 'A1',
          type: 2,
          value: 1,
          style: {},
          comment: { type: 'note', note: { texts: [{ text: 'now said' }] } },
        },
      ],
    } as never;
    expect(ws.getCell('A1').note).toBe('now said');
  });

  it('lets the last note on a cell be the one it keeps', () => {
    // ExcelJS 4.4.0 (2026-12-07): the cells go in one after another, so
    // a model naming one twice leaves the second note on it. The notes
    // wait here until every cell is in, so the second one has to answer
    // to the first one rather than to the note the cell still shows.
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.note = 'original';
    const said = (text: string) => ({
      address: 'A1',
      type: 2,
      value: 1,
      style: {},
      comment: { type: 'note', note: { texts: [{ text }] } },
    });
    ws.getRow(1).model = {
      number: 1,
      cells: [said('temporary'), said('original')],
    } as never;
    // The second word puts the note back where the cell had it, so what
    // the cell keeps is what it started with — not the first word,
    // which was still waiting to be written.
    expect(cell.note).toBe('original');
  });

  it('writes the same cell twice in the order it is given', () => {
    // ExcelJS 4.4.0 (2026-12-07): the cells go in one after another, so
    // the last word on an address is the one the cell keeps.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getRow(1).model = {
      number: 1,
      cells: [
        { address: 'A1', type: 2, value: 2, style: {} },
        { address: 'A1', type: 2, value: 1, style: {} },
      ],
    } as never;
    expect(ws.getCell('A1').value).toBe(1);
  });

  it('does not let a covered cell move the next address along', () => {
    // ExcelJS 4.4.0 (2026-12-07): the `Merge` case breaks before the
    // address is remembered, so the cell after it follows `A1`.
    const ws = sheet();
    ws.mergeCells('D1:E1');
    ws.getRow(1).model = {
      number: 1,
      cells: [
        { address: 'A1', type: 3, value: 'a', style: {} },
        { address: 'E1', type: 1, master: 'D1', style: {} },
        { type: 2, value: 9, style: {} },
      ],
    } as never;
    expect(ws.getCell('B1').value).toBe(9);
    expect(ws.getCell('F1').value).toBeNull();
  });

  it('keeps a row squashed flat when its model goes back', () => {
    // `ht="0"` is a height Excel writes for a row squashed flat.
    // ExcelJS's setter asks whether the height is truthy and deletes it
    // (4.4.0 measured, 2026-12-07); a model put straight back must not.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getRow(1).height = 0;
    ws.getRow(1).model = ws.getRow(1).model!;
    expect(ws.getRow(1).height).toBe(0);
  });

  it('writes nothing at all when a row property is refused', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'a';
    const row = ws.getRow(1);
    expect(() => {
      row.model = {
        ...row.model!,
        cells: [{ address: 'A1', type: 3, value: 'changed', style: {} }],
        outlineLevel: 8,
      };
    }).toThrow(/outline level/);
    expect(ws.getCell('A1').value).toBe('a');
    expect(() => {
      row.model = { ...row.model!, height: -1 };
    }).toThrow(/row height/);
    expect(() => {
      row.model = { ...row.model!, style: { numFmt: 5 as unknown as string } };
    }).toThrow(/numberFormat/);
    expect(() => {
      row.model = { ...row.model!, hidden: 'yes' as unknown as boolean };
    }).not.toThrow();
  });

  it('empties the cells the model leaves out', () => {
    // ExcelJS 4.4.0 (2026-12-07): the row's cells are built afresh, so
    // `B5` was gone and the row's height, hiding, outline and format
    // went back to what a row with none has.
    const ws = sheet();
    ws.getCell('A5').value = 'a';
    ws.getCell('B5').value = 'b';
    const row = ws.getRow(5);
    row.height = 30;
    row.hidden = true;
    row.outlineLevel = 1;
    row.font = { bold: true };
    row.model = { ...row.model!, cells: [row.model!.cells[0]!] };
    expect(ws.getCell('A5').value).toBe('a');
    expect(ws.getCell('B5').value).toBeNull();
    expect([row.height, row.hidden, row.outlineLevel]).toEqual([30, true, 1]);
    // A model naming no cells at all empties the row, as ExcelJS's
    // `value.cells.forEach` over nothing does.
    // A height of `null` is no height, as it is to ExcelJS.
    row.model = { number: 5, height: null } as never;
    expect(ws.getCell('A5').value).toBeNull();
    expect([row.height, row.hidden, row.outlineLevel, row.style]).toEqual([
      undefined,
      false,
      0,
      {},
    ]);
  });

  it('reads a cell with no address as the next column', () => {
    // ExcelJS 4.4.0 (2026-12-07): a `<c>` with no `r` follows the one
    // before it, and the first of them fails on `undefined`.
    const ws = sheet();
    ws.getRow(2).model = {
      number: 2,
      cells: [
        { address: 'B2', type: 3, value: 'b', style: {} },
        { type: 3, value: 'c', style: {} },
      ],
    } as never;
    expect([ws.getCell('B2').value, ws.getCell('C2').value]).toEqual([
      'b',
      'c',
    ]);
    expect(() => {
      ws.getRow(3).model = {
        number: 3,
        cells: [{ type: 3, value: 'x', style: {} }],
      } as never;
    }).toThrow(/needs an address/);
    expect(() => {
      ws.getRow(4).model = {
        number: 4,
        cells: [{ address: 'A5', type: 3, value: 'x', style: {} }],
      } as never;
    }).toThrow(/no cell of row 4/);
    expect(() => {
      ws.getRow(5).model = {
        number: 5,
        cells: [{ address: 'nope', type: 3, value: 'x', style: {} }],
      } as never;
    }).toThrow(/no cell of row 5/);
  });

  it('leaves the merges of other rows out of its own', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'own';
    ws.mergeCells('B3:C3');
    expect(ws.getRow(1).model!.cells.map((cell) => cell.address)).toEqual([
      'A1',
    ]);
  });

  it('will not follow a cell off the end of the row', () => {
    const ws = sheet();
    expect(() => {
      ws.getRow(1).model = {
        number: 1,
        cells: [
          { address: 'XFD1', type: 3, value: 'last', style: {} },
          { type: 3, value: 'past it', style: {} },
        ],
      } as never;
    }).toThrow(/past the last column/);
  });

  it('writes nothing when one cell of the row is refused', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'a';
    ws.getCell('B1').value = 'b';
    const row = ws.getRow(1);
    expect(() => {
      row.model = {
        ...row.model!,
        cells: [
          { address: 'A1', type: 3, value: 'changed', style: {} },
          { address: 'B1', type: 6, formula: '', style: {} },
        ],
      } as never;
    }).toThrow();
    expect([ws.getCell('A1').value, ws.getCell('B1').value]).toEqual([
      'a',
      'b',
    ]);
  });
});
