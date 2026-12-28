/**
 * A cell's model through ExcelJS's own `cell.model`, against what
 * ExcelJS 4.4.0 gave for the same calls (measured 2026-12-07).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

function sheet() {
  return new Workbook().addWorksheet('S');
}

function book() {
  const wb = new Workbook();
  return { wb, ws: wb.addWorksheet('S') };
}

describe('a cell’s model', () => {
  it('says what the cell holds, key for key as ExcelJS does', () => {
    const ws = sheet();
    const said = (address: string) => Object.keys(ws.getCell(address).model);
    ws.getCell('A1').value = null;
    ws.getCell('A2').value = 42;
    ws.getCell('A3').value = { formula: 'A2+1', result: 43 };
    ws.getCell('A4').value = {
      text: 'go',
      hyperlink: 'https://example.com',
      tooltip: 'tip',
    };
    ws.getCell('A5').value = 1;
    ws.getCell('A5').note = 'hi';
    expect(said('A1')).toEqual(['address', 'type', 'style']);
    expect(said('A2')).toEqual(['address', 'type', 'value', 'style']);
    // A formula names every part, as ExcelJS's formula value does, even
    // where the cell holds nothing for it.
    expect(said('A3')).toEqual([
      'address',
      'type',
      'shareType',
      'ref',
      'formula',
      'sharedFormula',
      'result',
      'style',
    ]);
    expect(said('A4')).toEqual([
      'address',
      'type',
      'text',
      'hyperlink',
      'tooltip',
      'style',
    ]);
    expect(said('A5')).toEqual([
      'address',
      'type',
      'value',
      'style',
      'comment',
    ]);
    expect(ws.getCell('A3').model).toEqual({
      address: 'A3',
      type: 6,
      shareType: undefined,
      ref: undefined,
      formula: 'A2+1',
      sharedFormula: undefined,
      result: 43,
      style: {},
    });
  });

  it('is a merge for a cell the merge covers', () => {
    const ws = sheet();
    ws.getCell('C1').value = 'm';
    ws.mergeCells('C1:D1');
    expect(ws.getCell('D1').model).toEqual({
      address: 'D1',
      type: 1,
      master: 'C1',
      style: {},
    });
    expect(() => {
      ws.getCell('D1').model.master = 'C1';
    }).toThrow(/mergeCells/);
  });

  it('says rich text is rich text', () => {
    const ws = sheet();
    const value = { richText: [{ text: 'a', font: { bold: true } }] };
    ws.getCell('A1').value = value;
    // ExcelJS's in-memory model calls this a string (its `RichTextValue`
    // builds the model with `Cell.Types.String`) while `cell.type` says
    // rich text; the model it reads back out of a file says rich text
    // too, and so does this (4.4.0 measured, 2026-12-07).
    expect(ws.getCell('A1').model.type).toBe(8);
    expect(ws.getCell('A1').model.value).toEqual(value);
  });

  it('is a handle on the cell, not a copy of it', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.model.value = 9;
    expect(cell.value).toBe(9);
    cell.model.style = { font: { bold: true } };
    expect(cell.font).toEqual({ bold: true });
    cell.model.comment = { type: 'note', note: { texts: [{ text: 'hi' }] } };
    expect(cell.note).toBe('hi');
    cell.model.comment = undefined;
    expect(cell.note).toBeUndefined();
  });

  it('writes through the keys the cell does not show', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    // ExcelJS's own model is the value's object, so a key the value has
    // no room for lands on it and nothing reads it again. Here every
    // key writes through; only the ones ExcelJS would show are listed.
    cell.model.value = 'now a string';
    expect(cell.value).toBe('now a string');
    expect(Object.keys(cell.model)).toEqual([
      'address',
      'type',
      'value',
      'style',
    ]);
  });

  it('changes one part of a formula or a link', () => {
    const ws = sheet();
    const formula = ws.getCell('A1');
    formula.value = { formula: 'B1', result: 1 };
    formula.model.formula = 'B1*2';
    expect(formula.value).toEqual({ formula: 'B1*2', result: 1 });
    formula.model.result = 7;
    expect(formula.value).toEqual({ formula: 'B1*2', result: 7 });
    const link = ws.getCell('A2');
    link.value = { text: 't', hyperlink: 'https://e.com' };
    link.model.tooltip = 'tip';
    expect(link.value).toEqual({
      text: 't',
      hyperlink: 'https://e.com',
      tooltip: 'tip',
    });
    link.model.text = 'u';
    expect(link.value).toEqual({
      text: 'u',
      hyperlink: 'https://e.com',
      tooltip: 'tip',
    });
  });

  it('goes back onto the cell it came from', () => {
    const ws = sheet();
    for (const value of [
      null,
      42,
      'text',
      new Date(Date.UTC(2026, 11, 7)),
      true,
      { error: '#N/A' as const },
      { richText: [{ text: 'a' }] },
      { formula: 'B9', result: 1 },
      { formula: 'ROW()', shareType: 'array' as const, ref: 'A1:A2' },
      { text: 't', hyperlink: 'https://e.com' },
    ]) {
      const cell = ws.getCell('A1');
      cell.value = value;
      const before = JSON.stringify(cell.model);
      const gave = cell.model;
      cell.model = gave;
      expect(JSON.stringify(cell.model)).toBe(before);
    }
    // A cell a merge covers too, whose model is a merge nobody may write.
    ws.getCell('C1').value = 'm';
    ws.mergeCells('C1:D1');
    const covered = ws.getCell('D1');
    const merge = covered.model;
    covered.model = merge;
    expect(covered.model.master).toBe('C1');
  });

  it('is refused when it is another cell’s', () => {
    const ws = sheet();
    ws.getCell('A1').value = 5;
    expect(() => {
      ws.getCell('B1').model = ws.getCell('A1').model;
    }).toThrow(/not B1/);
    // ExcelJS takes it: its model is the value's own object, so both
    // cells end up holding the one object and the row is written with
    // two `<c r="A1">` in it (4.4.0 measured, 2026-12-07).
    expect(ws.getCell('B1').value).toBeNull();
    expect(() => {
      ws.getCell('A1').model.address = 'B1';
    }).toThrow(/cannot be moved/);
    // Spelled another way, it is still this cell.
    ws.getCell('A1').model.address = '$a$1';
    expect(ws.getCell('A1').value).toBe(5);
  });

  it('is refused when it is not one', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 'kept';
    const assign = (value: unknown): void => {
      (cell as unknown as { model: unknown }).model = value;
    };
    expect(() => assign(5)).toThrow(/is an object/);
    expect(() => assign({ address: 'A1', type: 99 })).toThrow(/no type 99/);
    expect(() => assign({ address: 'A1', type: 7, value: 1 })).toThrow(
      /shared-string/,
    );
    expect(() => assign({ address: 'A1', type: 1, master: 'B1' })).toThrow(
      /mergeCells/,
    );
    expect(() => assign({ address: 'A1', type: 6, formula: '' })).toThrow(
      /cannot be empty/,
    );
    expect(() => {
      cell.model.type = 2;
    }).toThrow(/follows what it holds/);
    // None of that reached the cell.
    expect(cell.value).toBe('kept');
  });

  it('takes a whole model, and what it leaves out goes', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.font = { bold: true };
    cell.note = 'kept';
    cell.model = { address: 'A1', type: 2, value: 2, style: {} };
    expect(cell.value).toBe(2);
    // The style goes back to the workbook's own, as ExcelJS's setter
    // does; the note stays, as ExcelJS's setter leaves it (4.4.0
    // measured, 2026-12-07).
    expect(cell.font).toBeNull();
    expect(cell.note).toBe('kept');
  });

  it('takes a comment only as a note', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    const assign = (comment: unknown): void => {
      (cell.model as unknown as { comment: unknown }).comment = comment;
    };
    expect(() => assign(5)).toThrow(/type: 'note'/);
    expect(() => assign({ type: 'threadedComment', note: {} })).toThrow(
      /type 'note'/,
    );
    expect(() => assign({ type: 'note' })).toThrow(/needs a `note`/);
    expect(() => assign({ type: 'note', note: { texts: 'x' } })).toThrow(
      /`texts`/,
    );
    assign({
      type: 'note',
      note: { texts: [{ text: 'a' }, { text: 'b', font: { bold: true } }] },
    });
    expect((cell.note as { texts: unknown }).texts).toEqual([
      { text: 'a' },
      { text: 'b', font: { bold: true } },
    ]);
  });

  it('says nothing for the keys its type has no room for', () => {
    const ws = sheet();
    ws.getCell('A1').value = 42;
    ws.getCell('A2').value = { formula: 'A1', result: 1 };
    ws.getCell('A3').value = { text: 't', hyperlink: 'https://e.com' };
    ws.getCell('C1').value = 'm';
    ws.mergeCells('C1:D1');
    const every = [
      'value',
      'master',
      'text',
      'hyperlink',
      'tooltip',
      'formula',
      'sharedFormula',
      'shareType',
      'ref',
      'result',
    ] as const;
    const said = (address: string) =>
      every.filter(
        (key) =>
          (ws.getCell(address).model as unknown as Record<string, unknown>)[
            key
          ] !== undefined,
      );
    expect(said('A1')).toEqual(['value']);
    expect(said('A2')).toEqual(['formula', 'result']);
    expect(said('A3')).toEqual(['text', 'hyperlink']);
    expect(said('D1')).toEqual(['master']);
    // A cell holding nothing says nothing for any of them.
    expect(said('Z9')).toEqual([]);
  });

  it('writes through a key its type has no room for yet', () => {
    const ws = sheet();
    const put = (address: string, key: string, value: unknown) => {
      (ws.getCell(address).model as unknown as Record<string, unknown>)[key] =
        value;
      return ws.getCell(address).value;
    };
    // ExcelJS's model is the value's own object, so this lands on it and
    // nothing reads it again; here it reaches the cell.
    expect(put('A1', 'value', 9)).toBe(9);
    expect(put('A2', 'formula', 'A1')).toEqual({ formula: 'A1' });
    expect(put('A3', 'hyperlink', 'https://e.com')).toEqual({
      text: '',
      hyperlink: 'https://e.com',
    });
    // A part that is no value on its own is refused where it lands.
    expect(() => put('A4', 'result', 3)).toThrow(/does not write this value/);
    // `sharedFormula` does land as a value: it makes the cell read the
    // named cell's formula, and that cell holds a number here.
    expect(() => put('A5', 'sharedFormula', 'A1')).toThrow(
      /A1 holds no formula to share/,
    );
  });

  it('takes a whole model of every kind', () => {
    const ws = sheet();
    const when = new Date(Date.UTC(2026, 11, 7));
    const models = [
      { type: 0, value: null },
      { type: 2, value: 1 },
      { type: 3, value: 's' },
      { type: 4, value: when },
      { type: 8, value: { richText: [{ text: 'r' }] } },
      { type: 9, value: true },
      { type: 10, value: { error: '#REF!' } },
      { type: 5, text: 't', hyperlink: 'https://e.com', tooltip: 'tip' },
      { type: 6, formula: 'B1', result: 2 },
      { type: 6, formula: 'ROW()', shareType: 'array', ref: 'A1:A2' },
    ];
    for (const model of models) {
      const cell = ws.getCell('A1');
      cell.model = { address: 'A1', style: {}, ...model } as never;
      expect(cell.model.type).toBe(model.type === 0 ? 0 : model.type);
    }
    // A shared formula names the cell it shares with, which has to hold
    // a formula to share.
    expect(() => {
      ws.getCell('A1').model = {
        address: 'A1',
        type: 6,
        sharedFormula: 'B1',
        style: {},
      } as never;
    }).toThrow(/B1 holds no formula to share/);
  });

  it('knows a model that says the same thing', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    const when = new Date(Date.UTC(2026, 11, 7));
    cell.value = when;
    // The same date told another way is the same model, so nothing is
    // written and the cell's note stays.
    cell.note = 'n';
    cell.model = {
      address: 'A1',
      type: 4,
      value: new Date(when.getTime()),
      style: {},
      comment: cell.model.comment,
    } as never;
    expect(cell.note).toBe('n');
    // A different date is not.
    cell.model = {
      address: 'A1',
      type: 4,
      value: new Date(0),
      style: {},
    } as never;
    expect(cell.value).toEqual(new Date(0));
  });

  it('takes an address that is no address at all', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    // Nothing said is this cell, as ExcelJS's row setter reads a cell
    // with no `r` attribute as the one that follows.
    cell.model.address = null as never;
    expect(cell.value).toBe(1);
    expect(() => {
      cell.model.address = 5 as never;
    }).toThrow(/cannot be moved/);
    expect(() => {
      cell.model.address = 'nonsense' as never;
    }).toThrow(/cannot be moved/);
    expect(() => {
      cell.model.address = 'A1:B2' as never;
    }).toThrow(/cannot be moved/);
  });

  it('says nothing about a comment the cell has not got', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    expect(cell.model.comment).toBeUndefined();
    expect(Object.keys(cell.model)).not.toContain('comment');
    cell.model.comment = null as never;
    expect(cell.note).toBeUndefined();
  });

  it('takes a key that says what the cell already says', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = { text: 't', hyperlink: 'https://e.com', tooltip: 'tip' };
    cell.model.type = 5;
    expect(cell.value).toEqual({
      text: 't',
      hyperlink: 'https://e.com',
      tooltip: 'tip',
    });
    // A part put back to nothing goes out of the value altogether.
    cell.model.tooltip = undefined as never;
    expect(cell.value).toEqual({ text: 't', hyperlink: 'https://e.com' });
    const formula = ws.getCell('A2');
    formula.value = { formula: 'A1', result: 1 };
    formula.model.result = undefined as never;
    expect(formula.value).toEqual({ formula: 'A1' });
  });

  it('tells two models apart by what is deep inside them', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.font = { bold: true };
    // Everything but the format says the same, so the format decides.
    cell.model = { address: 'A1', type: 2, value: 1, style: {} };
    expect(cell.font).toBeNull();
  });

  it('takes a whole model with a note and no style', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.font = { bold: true };
    cell.model = {
      address: 'A1',
      type: 5,
      text: 't',
      hyperlink: 'https://e.com',
      comment: { type: 'note', note: { texts: [{ text: 'hi' }] } },
    } as never;
    expect(cell.value).toEqual({ text: 't', hyperlink: 'https://e.com' });
    expect(cell.note).toBe('hi');
    expect(cell.font).toBeNull();
    // Two models that differ deep inside are not the same model.
    cell.model = {
      address: 'A1',
      type: 5,
      text: 't',
      hyperlink: 'https://elsewhere.com',
      style: {},
    } as never;
    expect(cell.value).toEqual({
      text: 't',
      hyperlink: 'https://elsewhere.com',
    });
  });

  it('takes a key out of the cell when one is deleted', async () => {
    const { wb, ws } = book();
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = { formula: 'A1', result: 5 };
    ws.getCell('A3').value = { formula: 'A1', result: 5 };
    ws.getCell('A4').value = { text: 't', hyperlink: 'https://e.com' };
    ws.getCell('A5').value = 1;
    ws.getCell('A5').font = { bold: true };
    ws.getCell('A6').value = 1;
    ws.getCell('A6').note = 'n';
    delete ws.getCell('A1').model.value;
    delete ws.getCell('A2').model.result;
    delete ws.getCell('A3').model.formula;
    delete ws.getCell('A4').model.hyperlink;
    // `style` is always in a model, so deleting it needs its way past
    // the type; ExcelJS's own model is a plain object.
    delete (ws.getCell('A5').model as unknown as Record<string, unknown>).style;
    delete ws.getCell('A6').model.comment;
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!;
    // Each of these is what ExcelJS's own file says after the same
    // delete (4.4.0 measured with a save and a reload, 2026-12-07).
    expect(read.getCell('A1').value).toBeNull();
    expect(read.getCell('A2').value).toEqual({ formula: 'A1' });
    // What is left of a formula is the result it had cached.
    expect(read.getCell('A3').value).toBe(5);
    expect(read.getCell('A4').value).toBe('t');
    // ExcelJS's getter writes these two again on every read, so
    // deleting them changes neither the model nor the file.
    expect(read.getCell('A5').font).toEqual({ bold: true });
    expect(read.getCell('A6').note).toBe('n');
    for (const key of ['address', 'type', 'master'])
      expect(() => {
        delete (ws.getCell('A1').model as unknown as Record<string, unknown>)[
          key
        ];
      }).toThrow(/cannot be deleted/);
  });

  it('deletes nothing the cell has not got', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 'plain';
    delete cell.model.formula;
    delete cell.model.hyperlink;
    // A key the value has no room for is nothing to take out, which is
    // what deleting it from ExcelJS's model comes to.
    delete cell.model.result;
    delete cell.model.tooltip;
    expect(cell.value).toBe('plain');
    delete cell.model.value;
    delete (cell.model as unknown as Record<symbol, unknown>)[Symbol.iterator];
    expect(cell.value).toBeNull();
    cell.value = 'plain';
    // A formula with nothing cached leaves the cell empty.
    cell.value = { formula: 'B1' };
    delete cell.model.formula;
    expect(cell.value).toBeNull();
  });

  it('leaves the cell alone when a part of a model is refused', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.font = { bold: true };
    cell.note = 'n';
    const assign = (model: unknown): void => {
      (cell as unknown as { model: unknown }).model = model;
    };
    // A good value with a format or a note the sheet will not take.
    expect(() =>
      assign({ address: 'A1', type: 2, value: 2, style: { numFmt: 5 } }),
    ).toThrow();
    expect(() =>
      assign({
        address: 'A1',
        type: 2,
        value: 2,
        style: {},
        comment: { type: 'note', note: { texts: [5] } },
      }),
    ).toThrow();
    expect(cell.value).toBe(1);
    expect(cell.font).toEqual({ bold: true });
    expect(cell.note).toBe('n');
  });

  it('will not write a value onto a cell a merge covers', () => {
    const ws = sheet();
    ws.getCell('C1').value = 'master';
    ws.mergeCells('C1:D1');
    const covered = ws.getCell('D1');
    expect(() => {
      covered.model.value = 5;
    }).toThrow(/covered by the merge on C1/);
    expect(() => {
      covered.model = { address: 'D1', type: 2, value: 5, style: {} };
    }).toThrow(/covered by the merge on C1/);
    // In ExcelJS the covered cell's model is its merge object, so none
    // of this reaches the cell the merge is written on.
    expect(ws.getCell('C1').value).toBe('master');
  });

  it('says what the cell says now, however long it is kept', () => {
    const ws = sheet();
    const model = ws.getCell('A1').model;
    expect(Object.keys(model)).toEqual(['address', 'type', 'style']);
    model.value = 9;
    // The keys follow the cell, so a model kept from before can be
    // spread and handed back without losing what it now holds.
    expect(model.type).toBe(2);
    expect(Object.keys(model)).toEqual(['address', 'type', 'value', 'style']);
    expect({ ...model }).toMatchObject({ value: 9 });
    ws.getCell('A1').model = { ...model };
    expect(ws.getCell('A1').value).toBe(9);
  });

  it('keeps a merge sharing one format when a model is refused', () => {
    const ws = sheet();
    ws.getCell('A1').value = 'm';
    ws.mergeCells('A1:B1');
    expect(() => {
      ws.getCell('A1').model = {
        address: 'A1',
        type: 6,
        formula: '',
        style: { font: { italic: true } },
      };
    }).toThrow();
    // Writing the format and then putting it back would take A1 out of
    // the record its merge shares, and B1 would stop following it.
    ws.getCell('A1').font = { bold: true };
    expect(ws.getCell('B1').font).toEqual({ bold: true });
  });

  it('writes nothing at all when the format is refused', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 'm';
    cell.note = 'held';
    expect(() => {
      cell.model = {
        address: 'A1',
        type: 3,
        value: 'other',
        // A number format the sheet turns down. It used to say so only
        // as it was written, after the value and the note had gone in.
        style: { numFmt: 5 as unknown as string },
        comment: { type: 'note', note: { texts: [{ text: 'other' }] } },
      };
    }).toThrow();
    expect(cell.value).toBe('m');
    expect(cell.note).toBe('held');
  });

  it('takes a link inside the workbook through a model', () => {
    const ws = sheet();
    ws.getCell('A1').model = {
      address: 'A1',
      type: 5,
      text: 'go',
      hyperlink: 'S!B2',
      style: {},
    };
    expect(ws.getCell('A1').value).toEqual({ text: 'go', hyperlink: 'S!B2' });
  });

  it('says nothing of a key it does not hold', () => {
    const ws = sheet();
    ws.getCell('A1').value = 1;
    expect(
      Object.getOwnPropertyDescriptor(ws.getCell('A1').model, 'nope'),
    ).toBeUndefined();
  });

  it('hands over the format the cell hands over, frozen and all', () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.font = { bold: true };
    // `cell.style` is a frozen copy here, because a plain copy would
    // take writes and do nothing with them (apps/docs/migration.md); the
    // model hands over that same copy, so it says no out loud where
    // ExcelJS would have written the file.
    expect(() => {
      cell.model.style.font!.italic = true;
    }).toThrow(TypeError);
    expect(cell.font).toEqual({ bold: true });
    cell.model.style = { font: { bold: true, italic: true } };
    expect(cell.font).toEqual({ bold: true, italic: true });
  });

  it('is written through the sheet, so a date is still a date', () => {
    const ws = sheet();
    const when = new Date(Date.UTC(2026, 11, 7));
    ws.getCell('A1').model = { address: 'A1', type: 4, value: when, style: {} };
    expect(ws.getCell('A1').value).toEqual(when);
    expect(ws.getCell('A1').model.value).toEqual(when);
  });
});
