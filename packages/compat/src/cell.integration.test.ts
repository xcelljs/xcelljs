/**
 * What a cell says about itself once it has been through a file. The
 * answers were measured with ExcelJS 4.4.0 (2026-12-06) on a file of
 * the same shape that ExcelJS wrote itself; reading that very file with
 * compat gave the same `type`, `effectiveType` and `formulaType` for
 * every cell. The file here is compat's own, so the test holds for the
 * bytes compat writes as well.
 */
import { describe, expect, it } from 'vitest';

import { FormulaType, ValueType } from './cell';
import { Workbook } from './index';
import { partOf, repack } from './testing/package';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('a formula cell read back from a file', () => {
  it('tells a shared member from the cell holding the text', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    // The shape ExcelJS writes for `B1 = {formula}` with `B2`/`B3 =
    // {sharedFormula}`: one cell holds the text and the rest read it.
    ws.getCell('B1').value = { formula: 'A1*2', result: 2 };
    ws.getCell('B2').value = { sharedFormula: 'B1', result: 4 };
    ws.getCell('B3').value = { sharedFormula: 'B1', result: 6 };
    ws.getCell('C1').value = {
      formula: 'TODAY()',
      result: new Date(2020, 0, 3),
    };
    ws.getCell('C1').numFmt = 'yyyy-mm-dd';
    ws.getCell('C2').value = { formula: 'A1/0', result: { error: '#DIV/0!' } };
    ws.getCell('D1').value = { formula: 'A1&"x"', result: 'ab' };

    const back = (await reread(wb)).getWorksheet('S')!;
    const says = (address: string): unknown[] => {
      const cell = back.getCell(address);
      return [cell.type, cell.effectiveType, cell.formulaType];
    };
    // ExcelJS gave `Master` for the cell holding the text and `Shared`
    // for the two that only share it, and read the date-formatted
    // result back as a `Date` — so `effectiveType` is `Date` there and
    // `Null` for the error result, in both libraries.
    expect(['B1', 'B2', 'B3', 'C1', 'C2', 'D1'].map(says)).toEqual([
      [ValueType.Formula, ValueType.Number, FormulaType.Master],
      [ValueType.Formula, ValueType.Number, FormulaType.Shared],
      [ValueType.Formula, ValueType.Number, FormulaType.Shared],
      [ValueType.Formula, ValueType.Date, FormulaType.Master],
      [ValueType.Formula, ValueType.Null, FormulaType.Master],
      [ValueType.Formula, ValueType.String, FormulaType.Master],
    ]);
    // `html` is `text` escaped, so the error result is where the two
    // libraries part: ExcelJS gave `[object Object]`.
    expect(['B2', 'C2', 'D1'].map((at) => back.getCell(at).html)).toEqual([
      '4',
      '#DIV/0!',
      'ab',
    ]);
  });
});

describe('a cell’s model, through a file', () => {
  /** A workbook whose one note carries markup the model cannot say. */
  async function noted(): Promise<Workbook> {
    const first = new Workbook();
    const sheet = first.addWorksheet('S');
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').note = 'n';
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/comments1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace('</text>', '<!-- the file’s own --></text>'),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    return wb;
  }

  const markup = async (wb: Workbook) =>
    partOf(new Uint8Array(await wb.xlsx.writeBuffer()), 'xl/comments1.xml');

  it('leaves a note the model does not change exactly as the file has it', async () => {
    const before = await markup(await noted());
    expect(before).toContain('the file’s own');
    // Changing the value writes the value, and nothing else: writing
    // the note again would say the same thing with the markup gone.
    const changing = await noted();
    const cell = changing.getWorksheet('S')!.getCell('A1');
    cell.model = { ...cell.model, value: 2 };
    expect(await markup(changing)).toBe(before);
    // And a model the sheet refuses leaves the note alone too.
    const refused = await noted();
    const same = refused.getWorksheet('S')!.getCell('A1');
    expect(() => {
      same.model = { address: 'A1', type: 6, formula: '', style: {} };
    }).toThrow();
    expect(await markup(refused)).toBe(before);
  });

  it('leaves the note alone when the format is the part refused', async () => {
    const before = await markup(await noted());
    const wb = await noted();
    const cell = wb.getWorksheet('S')!.getCell('A1');
    // The note is written before the format, so a format the sheet
    // turns down used to leave the note said again — the same words
    // with the file’s markup gone, and nothing able to put it back.
    expect(() => {
      cell.model = {
        ...cell.model,
        comment: { type: 'note', note: { texts: [{ text: 'said again' }] } },
        style: { numFmt: 5 as unknown as string },
      };
    }).toThrow();
    expect(await markup(wb)).toBe(before);
    expect(cell.value).toBe(1);
  });

  it('leaves the value alone when the note is the part refused', async () => {
    const bytes = repack(
      new Uint8Array(await (await noted()).xlsx.writeBuffer()),
      // A drawing xcelljs cannot read is one it will not write notes
      // through, which it says before a word of the model goes in.
      { 'xl/drawings/vmlDrawing1.vml': () => new TextEncoder().encode('<') },
    );
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const cell = wb.getWorksheet('S')!.getCell('A1');
    expect(() => {
      cell.model = {
        ...cell.model,
        value: 2,
        style: { font: { bold: true } },
        comment: { type: 'note', note: { texts: [{ text: 'said again' }] } },
      };
    }).toThrow(/VML drawing/);
    expect(cell.value).toBe(1);
    expect(cell.font).toBeUndefined();
  });

  it('will not take a link off one cell of a range', async () => {
    const first = new Workbook();
    const sheet = first.addWorksheet('S');
    sheet.getCell('A2').value = {
      text: 'in a range',
      hyperlink: 'https://example.com',
    };
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace('<hyperlink ref="A2"', '<hyperlink ref="A1:A3"'),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const cell = wb.getWorksheet('S')!.getCell('A2');
    // Taking it quietly would leave the link in the file, where every
    // cell of the range still shows it.
    expect(() => {
      delete cell.model.hyperlink;
    }).toThrow(/written on a range/);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('A2').value).toEqual({
      text: 'in a range',
      hyperlink: 'https://example.com',
    });
  });

  it('takes its own model back, insets the file never wrote and all', async () => {
    const first = new Workbook();
    const sheet = first.addWorksheet('S');
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').note = { texts: [{ text: 'a', font: { bold: true } }] };
    const wb = await reread(first);
    const cell = wb.getWorksheet('S')!.getCell('A1');
    expect(cell.model.comment!.note.margins!.inset![0]).toBe(0.13);
    // One asked to be spaced its own way, which then does not say how,
    // reads as `NaN`, as it does in ExcelJS, and is no change either.
    cell.note = {
      texts: [{ text: 'a', font: { bold: true } }],
      margins: { insetmode: 'custom' },
    };
    expect(cell.model.comment!.note.margins!.inset![0]).toBeNaN();
    const model = cell.model;
    cell.model = model;
    expect(cell.note).toEqual(
      expect.objectContaining({
        texts: [{ text: 'a', font: { bold: true } }],
      }),
    );
  });
});

describe('an object that is no value of a cell', () => {
  it('is saved as its JSON, as in ExcelJS', async () => {
    // As ExcelJS 4.4.0 saved them (2027-01-02).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const given = (value: unknown) => value as never;
    ws.getCell('A1').value = given({ num: 7 });
    ws.addRow(given([1, { a: 1 }, [2]]));
    expect(ws.getCell('A1').type).toBe(ValueType.String);
    // ExcelJS gives the object back until the file is read again.
    expect(ws.getCell('A1').value).toBe('{"num":7}');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').value).toBe('{"num":7}');
    expect(back.getRow(2).values).toEqual([undefined, 1, '{"a":1}', '[2]']);
    expect(
      new TextDecoder().decode(
        await wb.csv.writeBuffer({ formatterOptions: { writeBOM: false } }),
      ),
    ).toBe('"{""num"":7}"\r\n1,"{""a"":1}",[2]\r\n');
  });

  it('leaves the cell as it was where it has no JSON', () => {
    const cell = new Workbook().addWorksheet('S').getCell('A1');
    cell.value = 'here';
    expect(() => {
      cell.value = { a: 1n } as never;
    }).toThrow(/no JSON of its own/);
    expect(cell.value).toBe('here');
  });
});
