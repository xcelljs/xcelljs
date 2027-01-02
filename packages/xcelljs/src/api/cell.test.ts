import type { CellValue } from '../model/value';

import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { WriteError, XcellError } from '../util/errors';
import { WorkbookReader } from './stream-reader';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

function sheet() {
  const workbook = new Workbook();
  const worksheet = workbook.addSheet('S');
  return { workbook, worksheet, part: workbook.document.sheets[0]!.worksheet! };
}

describe('Cell', () => {
  it('lets go of a cell whose row is already written out', () => {
    const { worksheet: ws } = sheet();
    // Nothing to let go of is nothing to do.
    ws.cell('A1').forgetAsWritten();
    expect(ws.cell('A1').value).toEqual({ kind: 'empty' });
    ws.cell('B1').value = { kind: 'formula', formula: 'A1*2' };
    ws.shareFormula('B1', 'B1:B2');
    ws.cell('C1').value = 'kept';
    // The anchor goes without taking the group apart: what read it is
    // written from the file by then, not from here. Clearing it the
    // ordinary way is still refused.
    expect(() => ws.cell('B1').clear()).toThrow(/anchor of a shared formula/);
    ws.cell('B1').forgetAsWritten();
    expect(ws.cell('B1').value).toEqual({ kind: 'empty' });
    expect(ws.cell('B2').value).toEqual({
      kind: 'formula',
      formula: '',
      shared: { index: 0 },
    });
    expect(ws.cell('C1').value).toEqual({ kind: 'string', value: 'kept' });
    // An array formula's range is let go of with its cell, and a cell
    // that holds nothing but a format leaves the row as it found it.
    ws.cell('D1').value = {
      kind: 'formula',
      formula: 'SUM(A1:A2)',
      array: { ref: 'D1:D2' },
    };
    ws.cell('D1').forgetAsWritten();
    ws.cell('D2').value = 'now free';
    expect(ws.cell('D2').value).toEqual({
      kind: 'string',
      value: 'now free',
    });
    ws.cell('E9').style = { font: { bold: true } };
    ws.cell('E9').forgetAsWritten();
    expect(ws.cell('E9').value).toEqual({ kind: 'empty' });
  });

  it('knows its position and address', () => {
    const { worksheet } = sheet();
    const cell = worksheet.cell(3, 28);
    expect([cell.row, cell.col, cell.address]).toEqual([3, 28, 'AB3']);
  });

  it('reads an empty value from a cell that does not exist', () => {
    const { worksheet, part } = sheet();
    expect(worksheet.cell('C3').value).toEqual({ kind: 'empty' });
    expect(worksheet.cell('C3').text).toBe('');
    expect(worksheet.cell('C3').formula).toBeUndefined();
    expect(part.cell(3, 3)).toBeUndefined();
  });

  it('stores every kind of input, and two handles to one cell agree', () => {
    const { worksheet } = sheet();
    const a = worksheet.cell('A1');
    const b = worksheet.cell(1, 1);
    a.value = 'text';
    expect(b.value).toEqual({ kind: 'string', value: 'text' });
    a.value = 1.5;
    expect(b.value).toEqual({ kind: 'number', value: 1.5 });
    expect(b.text).toBe('1.5');
    a.value = true;
    expect(b.value).toEqual({ kind: 'boolean', value: true });
    a.value = { kind: 'error', code: '#DIV/0!' };
    expect(b.text).toBe('#DIV/0!');
    a.value = { kind: 'richText', runs: [{ text: 'a' }, { text: 'b' }] };
    expect(b.text).toBe('ab');
  });

  it('deletes an unstyled cell whose value is set to empty', () => {
    const { worksheet, part } = sheet();
    worksheet.cell('B2').value = 5;
    expect(part.cell(2, 2)).toBeDefined();
    worksheet.cell('B2').value = null;
    expect(part.cell(2, 2)).toBeUndefined();
    worksheet.cell('B2').value = undefined; // already gone: still fine
    expect([...worksheet.cells()]).toEqual([]);
  });

  it('says what a style or a note write would say, writing nothing', () => {
    const { worksheet, part } = sheet();
    const cell = worksheet.cell('B2');
    cell.value = 5;
    cell.checkStyle({ font: { bold: true } });
    cell.checkNote('fine');
    // Asking changed nothing: the default style, and no note.
    expect(part.cell(2, 2)!.style).toBe(0);
    expect(cell.style.font.bold).toBeUndefined();
    expect(cell.note).toBeUndefined();
    expect(() =>
      cell.checkStyle({ numberFormat: 5 as unknown as string }),
    ).toThrow();
    // Removing a note is never turned down, so there is nothing to ask.
    cell.checkNote(undefined);
  });

  it('keeps a styled cell whose value is set to empty', () => {
    const { worksheet, part } = sheet();
    const cell = worksheet.cell('B2');
    cell.value = 5;
    cell.style = { font: { bold: true } };
    cell.value = { kind: 'empty' };
    expect(part.cell(2, 2)!.value).toEqual({ kind: 'empty' });
    expect(cell.style.font.bold).toBe(true);
  });

  it('leaves the cell unchanged when the input is rejected', () => {
    const { worksheet } = sheet();
    const cell = worksheet.cell('A1');
    cell.value = 1;
    expect(() => (cell.value = Number.NaN)).toThrow(XcellError);
    expect(() => (cell.value = new Date() as never)).toThrow(/setDate/);
    expect(cell.value).toEqual({ kind: 'number', value: 1 });
  });

  it('checks the position when writing, not when reading', () => {
    const { worksheet } = sheet();
    expect(worksheet.cell(0, 1).value).toEqual({ kind: 'empty' });
    expect(() => (worksheet.cell(0, 1).value = 1)).toThrow(WriteError);
  });

  it('reads and writes formulas, stripping one leading =', () => {
    const { worksheet } = sheet();
    const cell = worksheet.cell('C1');
    cell.formula = '=A1+B1';
    expect(cell.value).toEqual({ kind: 'formula', formula: 'A1+B1' });
    expect(cell.formula).toBe('A1+B1');
    cell.formula = 'SUM(A:A)';
    expect(cell.formula).toBe('SUM(A:A)');
    cell.formula = '==A1';
    expect(cell.formula).toBe('=A1');
    cell.value = {
      kind: 'formula',
      formula: 'A1',
      result: { kind: 'number', value: 3 },
    };
    expect(cell.text).toBe('3');
    cell.value = 'not a formula';
    expect(cell.formula).toBeUndefined();
  });

  it('stores a Date read in UTC or in local time', () => {
    const { worksheet } = sheet();
    const cell = worksheet.cell('A1');
    cell.setDate(new Date(Date.UTC(2026, 10, 5, 9, 30, 15, 250)), 'utc');
    expect(cell.value).toEqual({
      kind: 'date',
      value: {
        year: 2026,
        month: 11,
        day: 5,
        hour: 9,
        minute: 30,
        second: 15,
        millisecond: 250,
      },
    });
    cell.setDate(new Date(2024, 1, 29, 23, 59, 58), 'local');
    expect(cell.value).toEqual({
      kind: 'date',
      value: {
        year: 2024,
        month: 2,
        day: 29,
        hour: 23,
        minute: 59,
        second: 58,
        millisecond: 0,
      },
    });
    expect(() => cell.setDate(new Date(Number.NaN), 'utc')).toThrow(
      'invalid Date',
    );
  });

  it('returns the default style, frozen, for a cell that does not exist', () => {
    const { worksheet, workbook } = sheet();
    const style = worksheet.cell('Z9').style;
    expect(style).toEqual(workbook.document.styles.resolve(0));
    expect(style.numberFormat).toBe('General');
    expect(Object.isFrozen(style)).toBe(true);
  });

  it('creates a cell for a style alone and keeps its value on later style changes', () => {
    const { worksheet, part } = sheet();
    const cell = worksheet.cell('B2');
    cell.style = { numberFormat: '0.00' };
    expect(part.cell(2, 2)!.value).toEqual({ kind: 'empty' });
    cell.value = 3;
    cell.style = { font: { italic: true } };
    expect(cell.value).toEqual({ kind: 'number', value: 3 });
    expect(cell.style.numberFormat).toBe('0.00');
    expect(cell.style.font.italic).toBe(true);
  });

  it('does not create or touch a cell when the style does not change', () => {
    const { worksheet, part } = sheet();
    worksheet.cell('A1').style = {};
    expect(part.cell(1, 1)).toBeUndefined();
    worksheet.cell('A2').value = 1;
    worksheet.cell('A2').style = { font: { bold: true } };
    const before = part.cell(2, 1);
    worksheet.cell('A2').style = { font: { bold: true } };
    expect(part.cell(2, 1)).toBe(before);
  });

  it('changes only its own style (copy-on-write)', () => {
    const { worksheet, workbook } = sheet();
    worksheet.cell('A1').style = { font: { bold: true } };
    worksheet.cell('A2').style = { font: { bold: true } };
    const shared = worksheet.cell('A2').style;
    worksheet.cell('A1').style = {
      fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFF00' } },
    };
    expect(worksheet.cell('A2').style).toEqual(shared);
    expect(worksheet.cell('A1').style.font.bold).toBe(true);
    expect(worksheet.cell('A1').style.fill).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { rgb: 'FFFFFF00' },
    });
    // the default, bold, and bold + yellow
    expect(workbook.document.styles.formatCount).toBe(3);
  });

  it('rejects an invalid style without changing the cell', () => {
    const { worksheet } = sheet();
    expect(
      () => (worksheet.cell('A1').style = { font: { color: { rgb: 'red' } } }),
    ).toThrow(/invalid color "red"/);
    expect([...worksheet.cells()]).toEqual([]);
  });

  it('clears the value and the style', () => {
    const { worksheet, part } = sheet();
    const cell = worksheet.cell('D4');
    cell.value = 'x';
    cell.style = { font: { bold: true } };
    cell.clear();
    expect(part.cell(4, 4)).toBeUndefined();
    expect(cell.style.font.bold).toBeUndefined();
    cell.clear(); // clearing a missing cell is harmless
  });

  it('survives a write and read', async () => {
    const { workbook, worksheet } = sheet();
    worksheet.cell('A1').value = 'kept';
    worksheet.cell('A1').style = { alignment: { horizontal: 'right' } };
    worksheet.cell('B1').formula = '=LEN(A1)';
    const reread = (await Workbook.read(await workbook.write())).sheet('S')!;
    expect(reread.cell('A1').text).toBe('kept');
    expect(reread.cell('A1').style.alignment).toEqual({ horizontal: 'right' });
    expect(reread.cell('B1').formula).toBe('LEN(A1)');
  });
});

describe('cells inherit their row or column style', () => {
  it('shows and keeps the inherited style; clearing an absent cell creates nothing', () => {
    const ws = new Workbook().addSheet('S');
    ws.column('A').style = { numberFormat: '0.00' };
    const cell = ws.cell('A1');
    expect(cell.style.numberFormat).toBe('0.00');
    cell.value = null;
    expect([...ws.cells()]).toEqual([]);
    // Restyling to the inherited style is a no-op; a real change creates the cell.
    cell.style = { numberFormat: '0.00' };
    expect([...ws.cells()]).toEqual([]);
    cell.style = { font: { bold: true } };
    expect(cell.style).toMatchObject({
      numberFormat: '0.00',
      font: { bold: true },
    });
    expect([...ws.cells()].map((c) => c.address)).toEqual(['A1']);
  });

  it('sets, reads and removes hyperlinks', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'site';
    ws.cell('A1').hyperlink = 'https://example.com/';
    ws.cell('A2').hyperlink = { location: 'S!A1' };
    expect(ws.cell('A1').hyperlink).toEqual({ url: 'https://example.com/' });
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.cell('A1').hyperlink).toEqual({ url: 'https://example.com/' });
    expect(back.cell('A1').text).toBe('site'); // the link does not change the value
    back.cell('A2').hyperlink = undefined;
    expect(back.cell('A2').hyperlink).toBeUndefined();
  });
});

describe('formulas as Excel stores them', () => {
  const sheetXml = async (workbook: Workbook) =>
    utf8Decode(
      await (
        await OpcPackage.open(await workbook.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );

  it('stores newer functions with their prefix and shows them without', async () => {
    const { workbook, worksheet } = sheet();
    worksheet.cell('A1').formula = '=STDEV.S(B1:B5)+concat(B1,B2)';
    worksheet.cell('A2').formula = 'LET(x,2,x*3)';
    worksheet.cell('A3').formula = 'SUM(C1#)+@B1:B5';
    expect(worksheet.cell('A1').value).toEqual({
      kind: 'formula',
      formula: '_xlfn.STDEV.S(B1:B5)+_xlfn.CONCAT(B1,B2)',
    });
    expect(worksheet.cell('A1').formula).toBe('STDEV.S(B1:B5)+CONCAT(B1,B2)');
    expect(worksheet.cell('A2').formula).toBe('LET(x,2,x*3)');
    expect(worksheet.cell('A3').formula).toBe('SUM(C1#)+@B1:B5');
    const xml = await sheetXml(workbook);
    expect(xml).toContain('<f>_xlfn.LET(_xlpm.x,2,_xlpm.x*3)</f>');
    expect(xml).toContain(
      '<f>SUM(_xlfn.ANCHORARRAY(C1))+_xlfn.SINGLE(B1:B5)</f>',
    );
    // Setting what was read stores the very same text.
    const back = await Workbook.read(await workbook.write());
    const cell = back.sheets[0]!.cell('A2');
    const before = cell.value;
    cell.formula = cell.formula!;
    expect(cell.value).toEqual(before);
    expect(back.sheets[0]!.cell('Z9').formula).toBeUndefined();
  });

  it('leaves a formula read from a file as it is when it is set again', async () => {
    // As openpyxl or an older writer stores it: prefixed, with no cm.
    const { workbook, worksheet } = sheet();
    worksheet.cell('A1').value = {
      kind: 'formula',
      formula: '_xlfn.XLOOKUP(1,B:B,C:C)',
      result: { kind: 'number', value: 7 },
    };
    worksheet.cell('A2').value = {
      kind: 'formula',
      formula: '_xlfn._xlws.SORT(B1:B3)',
    };
    const original = await workbook.write();
    const cellsOf = async (bytes: Uint8Array) =>
      utf8Decode(
        await (await OpcPackage.open(bytes)).read('/xl/worksheets/sheet1.xml'),
      ).match(/<sheetData>.*<\/sheetData>/)![0];
    expect(await cellsOf(original)).toBe(
      '<sheetData><row r="1"><c r="A1"><f>_xlfn.XLOOKUP(1,B:B,C:C)</f><v>7</v></c></row>' +
        '<row r="2"><c r="A2"><f>_xlfn._xlws.SORT(B1:B3)</f></c></row></sheetData>',
    );
    const back = await Workbook.read(original);
    const ws = back.sheets[0]!;
    ws.cell('A1').value = ws.cell('A1').value;
    ws.cell('A1').formula = ws.cell('A1').formula!;
    ws.cell('A2').formula = '=' + ws.cell('A2').formula!;
    ws.cell('B9').value = 1; // some change, so the sheet is written
    expect(await cellsOf(await back.write())).toContain(
      '<c r="A1"><f>_xlfn.XLOOKUP(1,B:B,C:C)</f><v>7</v></c></row><row r="2"><c r="A2"><f>_xlfn._xlws.SORT(B1:B3)</f></c>',
    );
    // A streamed copy of what the reader gives keeps them too.
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const copy = writer.addSheet('S');
    const reader = await WorkbookReader.open(original);
    for await (const row of reader.sheets[0]!.rows())
      await copy.addRow(
        row.cells.map((c) => c.value),
        { row: row.number },
      );
    await writer.close();
    expect(await cellsOf(await reading)).toBe(await cellsOf(original));
  });

  it('keeps the result of a formula shown and set again, spaces and all', () => {
    const { worksheet } = sheet();
    const value = {
      kind: 'formula' as const,
      formula: '_xlfn.SINGLE( A1 )',
      result: { kind: 'number' as const, value: 42 },
    };
    worksheet.cell('B1').value = value;
    worksheet.cell('B1').formula = worksheet.cell('B1').formula!;
    expect(worksheet.cell('B1').value).toEqual(value);
  });

  it('reads dynamic arrays whose cm is written another way', async () => {
    const { workbook, worksheet } = sheet();
    worksheet.cell('A1').formula = 'SORT(B1:B3)';
    const pkg = await OpcPackage.open(await workbook.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(xml.replace('cm="1"', 'cm="01"')),
    );
    const bytes = await pkg.write();
    expect(
      (await Workbook.read(bytes)).sheets[0]!.cell('A1').value,
    ).toMatchObject({ dynamic: true });
    const reader = await WorkbookReader.open(bytes);
    for await (const row of reader.sheets[0]!.rows())
      expect(row.cells[0]!.value).toMatchObject({ dynamic: true });
  });

  it('writes spilling formulas as dynamic arrays, unless told otherwise', async () => {
    const { workbook, worksheet } = sheet();
    worksheet.cell('A1').formula = 'SORT(B1:B5)';
    worksheet.cell('A2').value = {
      kind: 'formula',
      formula: 'UNIQUE(B1:B5)',
      dynamic: false,
    };
    worksheet.cell('A3').value = {
      kind: 'formula',
      formula: 'B1:B5*2',
      dynamic: true,
    };
    worksheet.cell('C1').value = {
      kind: 'formula',
      formula: 'SORT(B1:B5)',
      array: { ref: 'C1:C5' },
    };
    expect(worksheet.cell('A1').value).toEqual({
      kind: 'formula',
      formula: '_xlfn._xlws.SORT(B1:B5)',
      dynamic: true,
    });
    expect(
      () =>
        (worksheet.cell('A4').value = {
          kind: 'formula',
          formula: '1',
          dynamic: 'yes' as never,
        }),
    ).toThrow(/dynamic must be true or false/);
    const out = await workbook.write();
    const pkg = await OpcPackage.open(out);
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    expect(xml).toContain(
      '<c r="A1" cm="1"><f t="array" ref="A1">_xlfn._xlws.SORT(B1:B5)</f></c>',
    );
    expect(xml).toContain('<c r="A2"><f>_xlfn.UNIQUE(B1:B5)</f></c>');
    expect(xml).toContain(
      '<c r="A3" cm="1"><f t="array" ref="A3">B1:B5*2</f></c>',
    );
    expect(xml).toContain(
      '<c r="C1"><f t="array" ref="C1:C5">_xlfn._xlws.SORT(B1:B5)</f></c>',
    );
    expect(pkg.contentTypeOf('/xl/metadata.xml')).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
    );
    expect(utf8Decode(await pkg.read('/xl/_rels/workbook.xml.rels'))).toContain(
      'relationships/sheetMetadata" Target="metadata.xml"',
    );
    // Read back, a dynamic array formula says so, and keeps its cm.
    const back = await Workbook.read(out);
    expect(back.sheets[0]!.cell('A1').value).toEqual({
      kind: 'formula',
      formula: '_xlfn._xlws.SORT(B1:B5)',
      array: { ref: 'A1' },
      dynamic: true,
    });
    expect(back.sheets[0]!.cell('C1').value).toMatchObject({
      array: { ref: 'C1:C5' },
    });
    back.sheets[0]!.cell('B9').formula = 'FILTER(B1:B5,B1:B5>1)';
    const again = await OpcPackage.open(await back.write());
    expect(utf8Decode(await again.read('/xl/worksheets/sheet1.xml'))).toContain(
      '<c r="B9" cm="1"><f t="array" ref="B9">',
    );
    expect(
      utf8Decode(await again.read('/xl/metadata.xml')).match(/<bk>/g),
    ).toHaveLength(2);
  });

  it('adds a dynamic array block to a metadata part it reads', async () => {
    const { workbook, worksheet } = sheet();
    worksheet.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await workbook.write());
    pkg.setPart(
      '/xl/metadata.xml',
      utf8Encode(
        '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="1"><metadataType name="XLRICHVALUE"/></metadataTypes></metadata>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
    );
    const rels = await pkg.relationships('/xl/workbook.xml');
    await pkg.setRelationships('/xl/workbook.xml', [
      ...rels,
      {
        id: 'rId99',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata',
        target: 'metadata.xml',
      },
    ]);
    const read = await Workbook.read(await pkg.write());
    read.sheets[0]!.cell('A2').formula = 'SEQUENCE(3)';
    const out = await OpcPackage.open(await read.write());
    const metadata = utf8Decode(await out.read('/xl/metadata.xml'));
    expect(metadata).toContain(
      '<metadataType name="XLRICHVALUE"/><metadataType name="XLDAPR"',
    );
    expect(metadata).toContain(
      '<cellMetadata count="1"><bk><rc t="2" v="0"/></bk></cellMetadata>',
    );
    // No second relationship.
    expect(
      utf8Decode(await out.read('/xl/_rels/workbook.xml.rels')).match(
        /sheetMetadata/g,
      ),
    ).toHaveLength(1);
  });
});

describe('the format of a date that has none', () => {
  it('shows the time of day, unless the workbook is told otherwise', async () => {
    const value = {
      year: 2024,
      month: 1,
      day: 15,
      hour: 10,
      minute: 30,
      second: 0,
      millisecond: 0,
    };
    const formats: (string | undefined)[] = [];
    for (const id of [undefined, 14]) {
      const wb = new Workbook();
      if (id !== undefined) wb.dateTimeFormat = id;
      wb.addSheet('S').cell('A1').value = { kind: 'date', value };
      const back = await Workbook.read(await wb.write());
      formats.push(back.sheet('S')!.cell('A1').style.numberFormat);
    }
    expect(formats).toEqual(['m/d/yy h:mm', 'mm-dd-yy']);
  });
});

describe('a cell’s own style', () => {
  it('says whether it is more than the plain one', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A1').value = 1;
    ws.cell('B1').style = { font: { bold: true } };
    expect(['A1', 'B1', 'C1'].map((at) => ws.cell(at).formatted)).toEqual([
      false,
      true,
      false,
    ]);
  });

  it('says what was set, and writes a flag that is off by leaving it out', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.row(1).style = { font: { bold: true } };
    ws.cell('A1').style = { font: { bold: false } };
    ws.cell('B1').style = { numberFormat: '0.00' };
    expect(ws.cell('A1').style.font.bold).toBe(false);
    const bytes = await wb.write();
    const styles = utf8Decode(
      await (await OpcPackage.open(bytes)).read('/xl/styles.xml'),
    );
    // ExcelJS reads `<b val="0"/>` as bold.
    expect(styles).not.toContain('<b val=');
    const back = (await Workbook.read(bytes)).sheets[0]!;
    expect(back.cell('A1').style.font.bold).toBeUndefined();
    expect(back.cell('B1').style.font.bold).toBe(true);
  });

  it('tells a format of its own from the one it is shown', () => {
    const ws = new Workbook().addSheet('S');
    expect(ws.cell('A1').hasOwnStyle).toBe(false);
    ws.row(1).style = { font: { bold: true } };
    // Shown, not its own: the row carries it.
    expect([ws.cell('A1').style.font?.bold, ws.cell('A1').hasOwnStyle]).toEqual(
      [true, false],
    );
    ws.cell('A1').style = { numberFormat: '0.00' };
    expect(ws.cell('A1').hasOwnStyle).toBe(true);
  });
});

describe('what a cell holds, taken and put back', () => {
  it('keeps a comment where it sat inside a formula', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.cell('B1').formula = 'A1+1';
    ws.cell('C1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      // A comment in the middle of a formula has a place of its own, which
      // the text it sits in does not carry.
      utf8Encode(xml.replace('<f>A1+1</f>', '<f>A1<!-- mine -->+1</f>')),
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheet('S')!;

    // Another cell's write makes the sheet write B1 out again.
    sheet.cell('C1').value = 2;
    const taken = sheet.cell('B1').snapshot();
    sheet.cell('B1').value = 'something else';
    sheet.cell('B1').restore(taken);
    const out = utf8Decode(
      await (
        await OpcPackage.open(await read.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(out).toContain('<f>A1<!-- mine -->+1</f>');

    // A row insert rewrites the text, and the place inside it goes with
    // it: the comment, which is no part of the formula, is kept after.
    sheet.insertRows(1);
    const rewritten = utf8Decode(
      await (
        await OpcPackage.open(await read.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(rewritten).toContain('<f>A2+1<!-- mine --></f>');
  });

  it('puts back what reading the value and writing it again cannot', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.cell('B1').formula = 'A1+1';
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    // A comment inside <f> is no part of the formula, and no part of the
    // value a read gives back either.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml
          .replace('<c r="B1"', '<c r="B1" ph="1"')
          .replace('<f>A1+1</f>', '<f ca="1"><!-- mine -->A1+1</f>'),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheet('S')!;

    const taken = sheet.cell('B1').snapshot();
    sheet.cell('B1').value = 'something else';
    sheet.cell('B1').restore(taken);
    const out = utf8Decode(
      await (
        await OpcPackage.open(await read.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(out).toContain('<f ca="1"><!-- mine -->A1+1</f>');
    expect(out).toContain('ph="1"');

    // A cell the sheet holds nothing for goes back to that, whether or
    // not the sheet holds its row.
    const empty = sheet.cell('D4').snapshot();
    sheet.cell('D4').value = 'typed';
    sheet.cell('D4').restore(empty);
    expect(sheet.hasCell(4, 4)).toBe(false);
    sheet.cell('A9').restore(sheet.cell('A9').snapshot());
    expect(sheet.hasCell(9, 1)).toBe(false);

    // What a cell held is that cell's: putting it anywhere else would
    // write, say, an array formula's range onto a cell that is not its
    // anchor — a file Excel would have to repair.
    expect(() => sheet.cell('A2').restore(taken)).toThrow(
      /only be put back where it was taken from/,
    );
    const other = (await Workbook.read(await read.write())).sheet('S')!;
    expect(() => other.cell('B1').restore(taken)).toThrow(
      /only be put back where it was taken from/,
    );
  });

  it('puts a link back as the file spelled it', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'go';
    ws.cell('A1').hyperlink = 'https://example.com';
    ws.cell('B1').value = 'also';
    ws.cell('B1').hyperlink = 'https://example.com/b';
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      // A comment inside <hyperlink> is no part of the link a read gives
      // back, and neither is which relationship holds its address.
      utf8Encode(
        xml.replace(
          /<hyperlink ([^/]*)\/>/,
          '<hyperlink $1><!-- mine --></hyperlink>',
        ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheet('S')!;
    /** The sheet's links and the relationships they point to, as written. */
    const written = async () => {
      const pkg = await OpcPackage.open(await read.write());
      return [
        utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml')).match(
          /<hyperlinks>.*<\/hyperlinks>/,
        )![0],
        utf8Decode(
          await pkg.read('/xl/worksheets/_rels/sheet1.xml.rels'),
        ).match(/<Relationship [^>]*\/>/g)!,
      ];
    };
    const before = await written();
    expect(before[0]).toContain('<!-- mine -->');

    const taken = sheet.cell('A1').snapshot();
    // The core keeps the link beside the cell, so a value written over it
    // leaves it alone; compat's `value = null` is what takes it off.
    sheet.cell('A1').hyperlink = undefined;
    expect(sheet.cell('A1').hyperlink).toBeUndefined();
    sheet.cell('A1').restore(taken);
    expect(sheet.cell('A1').hyperlink).toEqual({ url: 'https://example.com' });
    // Not only its markup and its relationship: its place among the other
    // links, and its relationship's place among the others. A link taken
    // out and put back is written last unless it is put back where it was.
    expect(await written()).toEqual(before);
  });

  it('takes a link away again, and leaves one it never took', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A1').value = 'plain';
    // A cell with no link of its own: the restore must take away the one
    // the refused write left behind, relationship and all.
    const bare = ws.cell('A1').snapshot();
    ws.cell('A1').hyperlink = 'https://example.com';
    ws.cell('A1').restore(bare);
    expect(ws.cell('A1').hyperlink).toBeUndefined();
    expect(ws.hyperlinks).toHaveLength(0);

    // One the sheet added itself comes back with its address.
    ws.cell('A1').hyperlink = 'https://example.com/one';
    const linked = ws.cell('A1').snapshot();
    ws.cell('A1').hyperlink = undefined;
    ws.cell('A1').restore(linked);
    expect(ws.cell('A1').hyperlink).toEqual({
      url: 'https://example.com/one',
    });

    // Putting back the link that is already there changes nothing.
    ws.cell('A1').restore(ws.cell('A1').snapshot());
    expect(ws.hyperlinks).toHaveLength(1);

    // Put back among links the sheet added itself, first and last: each
    // goes back where it stood, and so does its relationship.
    const many = new Workbook().addSheet('S');
    many.cell('A1').hyperlink = 'https://example.com/1';
    many.cell('B1').hyperlink = 'https://example.com/2';
    many.cell('C1').hyperlink = 'https://example.com/3';
    const order = () => many.hyperlinks.map((link) => link.ref);
    for (const address of ['A1', 'C1']) {
      const held = many.cell(address).snapshot();
      many.cell(address).hyperlink = undefined;
      many.cell(address).restore(held);
      expect(order()).toEqual(['A1', 'B1', 'C1']);
    }

    // A place in the workbook is written in the link itself, so there is
    // no relationship to put back with it.
    ws.cell('A2').hyperlink = { location: "'S'!A1" };
    const inside = ws.cell('A2').snapshot();
    ws.cell('A2').hyperlink = undefined;
    ws.cell('A2').restore(inside);
    expect(ws.cell('A2').hyperlink).toEqual({ location: "'S'!A1" });
  });

  it('puts an array formula back as one', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A1').value = {
      kind: 'formula',
      formula: 'ROW(A1:A3)',
      array: { ref: 'A1:A3' },
    };
    const taken = ws.cell('A1').snapshot();
    ws.cell('A1').clear();
    ws.cell('A2').value = 'free now';
    ws.cell('A2').clear();
    ws.cell('A1').restore(taken);
    // The range is guarded again.
    expect(() => (ws.cell('A2').value = 'no')).toThrow(/array formula/);
  });
});

describe('a hyperlink over a range', () => {
  it('is the range’s, not each cell’s', async () => {
    const wb = await Workbook.read(
      await (
        await import('node:fs/promises')
      ).readFile(
        new URL(
          '../../../../fixtures/xlsx/synthetic-ranges.xlsx',
          import.meta.url,
        ),
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.hyperlinks).toEqual([
      { ref: 'A1:C1', url: 'https://example.com' },
      { ref: 'F1:F3', url: 'https://example.com' },
    ]);
    // Every cell of the range shows it; none of them carries it.
    expect(ws.cell('B1').hyperlink).toEqual({ url: 'https://example.com' });
    expect(ws.cell('B1').hasOwnHyperlink).toBe(false);
    expect(ws.cell('D1').hyperlink).toBeUndefined();
    expect(ws.cell('D1').hasOwnHyperlink).toBe(false);
    ws.cell('D1').hyperlink = 'https://example.org';
    expect(ws.cell('D1').hasOwnHyperlink).toBe(true);
    expect(ws.hyperlinks).toHaveLength(3);
  });
});

describe('a value is the cell’s own', () => {
  const written = async (workbook: Workbook) =>
    (await Workbook.read(await workbook.write())).sheets[0]!;

  it('keeps what was checked, whatever becomes of the object given', async () => {
    const { workbook, worksheet: ws } = sheet();
    const run = { text: 'as given' };
    const result = { kind: 'number' as const, value: 1 };
    ws.cell('A1').value = { kind: 'richText', runs: [run] };
    ws.cell('A2').value = { kind: 'formula', formula: '1', result };
    // Half a surrogate pair: refused when set, and no way in afterwards.
    run.text = '\uD800';
    result.value = NaN;
    const read = await written(workbook);
    expect(read.cell('A1').text).toBe('as given');
    expect(read.cell('A2').value).toMatchObject({ result: { value: 1 } });
  });

  it('reads a getter once, though the object is frozen', async () => {
    const { workbook, worksheet: ws } = sheet();
    let text = 'Original';
    const get = { enumerable: true, get: () => text };
    const says = (rest: object, name: string) =>
      Object.freeze(Object.defineProperty(rest, name, get)) as never;
    ws.cell('A1').value = says({ kind: 'string' }, 'value');
    ws.cell('A2').value = Object.freeze({
      kind: 'richText',
      runs: Object.freeze([says({}, 'text')]),
    });
    ws.cell('A3').value = Object.freeze({
      kind: 'formula',
      formula: '1',
      result: says({ kind: 'string' }, 'value'),
    });
    text = 'Updated';
    const read = await written(workbook);
    for (const at of ['A1', 'A2', 'A3'])
      expect([ws.cell(at).text, read.cell(at).text]).toEqual([
        'Original',
        'Original',
      ]);
  });

  it('takes a date whose class works its parts out', async () => {
    const { workbook, worksheet: ws } = sheet();
    class Day {
      readonly month = 1;
      readonly day = 2;
      readonly hour = 0;
      readonly minute = 0;
      readonly second = 0;
      readonly millisecond = 0;
      get year() {
        return 2026;
      }
    }
    ws.cell('A1').value = { kind: 'date', value: new Day() };
    ws.cell('A2').value = {
      kind: 'formula',
      formula: '1',
      result: { kind: 'date', value: new Day() },
    };
    const read = await written(workbook);
    expect(read.cell('A1').value).toMatchObject({
      kind: 'date',
      value: { year: 2026, month: 1, day: 2 },
    });
    ws.cell('A3').value = ws.cell('A1').value;
    expect(ws.cell('A3').value).toBe(ws.cell('A1').value);
  });

  it('holds only what its kind says, frozen or not', () => {
    const { worksheet: ws } = sheet();
    ws.cell('B1').setDate(new Date(0), 'utc');
    const metadata = { by: 'me' };
    const font = { bold: true };
    for (const value of [
      { kind: 'empty' },
      { kind: 'number', value: 1 },
      { kind: 'richText', runs: [{ text: 'a', font }] },
      { kind: 'formula', formula: '1', result: { kind: 'string', value: 'a' } },
      ws.cell('B1').value,
    ] as CellValue[])
      for (const more of [
        { ...value, metadata },
        { ...value, ...(value.kind === 'number' ? { runs: [] } : { code: 1 }) },
      ])
        for (const given of [more, Object.freeze({ ...more })]) {
          ws.cell('A1').value = given as CellValue;
          expect(ws.cell('A1').value).toEqual(value);
        }
    // And so do the parts in it.
    ws.cell('A1').value = Object.freeze({
      kind: 'richText',
      runs: Object.freeze([
        Object.freeze({
          text: 'a',
          font: Object.freeze({ ...font, metadata }),
          metadata,
        }),
      ]),
    });
    expect(ws.cell('A1').value).toEqual({
      kind: 'richText',
      runs: [{ text: 'a', font }],
    });
  });

  it('reads every part of a value once, its kind too', () => {
    const { worksheet: ws } = sheet();
    const reads: string[] = [];
    /** The same value, with every part of it a getter that is counted. */
    const counted = (value: unknown, path: string): unknown => {
      if (typeof value !== 'object' || value === null) return value;
      const out = Array.isArray(value) ? [] : {};
      for (const [name, held] of Object.entries(value)) {
        const at = `${path}.${name}`;
        const inner = counted(held, at);
        Object.defineProperty(out, name, {
          enumerable: true,
          get: () => {
            reads.push(at);
            return inner;
          },
        });
      }
      return out;
    };
    ws.cell('B1').setDate(new Date(0), 'utc');
    const date = ws.cell('B1').value;
    const font = { bold: true, color: { rgb: 'FF112233' } };
    for (const value of [
      { kind: 'empty' },
      { kind: 'number', value: 1 },
      { kind: 'string', value: 'a' },
      { kind: 'boolean', value: true },
      { kind: 'error', code: '#N/A' },
      date,
      { kind: 'richText', runs: [{ text: 'a', font }, { text: 'b' }] },
      { kind: 'formula', formula: '1', array: { ref: 'A1' }, result: date },
    ] as CellValue[])
      for (const freeze of [false, true]) {
        reads.length = 0;
        const given = counted(value, '') as CellValue;
        ws.cell('A1').value = freeze ? Object.freeze(given) : given;
        expect(reads).toContain('.kind');
        expect(reads).toEqual([...new Set(reads)]);
        expect(ws.cell('A1').value).toEqual(value);
      }
  });

  it('takes nothing from a key called __proto__', () => {
    const { worksheet: ws } = sheet();
    ws.cell('A1').value = JSON.parse(
      '{"kind":"formula","formula":"1","__proto__":{"dynamic":true}}',
    );
    const { value } = ws.cell('A1');
    expect(value).toEqual({ kind: 'formula', formula: '1' });
    expect(Object.getPrototypeOf(value)).toBe(Object.prototype);
  });

  it('refuses a change to what it gave, which no file would hold', async () => {
    const { workbook, worksheet: ws } = sheet();
    ws.cell('A1').value = { kind: 'richText', runs: [{ text: 'a' }] };
    ws.cell('B1').value = 's';
    const bytes = await workbook.write();
    const cells = (await Workbook.read(bytes)).sheets[0]!;
    const reader = await WorkbookReader.open(bytes);
    const rows = [];
    for await (const row of reader.sheets[0]!.rows()) rows.push(row);
    for (const [rich, plain] of [
      [cells.cell('A1').value, cells.cell('B1').value],
      [rows[0]!.cells[0]!.value, rows[0]!.cells[1]!.value],
      rows[0]!.values,
    ] as never as { runs: { text: string }[]; value: string }[][]) {
      expect(() => (rich!.runs[0]!.text = 'b')).toThrow(TypeError);
      expect(() => rich!.runs.push({ text: 'b' })).toThrow(TypeError);
      expect(() => (plain!.value = 'b')).toThrow(TypeError);
    }
    // A value read may be set again, on any cell.
    cells.cell('A2').value = cells.cell('A1').value;
    expect(cells.cell('A2').text).toBe('a');
  });
});
