import type { WorksheetPart } from '../codec/worksheet';

import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { XcellError } from '../util/errors';
import { FALLBACK_COLUMN_WIDTH, MAX_COLUMN_WIDTH } from './column';
import { Workbook } from './workbook';

const sheet = () => new Workbook().addSheet('S');

describe('Column', () => {
  it('sets the width in the characters Excel shows', async () => {
    const wb = new Workbook();
    const column = wb.addSheet('S').column('C');
    expect(column.characters).toBeUndefined();
    // 8 characters of the default 7-pixel digit, plus 5 pixels of padding.
    column.characters = 8;
    expect(column.width).toBe(8.7109375);
    expect(column.characters).toBe(8);
    // Excel draws whole pixels, so a half character comes back snapped to
    // one. The count is exact; 12.43 is what Excel's box rounds it to.
    column.characters = 12.5;
    expect(column.characters).toBe(12.428571428571429);
    expect(Math.round(column.characters! * 100) / 100).toBe(12.43);
    // A narrower digit writes a narrower column for the same count.
    wb.digitWidth = 6;
    column.characters = 8;
    expect(column.width).toBe(8.83203125);
    expect(column.characters).toBe(8);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.column(3).width,
    ).toBe(8.83203125);
    column.characters = undefined;
    expect(column.characters).toBeUndefined();
    expect(column.width).toBeUndefined();
    expect(() => (column.characters = -1)).toThrow(XcellError);
    expect(() => (column.characters = MAX_COLUMN_WIDTH + 1)).toThrow(
      /column width in characters/,
    );
  });

  it('takes the widest column Excel does, padding and all', async () => {
    // Excel 16.115 set a column of its own to 255 characters and drew it 1535
    // pixels wide at a digit width of 6 (2026-11-25): a stored width of
    // 255.83, over the 255 the box itself stops at. So the count is what is
    // capped, and the stored width goes as far as the padding takes it.
    const wb = new Workbook();
    const column = wb.addSheet('S').column('C');
    column.characters = MAX_COLUMN_WIDTH;
    expect(column.width).toBe(255.7109375);
    expect(column.characters).toBe(MAX_COLUMN_WIDTH);
    column.characters = 254.29;
    expect(column.width).toBe(255.00390625);
    wb.digitWidth = 6;
    column.characters = MAX_COLUMN_WIDTH;
    expect(column.width).toBe(255.83203125);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.column(3).width,
    ).toBe(255.83203125);
    // A stored width is still held to what that widest column comes to.
    column.width = 255.83203125;
    expect(() => (column.width = 255.8359375)).toThrow(/column width/);
    wb.digitWidth = 7;
    expect(() => (column.width = 255.83203125)).toThrow(/column width/);
  });

  it('reports the column’s own width, not the sheet’s default', () => {
    const ws = sheet();
    ws.defaultColumnWidth = 8.7109375; // 8 characters at the default digit
    expect(ws.column('E').width).toBeUndefined();
    expect(ws.column('E').characters).toBeUndefined();
    ws.column('E').characters = 8;
    expect(ws.column('E').width).toBe(8.7109375);
    expect(ws.column('E').characters).toBe(8);
  });

  it('counts a zero width as hidden, and unhiding clears it', async () => {
    // Excel 16.115 reported a column stored `width="0"` hidden although it
    // carried no flag, and unhiding it gave the column the sheet's default
    // width rather than the 0 it stored (2026-11-25).
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const column = ws.column('C');
    column.characters = 0;
    expect(column.width).toBe(0);
    expect(column.hidden).toBe(true);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.column(3).hidden,
    ).toBe(true);
    column.hidden = false;
    expect(column.hidden).toBe(false);
    expect(column.width).toBeUndefined();
    // A column with other properties keeps a width, so it is not drawn
    // zero-wide: unhiding leaves it the synthesized default.
    const other = ws.column('E');
    other.outlineLevel = 1;
    other.width = 0;
    expect(other.hidden).toBe(true);
    other.hidden = false;
    expect(other.width).toBe(FALLBACK_COLUMN_WIDTH);
    expect(other.outlineLevel).toBe(1);
    // The flag hides a column of its own width, and unhiding keeps that width.
    const flagged = ws.column('G');
    flagged.characters = 8;
    flagged.hidden = true;
    expect(flagged.hidden).toBe(true);
    flagged.hidden = false;
    expect(flagged.width).toBe(8.7109375);
  });

  it('sets and clears the width', async () => {
    const wb = new Workbook();
    const column = wb.addSheet('S').column('C');
    expect(column.index).toBe(3);
    expect(column.letter).toBe('C');
    expect(column.width).toBeUndefined();
    column.width = 25;
    expect(column.width).toBe(25);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.column(3).width,
    ).toBe(25);
    column.width = undefined;
    expect(column.width).toBeUndefined();
  });

  it('gives a column with only other properties the default width', () => {
    const ws = sheet();
    ws.column(2).hidden = true;
    expect(ws.column(2).width).toBe(FALLBACK_COLUMN_WIDTH);
    ws.defaultColumnWidth = 12;
    ws.column(4).outlineLevel = 2;
    expect(ws.column(4).width).toBe(12);
    expect(ws.column(4).outlineLevel).toBe(2);
    // Clearing the width keeps the column, at the (now set) sheet default width.
    ws.column(2).width = undefined;
    expect(ws.column(2).width).toBe(12);
    expect(ws.column(2).hidden).toBe(true);
    // A column with nothing left but a width disappears.
    ws.column(2).hidden = false;
    expect(ws.column(2).width).toBeUndefined();
    ws.column(4).outlineLevel = 0;
    expect(ws.column(4).outlineLevel).toBe(0);
  });

  it('validates values', () => {
    const column = sheet().column(1);
    expect(() => (column.width = -1)).toThrow(XcellError);
    expect(() => (column.width = MAX_COLUMN_WIDTH + 1)).toThrow(/column width/);
    const ws = sheet();
    expect(() => (ws.defaultColumnWidth = MAX_COLUMN_WIDTH + 1)).toThrow(
      /default column width/,
    );
    ws.defaultColumnWidth = 255.7109375;
    expect(ws.defaultColumnWidth).toBe(255.7109375);
    expect(() => (column.outlineLevel = -1)).toThrow(/outline level/);
    expect(() => (column.hidden = 1 as never)).toThrow(TypeError);
  });

  it('has a default style that empty and new cells take', () => {
    const ws = sheet();
    const column = ws.column('B');
    column.style = { numberFormat: 'yyyy-mm-dd' };
    expect(column.style.numberFormat).toBe('yyyy-mm-dd');
    expect(column.width).toBe(FALLBACK_COLUMN_WIDTH);
    ws.cell('B5').value = {
      kind: 'date',
      value: {
        year: 2026,
        month: 1,
        day: 2,
        hour: 0,
        minute: 0,
        second: 0,
        millisecond: 0,
      },
    };
    expect(ws.cell('B5').style.numberFormat).toBe('yyyy-mm-dd');
    expect(column.cell(5).address).toBe('B5');
    // Resetting to the default style removes the style attribute.
    column.style = { numberFormat: 'General' };
    expect(ws.column('B').style.numberFormat).toBe('General');
  });
});

describe('review fa8d2c2: widths read from the file survive', () => {
  it('keeps a width the column already had when another property is undone', () => {
    const ws = sheet();
    const part = (ws as unknown as { part: WorksheetPart }).part;
    // As read from a file: <col min="1" max="3" width="20"/>.
    for (const col of [1, 2, 3])
      part.updateColumn(col, () => [{ name: 'width', value: '20' }]);
    ws.column('B').hidden = true;
    ws.column('B').hidden = false;
    expect(ws.column('B').width).toBe(20);
  });
});

describe('a column’s own style', () => {
  it('says whether the column sets one', () => {
    const ws = new Workbook().addSheet('S');
    expect(ws.column(1).hasOwnStyle).toBe(false);
    ws.column(1).width = 20;
    expect(ws.column(1).hasOwnStyle).toBe(false);
    ws.column(1).style = { numberFormat: '0.00' };
    expect(ws.column(1).hasOwnStyle).toBe(true);
  });
});

describe('what a column holds, taken and put back', () => {
  it('puts back what setting the properties again cannot', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.column(2).width = 20;
    const written = await wb.write();
    // A `<col>` carries attributes xcelljs does not model, and a width
    // with no `customWidth` is not the same as one with it.
    const seeded = utf8Decode(
      await (await OpcPackage.open(written)).read('/xl/worksheets/sheet1.xml'),
    ).replace('customWidth="1"', 'bestFit="1" myOwn="x"');
    const pkg = await OpcPackage.open(written);
    pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(seeded));
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheet('S')!;

    const taken = sheet.column(2).snapshot();
    sheet.column(2).width = undefined;
    sheet.column(2).style = { font: { bold: true } };
    sheet.column(2).restore(taken);
    const out = utf8Decode(
      await (
        await OpcPackage.open(await read.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(out).toContain('bestFit="1"');
    expect(out).toContain('myOwn="x"');
    expect(out).not.toContain('customWidth');

    // A column the sheet holds nothing for goes back to that.
    const empty = sheet.column(5).snapshot();
    sheet.column(5).width = 30;
    sheet.column(5).restore(empty);
    expect(sheet.column(5).width).toBeUndefined();

    // What a column held is that column's.
    expect(() => sheet.column(3).restore(taken)).toThrow(
      /only be put back where it was taken from/,
    );
    const other = (await Workbook.read(await read.write())).sheet('S')!;
    expect(() => other.column(2).restore(taken)).toThrow(
      /only be put back where it was taken from/,
    );
  });
});

describe('a width nobody asked for', () => {
  it('is not the column\u2019s own', () => {
    const ws = new Workbook().addSheet('S');
    // A `<col>` must carry a width, so a column given only `hidden` or
    // an outline level is written at the sheet's default — it is there
    // for Excel, not because anyone asked for it.
    ws.column(2).hidden = true;
    expect(ws.column(2).width).toBe(9.140625);
    expect(ws.column(2).hasOwnWidth).toBe(false);
    ws.column(3).width = 20;
    expect(ws.column(3).hasOwnWidth).toBe(true);
    // A column nobody has touched has no width at all.
    expect(ws.column(4).width).toBeUndefined();
    expect(ws.column(4).hasOwnWidth).toBe(false);
  });

  it('says the same of a file it is read back from', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.column(2).hidden = true;
    ws.column(3).width = 20;
    const bytes = await wb.write();
    // The file says it itself: `customWidth` marks a width that is not
    // the default (`CT_Col`), and the hidden column carries none.
    const xml = utf8Decode(
      await (await OpcPackage.open(bytes)).read('/xl/worksheets/sheet1.xml'),
    );
    expect(xml).toContain(
      '<col min="2" max="2" width="9.140625" hidden="1"/>' +
        '<col min="3" max="3" width="20" customWidth="1"/>',
    );
    const back = (await Workbook.read(bytes)).sheet('S')!;
    expect(back.column(2).hasOwnWidth).toBe(false);
    expect(back.column(3).hasOwnWidth).toBe(true);
  });

  it('counts a width Excel measured, and any width but the default', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/worksheets/sheet1.xml';
    const xml = utf8Decode(await pkg.read(name));
    // What Excel writes for a column it fitted to its cells, and for one
    // simply given a width: neither carries `customWidth`, and both are
    // the column's own.
    pkg.setPart(
      name,
      utf8Encode(
        xml.replace(
          '<sheetData>',
          '<cols><col min="2" max="2" width="20" bestFit="1"/>' +
            '<col min="3" max="3" width="30"/>' +
            '<col min="4" max="4" width="9.140625"/></cols><sheetData>',
        ),
      ),
    );
    const back = (await Workbook.read(await pkg.write())).sheet('S')!;
    expect(back.column(2).hasOwnWidth).toBe(true);
    expect(back.column(3).hasOwnWidth).toBe(true);
    // The width the sheet gives a column that asks for none is no width
    // of that column's own.
    expect(back.column(4).hasOwnWidth).toBe(false);
  });

  it('reads the sheet’s default as a number, however it is spelled', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/worksheets/sheet1.xml';
    // A sheet may write its default as `12.50`, where the column
    // carrying it reads back as `12.5`.
    pkg.setPart(
      name,
      utf8Encode(
        utf8Decode(await pkg.read(name)).replace(
          '<sheetData>',
          '<sheetFormatPr defaultColWidth="12.50"/>' +
            '<cols><col min="2" max="2" width="12.50" hidden="1"/>' +
            '<col min="3" max="3" width="13" hidden="1"/></cols><sheetData>',
        ),
      ),
    );
    const back = (await Workbook.read(await pkg.write())).sheet('S')!;
    expect(back.column(2).width).toBe(12.5);
    expect(back.column(2).hasOwnWidth).toBe(false);
    expect(back.column(3).hasOwnWidth).toBe(true);
  });
});
