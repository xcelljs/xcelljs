import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { PLAIN_BOX } from '../codec/vml';
import { OpcPackage } from '../opc';
import { collectStream, utf8Decode } from '../util/bytes';
import { WriteError, XmlError } from '../util/errors';
import { toNote } from './note';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

const fixture = (name: string) =>
  readFileSync(new URL(`../../../../fixtures/xlsx/${name}`, import.meta.url));

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return utf8Decode(await (await OpcPackage.open(bytes)).read(name));
}

describe('note input', () => {
  it('takes text, rich text, an author and visibility', () => {
    expect(toNote('a')).toEqual({ text: { kind: 'string', value: 'a' } });
    expect(
      toNote({
        text: [{ text: 'b', font: { bold: true } }],
        author: 'Kim',
        visible: true,
      }),
    ).toEqual({
      text: { kind: 'richText', runs: [{ text: 'b', font: { bold: true } }] },
      author: 'Kim',
      visible: true,
    });
  });

  it.each([
    [null, /a note must be text/],
    [42, /a note must be text/],
    [{}, /a note needs text/],
    [{ text: 1 }, /a note needs text/],
    [{ text: [] }, /at least one run/],
    [{ text: 'x'.repeat(32_768) }, /32767/],
    [{ text: 'a', author: 1 }, /author must be a string/],
    [{ text: 'a', author: '\u0001' }, /U\+0001/],
    [{ text: 'a', visible: 'yes' }, /visible must be true or false/],
  ])('refuses %j', (input, error) => {
    expect(() => toNote(input as never)).toThrow(error);
  });
});

describe('notes API', () => {
  it('stops at a comments part whose bytes are no text it reads', async () => {
    // The document writes every part it reads back, so one it cannot
    // read it cannot keep. (The streaming reader's `info()`, which only
    // looks, leaves the notes out and reads the rest of the sheet.)
    const pkg = await OpcPackage.open(fixture('xlsxwriter-features.xlsx'));
    pkg.setPart('/xl/comments1.xml', new Uint8Array([0x3c, 0xff, 0xfe]));
    await expect(Workbook.read(await pkg.write())).rejects.toThrow(XmlError);
  });

  it('reads the notes of a file and keeps them untouched', async () => {
    const bytes = fixture('xlsxwriter-features.xlsx');
    const wb = await Workbook.read(bytes);
    const ws = wb.sheets[0]!;
    expect(ws.notes).toEqual([
      {
        address: 'A1',
        text: 'Header comment',
        runs: [
          {
            text: 'Header comment',
            font: {
              size: 8,
              color: { indexed: 81 },
              name: 'Tahoma',
              family: 2,
            },
          },
        ],
        author: '',
        visible: false,
        // xlsxwriter writes both `WithCells` flags, which Excel reads
        // reversed: the box stays where it is put.
        box: {
          movesWithCells: false,
          sizesWithCells: false,
          inset: undefined,
          insetMode: 'auto',
          locked: undefined,
          lockText: undefined,
        },
      },
    ]);
    expect(ws.cell('A1').note?.text).toBe('Header comment');
    expect(ws.cell('B1').note).toBeUndefined();
    const again = await wb.write();
    expect(await part(again, '/xl/comments1.xml')).toBe(
      await part(bytes, '/xl/comments1.xml'),
    );
  });

  it('adds, changes and removes notes on a file', async () => {
    const bytes = fixture('openpyxl-basic.xlsx');
    const wb = await Workbook.read(bytes);
    const ws = wb.sheets[0]!;
    expect(ws.cell('A2').note).toEqual({
      text: '메모',
      runs: undefined,
      author: 'xcelljs',
      visible: false,
      box: PLAIN_BOX,
    });
    ws.cell('A2').note = 'changed';
    ws.cell('C3').note = { text: 'new', author: 'Kim', visible: true };
    expect(
      ws.notes.map((n) => [n.address, n.text, n.author, n.visible]),
    ).toEqual([
      ['A2', 'changed', 'xcelljs', false],
      ['C3', 'new', 'Kim', true],
    ]);
    const out = await wb.write();
    expect(await part(out, '/xl/comments/comment1.xml')).toContain(
      '<comment ref="A2" authorId="0" shapeId="0"><text><t>changed</t></text></comment>' +
        '<comment ref="C3" authorId="1"><text><t>new</t></text></comment>',
    );
    const vml = await part(out, '/xl/drawings/commentsDrawing1.vml');
    // Block 1 is the file's; ids 1025 (free) then up.
    expect(vml).toContain('id="_x0000_s1025"');
    const back = await Workbook.read(out);
    expect(back.sheets[0]!.cell('C3').note?.visible).toBe(true);
    // Removing every note removes the parts.
    back.sheets[0]!.cell('A2').note = undefined;
    back.sheets[0]!.cell('C3').note = undefined;
    back.sheets[0]!.cell('C3').note = undefined; // none left
    const pkg = await OpcPackage.open(await back.write());
    expect(pkg.has('/xl/comments/comment1.xml')).toBe(false);
    expect(pkg.has('/xl/drawings/commentsDrawing1.vml')).toBe(false);
    expect(
      utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml')),
    ).not.toContain('legacyDrawing');
  });

  it('writes notes on new sheets with workbook-wide shape ids', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    wb.sheets[1]!.cell('B2').note = 'second sheet';
    const sheet = wb.addSheet('New');
    sheet.cell('XFD1048576').note = 'corner';
    const out = await wb.write();
    const pkg = await OpcPackage.open(out);
    // Block 1 belongs to the fixture's drawing.
    expect(await part(out, '/xl/drawings/vmlDrawing2.vml')).toContain(
      'data="2"',
    );
    expect(await part(out, '/xl/drawings/vmlDrawing3.vml')).toContain(
      'data="3"',
    );
    expect(pkg.contentTypeOf('/xl/comments2.xml')).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
    );
    expect(await part(out, '/xl/worksheets/_rels/sheet2.xml.rels')).toContain(
      'Target="../comments2.xml"',
    );
    expect(await part(out, '/xl/worksheets/sheet2.xml')).toMatch(
      /<\/sheetData>.*<legacyDrawing r:id="rId2"\/><\/worksheet>$/,
    );
  });

  it('does not remove a note part another sheet took after a save', async () => {
    const wb = new Workbook();
    const first = wb.addSheet('First');
    const second = wb.addSheet('Second');
    second.cell('A1').note = 'old';
    await wb.write();
    second.cell('A1').note = undefined;
    await wb.write(); // its parts are gone from the package
    first.cell('A1').note = 'reused';
    const pkg = await OpcPackage.open(await wb.write());
    expect(utf8Decode(await pkg.read('/xl/comments1.xml'))).toContain('reused');
    expect(pkg.has('/xl/drawings/vmlDrawing1.vml')).toBe(true);
  });

  it('keeps notes when a cell is cleared', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.cell('A1').note = 'stays';
    ws.cell('A1').clear();
    expect(ws.cell('A1').note?.text).toBe('stays');
    expect(() => (ws.cell(0, 1).note = 'x')).toThrow();
  });

  it('refuses notes on sheets it cannot change them on', async () => {
    const pkg = await OpcPackage.open(fixture('openpyxl-basic.xlsx'));
    const rels = await pkg.relationships('/xl/worksheets/sheet1.xml');
    await pkg.setRelationships('/xl/worksheets/sheet1.xml', [
      ...rels,
      {
        id: 'threaded',
        type: 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
        target: '/xl/threadedComments/threadedComment1.xml',
      },
    ]);
    const wb = await Workbook.read(await pkg.write());
    const ws = wb.sheets[0]!;
    expect(ws.cell('A2').note?.text).toBe('메모');
    expect(() => (ws.cell('A2').note = 'x')).toThrow(/threaded comments/);
  });

  it('streams notes', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const first = writer.addSheet('First');
    first.note('B2', { text: 'streamed', author: 'Kim' });
    first.note('C3', 'gone');
    first.note('C3', undefined);
    await first.addRow(['a']);
    expect(() => first.note('nowhere', 'x')).toThrow(/invalid cell address/);
    await first.commit();
    expect(() => first.note('A1', 'late')).toThrow(WriteError);
    const second = writer.addSheet('Second');
    second.note('A1', 'two');
    await writer.close();
    const bytes = await reading;
    const pkg = await OpcPackage.open(bytes);
    expect(pkg.contentTypeOf('/xl/drawings/vmlDrawing2.vml')).toBe(
      'application/vnd.openxmlformats-officedocument.vmlDrawing',
    );
    expect(await part(bytes, '/xl/worksheets/sheet1.xml')).toContain(
      '<legacyDrawing r:id="rId2"/></worksheet>',
    );
    expect(await part(bytes, '/xl/drawings/vmlDrawing2.vml')).toContain(
      'data="2"',
    );
    const wb = await Workbook.read(bytes);
    expect(wb.sheets[0]!.notes).toEqual([
      {
        address: 'B2',
        text: 'streamed',
        runs: undefined,
        author: 'Kim',
        visible: false,
        box: PLAIN_BOX,
      },
    ]);
    expect(wb.sheets[1]!.cell('A1').note?.text).toBe('two');
  });
});

describe('a note’s box', () => {
  it('shapes the box and keeps what is left out', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheets[0]!;
    ws.cell('A2').note = { text: 'boxed', box: { locked: true } };
    expect(ws.cell('A2').note?.box).toEqual({ ...PLAIN_BOX, locked: true });
    // The rest of the box stays put when only one field is asked for.
    ws.cell('A2').note = { text: 'again', box: { lockText: false } };
    expect(ws.cell('A2').note?.box).toEqual({
      ...PLAIN_BOX,
      locked: true,
      lockText: false,
    });
    const again = await Workbook.read(await wb.write());
    expect(again.sheets[0]!.cell('A2').note?.box).toEqual({
      ...PLAIN_BOX,
      locked: true,
      lockText: false,
    });
  });

  it('is put back on another cell as it was read', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheets[0]!;
    ws.cell('A2').note = {
      text: 'boxed',
      box: { movesWithCells: true, inset: '2mm,2mm,2mm,2mm' },
    };
    const read = ws.cell('A2').note!;
    ws.cell('C3').note = { text: read.text, box: read.box };
    expect(ws.cell('C3').note?.box).toEqual(read.box);
  });

  it('is left alone by a note put back as it was read', async () => {
    const bytes = fixture('xlsxwriter-features.xlsx');
    const wb = await Workbook.read(bytes);
    const ws = wb.sheets[0]!;
    const note = ws.cell('A1').note!;
    ws.cell('A1').note = {
      text: note.runs ?? note.text,
      author: note.author,
      visible: note.visible,
      box: note.box,
    };
    expect(await part(await wb.write(), '/xl/drawings/vmlDrawing1.vml')).toBe(
      await part(bytes, '/xl/drawings/vmlDrawing1.vml'),
    );
  });

  it('refuses a box it cannot write', () => {
    for (const [box, message] of [
      [{ movesWithCells: 1 }, /movesWithCells must be true or false/],
      [{ sizesWithCells: 'yes' }, /sizesWithCells must be true or false/],
      [{ locked: 1 }, /locked must be true or false/],
      [{ lockText: 'no' }, /lockText must be true or false/],
      [{ insetMode: 'tight' }, /insetMode must be 'auto' or 'custom'/],
      [{ inset: 2 }, /inset must be a string of VML lengths/],
      [{ inset: '1mm,1mm,1mm,1mm,1mm' }, /one to four lengths/],
      [{ inset: '1furlong' }, /one to four lengths/],
    ] as const)
      expect(() => toNote({ text: 'x', box } as never)).toThrow(message);
    expect(() => toNote({ text: 'x', box: null } as never)).toThrow(
      /a note box must be an object/,
    );
    // Every field given nothing asks for nothing.
    expect(
      toNote({
        text: 'x',
        box: { locked: undefined, inset: undefined, insetMode: 'custom' },
      }),
    ).toEqual({ text: expect.anything(), box: expect.anything() });
    expect(toNote({ text: 'x', box: { inset: ' 1.5mm , 2mm ' } })).toBeTruthy();
  });
});

describe('a note’s box on the move', () => {
  it('goes with a copied row and with a copied sheet', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    const ws = wb.sheets[0]!;
    ws.cell('A1').note = {
      text: 'boxed',
      box: { movesWithCells: true, locked: true },
    };
    ws.insertCopiedRows(5, 1, 1);
    const copy = wb.copySheet(ws.name);
    const again = await Workbook.read(await wb.write());
    const want = { ...PLAIN_BOX, movesWithCells: true, locked: true };
    expect(again.sheets[0]!.cell('A5').note?.box).toEqual(want);
    expect(again.sheet(copy.name)!.cell('A1').note?.box).toEqual(want);
  });

  it('leaves the note as it was when the box is refused', async () => {
    const bytes = fixture('xlsxwriter-features.xlsx');
    // The shape has a `<v:textbox>` but binds a prefix for Office, so
    // the insets go; take the textbox away to be refused.
    const pkg = await OpcPackage.open(bytes);
    const vml = await pkg.readText('/xl/drawings/vmlDrawing1.vml');
    pkg.setPart(
      '/xl/drawings/vmlDrawing1.vml',
      new TextEncoder().encode(vml.replace(/<v:textbox[^]*?<\/v:textbox>/, '')),
    );
    const without = await Workbook.read(await pkg.write());
    const sheet = without.sheets[0]!;
    expect(() => {
      sheet.cell('A1').note = { text: 'new words', box: { inset: '2mm' } };
    }).toThrow(/has no <v:textbox>/);
    expect(sheet.cell('A1').note?.text).toBe('Header comment');
  });
});
