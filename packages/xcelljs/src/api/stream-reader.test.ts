import { describe, expect, it } from 'vitest';

import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { XmlError } from '../util/errors';
import { WorkbookReader } from './stream-reader';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

async function sample(): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addSheet('Data');
  ws.cell('A1').value = 'name';
  ws.cell('A1').style = { font: { bold: true } };
  ws.cell('B1').value = 2.5;
  ws.cell('C3').value = {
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
  ws.row(3).height = 25;
  ws.row(4).hidden = true;
  ws.row(4).outlineLevel = 1;
  wb.addSheet('Second').cell('A1').value = true;
  return wb.write();
}

describe('WorkbookReader', () => {
  it('lists sheets and streams rows with values and styles', async () => {
    const reader = await WorkbookReader.open(await sample());
    expect(reader.sheets.map((s) => [s.id, s.name, s.state])).toEqual([
      [1, 'Data', 'visible'],
      [2, 'Second', 'visible'],
    ]);
    expect(reader.dateSystem).toBe(1900);
    const rows = [];
    for await (const row of reader.sheet('data')!.rows()) rows.push(row);
    expect(rows.map((r) => r.number)).toEqual([1, 3, 4]);
    const [first, third, fourth] = rows;
    expect(first!.cells.map((c) => [c.address, c.text])).toEqual([
      ['A1', 'name'],
      ['B1', '2.5'],
    ]);
    expect(first!.cell(1)!.style.font.bold).toBe(true);
    expect(first!.cell(1)!.style).toBe(first!.cell(1)!.style); // resolved once
    expect(first!.cell(2)!.styleIndex).toBe(0);
    expect(first!.cell(9)).toBeUndefined();
    expect(third!.height).toBe(25);
    expect(third!.cell(3)!.value).toMatchObject({ kind: 'date' });
    expect(fourth).toMatchObject({
      hidden: true,
      outlineLevel: 1,
      height: undefined,
    });
    expect(fourth!.attributes).toEqual([
      { name: 'hidden', value: '1' },
      { name: 'outlineLevel', value: '1' },
    ]);
    expect(first!.hidden).toBe(false);
    expect(first!.outlineLevel).toBe(0);
    expect(reader.sheet('missing')).toBeUndefined();
  });

  it('can stop early and read a sheet again', async () => {
    const reader = await WorkbookReader.open(await sample());
    const sheet = reader.sheets[0]!;
    for await (const row of sheet.rows()) {
      expect(row.number).toBe(1);
      break;
    }
    let count = 0;
    for await (const _row of sheet.rows()) count++;
    expect(count).toBe(3);
  });

  it('reads what the streaming writer wrote', async () => {
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        for (let i = 1; i <= 2000; i++)
          await ws.addRow([`row ${i}`, i, i % 2 === 0]);
        await writer.close();
      })(),
    ]);
    const reader = await WorkbookReader.open(bytes, {
      limits: { maxEntries: 50 },
    });
    let count = 0;
    let last = 0;
    for await (const row of reader.sheets[0]!.rows()) {
      count++;
      last =
        row.cells[1]!.value.kind === 'number' ? row.cells[1]!.value.value : -1;
    }
    expect(count).toBe(2000);
    expect(last).toBe(2000);
  });

  it('lists cells left to right even when the file does not', async () => {
    const { OpcPackage } = await import('../opc');
    const { utf8Decode, utf8Encode } = await import('../util/bytes');
    const pkg = await OpcPackage.open(await sample());
    const name = '/xl/worksheets/sheet1.xml';
    const xml = utf8Decode(await pkg.read(name));
    pkg.setPart(
      name,
      utf8Encode(
        xml.replace(
          /<sheetData>.*<\/sheetData>/,
          '<sheetData><row r="1"><c r="C1"><v>3</v></c><c r="A1"><v>1</v></c></row></sheetData>',
        ),
      ),
    );
    const reader = await WorkbookReader.open(await pkg.write());
    for await (const row of reader.sheets[0]!.rows())
      expect(row.cells.map((c) => c.address)).toEqual(['A1', 'C1']);
  });

  it('reports invalid UTF-8 in a sheet', async () => {
    const { OpcPackage } = await import('../opc');
    const pkg = await OpcPackage.open(await sample());
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new Uint8Array([0x3c, 0xff, 0xfe]),
    );
    const reader = await WorkbookReader.open(await pkg.write());
    await expect(
      (async () => {
        for await (const _row of reader.sheets[0]!.rows()) void _row;
      })(),
    ).rejects.toThrow(XmlError);
  });
});

describe('StreamedRow.values', () => {
  it('puts each value at its column, up to the last there is', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('B1').value = 'b';
    ws.cell('E1').value = 5;
    ws.cell('G1').style = { font: { bold: true } }; // a cell with no value
    ws.cell('A2').style = { font: { bold: true } };
    const reader = await WorkbookReader.open(await wb.write());
    const rows = [];
    for await (const row of reader.sheets[0]!.rows()) rows.push(row.values);
    const empty = { kind: 'empty' };
    expect(rows).toEqual([
      [
        empty,
        { kind: 'string', value: 'b' },
        empty,
        empty,
        { kind: 'number', value: 5 },
      ],
      [],
    ]);
  });
});

describe('SheetReader.info', () => {
  it('reads what comes besides the rows, once', async () => {
    const wb = new Workbook();
    wb.addSheet('First').cell('A1').value = 1;
    const ws = wb.addSheet('Report');
    for (let row = 1; row <= 50; row++) ws.cell(row, 1).value = `row ${row}`;
    ws.merge('B1:C2');
    ws.frozen = { rows: 1 };
    ws.autoFilter = 'A1:A50';
    ws.cell('D1').hyperlink = { url: 'https://example.com/', tooltip: 'Docs' };
    ws.cell('D2').hyperlink = { location: 'First!A1' };
    ws.addDataValidation('E1:E9', { type: 'list', values: ['a', 'b'] });
    ws.protect({ sort: true });
    ws.setPageSetup({ orientation: 'landscape', printTitles: { rows: '1' } });
    ws.setHeaderFooter({ oddFooter: '&P' });
    ws.cell('G1').value = 'q';
    ws.cell('G2').value = 1;
    ws.addTable({ ref: 'G1:G2', name: 'Sales' });
    ws.cell('H1').note = { text: 'check this', author: 'Kim', visible: true };
    ws.addImage({
      data: new Uint8Array([
        0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49,
        0x48, 0x44, 0x52, 0, 0, 0, 0x20, 0, 0, 0, 0x10,
      ]),
      at: 'I1',
    });
    const reader = await WorkbookReader.open(await wb.write());
    const sheet = reader.sheet('Report')!;
    const info = await sheet.info();
    expect(info).toMatchObject({
      dimension: 'A1:G50',
      merges: ['B1:C2'],
      hyperlinks: [
        { ref: 'D1', url: 'https://example.com/', tooltip: 'Docs' },
        { ref: 'D2', location: 'First!A1' },
      ],
      dataValidations: [
        { ranges: ['E1:E9'], type: 'list', values: ['a', 'b'] },
      ],
      frozen: { rows: 1, columns: 0 },
      views: [{ zoom: 100, pane: { frozen: true, y: 1 } }],
      autoFilter: 'A1:A50',
      protection: { sort: true, hasPassword: false },
      pageSetup: { orientation: 'landscape', printTitles: { rows: '1:1' } },
      headerFooter: { oddFooter: '&P' },
      // The tables are read from the parts the sheet relates to.
      tables: [
        { name: 'Sales', ref: 'G1:G2', columns: ['q'], headerRow: true },
      ],
      // So are the notes, text, author and all.
      notes: [
        { address: 'H1', text: 'check this', author: 'Kim', visible: true },
      ],
      // And the pictures, without reading the image bytes.
      images: [
        {
          id: 2,
          name: 'Picture 2',
          anchor: {
            type: 'oneCell',
            from: { cell: 'I1', x: 0, y: 0 },
            width: 32,
            height: 16,
          },
        },
      ],
    });
    expect(await reader.sheet('Report')!.info()).toBe(info); // kept
    // Rows still stream after the info was read.
    let count = 0;
    for await (const _ of sheet.rows()) count++;
    expect(count).toBe(50);
    expect(await reader.sheets[0]!.info()).toMatchObject({
      dimension: 'A1',
      merges: [],
      hyperlinks: [],
      frozen: undefined,
      protection: undefined,
      tables: [],
      notes: [],
      images: [],
    });
  });

  it('reads the tables of a streamed sheet, and leaves out what is no table', async () => {
    const writer = new WorkbookWriter();
    const [written] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        ws.addTable({ ref: 'A1:B3', name: 'Rows', columns: ['a', 'b'] });
        for (let row = 1; row <= 3; row++) await ws.addRow([row, row * 2]);
        ws.merge('D1:E1');
        await writer.close();
      })(),
    ]);
    expect(
      (await (await WorkbookReader.open(written)).sheets[0]!.info()).tables,
    ).toMatchObject([{ name: 'Rows', ref: 'A1:B3', columns: ['a', 'b'] }]);
    // A part that is no table xcelljs models is left out, as it is left
    // out of a sheet read whole, and the rest of the info is read.
    const { OpcPackage } = await import('../opc');
    const pkg = await OpcPackage.open(written);
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode('<notATable xmlns="urn:z"/>'),
    );
    const odd = await (
      await WorkbookReader.open(await pkg.write())
    ).sheets[0]!.info();
    expect(odd.tables).toEqual([]);
    expect(odd.merges).toEqual(['D1:E1']);
    // Nor does a part whose bytes are no text xcelljs reads — a table
    // written as UTF-16, which the standard allows — take the rest of
    // the info with it.
    const wide = await OpcPackage.open(written);
    const table = utf8Decode(await wide.read('/xl/tables/table1.xml'));
    const utf16 = new Uint8Array(2 + table.length * 2);
    utf16.set([0xff, 0xfe]);
    for (let i = 0; i < table.length; i++) {
      const code = table.charCodeAt(i);
      utf16[2 + i * 2] = code & 0xff;
      utf16[3 + i * 2] = code >> 8;
    }
    wide.setPart('/xl/tables/table1.xml', utf16);
    const other = await (
      await WorkbookReader.open(await wide.write())
    ).sheets[0]!.info();
    expect(other.tables).toEqual([]);
    expect(other.merges).toEqual(['D1:E1']);
    // A notes part it cannot read goes the same way.
    const noted = new Workbook();
    const sheet = noted.addSheet('S');
    sheet.merge('A1:B1');
    sheet.cell('C3').note = 'hm';
    const broken = await OpcPackage.open(await noted.write());
    broken.setPart('/xl/comments1.xml', new Uint8Array([0x3c, 0xff, 0xfe]));
    const left = await (
      await WorkbookReader.open(await broken.write())
    ).sheets[0]!.info();
    expect(left.notes).toEqual([]);
    expect(left.merges).toEqual(['A1:B1']);
    // With only the VML unreadable the note is still read, but what it
    // alone says — whether the note is always shown — is unknown.
    const boxless = await OpcPackage.open(await noted.write());
    boxless.setPart(
      '/xl/drawings/vmlDrawing1.vml',
      new Uint8Array([0x3c, 0xff, 0xfe]),
    );
    const hidden = await (
      await WorkbookReader.open(await boxless.write())
    ).sheets[0]!.info();
    const box = {
      address: 'C3',
      text: 'hm',
      runs: undefined,
      author: '',
      visible: undefined,
    };
    expect(hidden.notes).toEqual([box]);
    // The same where the VML is text but no markup xcelljs can read.
    const torn = await OpcPackage.open(await noted.write());
    const vml = '/xl/drawings/vmlDrawing1.vml';
    torn.setPart(
      vml,
      utf8Encode(
        utf8Decode(await torn.read(vml)).replace('</xml>', '<!-- torn -->'),
      ),
    );
    const read = await (
      await WorkbookReader.open(await torn.write())
    ).sheets[0]!.info();
    expect(read.notes).toEqual([box]);
    // A drawing part it cannot read lists no picture, and the rest of
    // the sheet is read as ever.
    const drawn = new Workbook();
    const sheet2 = drawn.addSheet('S');
    sheet2.merge('A1:B1');
    sheet2.addImage({
      data: new Uint8Array([
        0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49,
        0x48, 0x44, 0x52, 0, 0, 0, 0x20, 0, 0, 0, 0x10,
      ]),
      at: 'C3',
    });
    const blind = await OpcPackage.open(await drawn.write());
    blind.setPart(
      '/xl/drawings/drawing1.xml',
      new Uint8Array([0x3c, 0xff, 0xfe]),
    );
    const seen = await (
      await WorkbookReader.open(await blind.write())
    ).sheets[0]!.info();
    expect(seen.images).toEqual([]);
    expect(seen.merges).toEqual(['A1:B1']);
    // The same where the drawing's own relationships are what cannot
    // be read: without them its pictures cannot be placed.
    const loose = await OpcPackage.open(await drawn.write());
    loose.setPart(
      '/xl/drawings/_rels/drawing1.xml.rels',
      new Uint8Array([0x3c, 0xff, 0xfe]),
    );
    const placed = await (
      await WorkbookReader.open(await loose.write())
    ).sheets[0]!.info();
    expect(placed.images).toEqual([]);
    expect(placed.merges).toEqual(['A1:B1']);
  });

  it('reads a streamed sheet and lets a failed read be retried', async () => {
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        for (let row = 1; row <= 1000; row++) await ws.addRow([row]);
        ws.merge('A1:B1');
        await writer.close();
      })(),
    ]);
    const reader = await WorkbookReader.open(bytes);
    const sheet = reader.sheets[0]!;
    const internal = reader as unknown as {
      readInfo: (...args: unknown[]) => Promise<unknown>;
    };
    const original = internal.readInfo.bind(reader);
    internal.readInfo = () => Promise.reject(new Error('read failed'));
    await expect(sheet.info()).rejects.toThrow('read failed');
    internal.readInfo = original;
    expect((await sheet.info()).merges).toEqual(['A1:B1']);
  });
});

describe('streamed dynamic array formulas', () => {
  it('writes the metadata once and reads the formulas back as dynamic', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const sheet = writer.addSheet('S');
    await sheet.addRow([
      { kind: 'formula', formula: 'SORT(B1:B5)' },
      { kind: 'formula', formula: 'FILTER(B1:B5,B1:B5>1)' },
      { kind: 'formula', formula: 'XLOOKUP(1,B:B,C:C)', dynamic: false },
    ]);
    await sheet.commit();
    const plain = writer.addSheet('T');
    await plain.addRow([{ kind: 'formula', formula: 'STDEV.S(A1:A2)' }]);
    await writer.close();
    const bytes = await reading;
    const reader = await WorkbookReader.open(bytes);
    const cells = [];
    for await (const row of reader.sheet('S')!.rows())
      for (const cell of row.cells) cells.push(cell.value);
    expect(cells).toEqual([
      {
        kind: 'formula',
        formula: '_xlfn._xlws.SORT(B1:B5)',
        array: { ref: 'A1' },
        dynamic: true,
      },
      {
        kind: 'formula',
        formula: '_xlfn._xlws.FILTER(B1:B5,B1:B5>1)',
        array: { ref: 'B1' },
        dynamic: true,
      },
      { kind: 'formula', formula: '_xlfn.XLOOKUP(1,B:B,C:C)' },
    ]);
    const wb = await Workbook.read(bytes);
    expect(wb.sheets[1]!.cell('A1').formula).toBe('STDEV.S(A1:A2)');
    // A workbook without one writes no metadata part.
    const none = new WorkbookWriter();
    const noneBytes = collectStream(none.readable);
    await none.addSheet('S').addRow([{ kind: 'formula', formula: 'SUM(1)' }]);
    await none.close();
    const noMetadata = await Workbook.read(await noneBytes);
    expect(noMetadata.document.pkg.has('/xl/metadata.xml')).toBe(false);
  });
});
