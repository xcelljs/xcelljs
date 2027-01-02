import type { TableInput } from './table';
import type { Worksheet } from './worksheet';

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { NS_MAIN, NS_MAIN_STRICT } from '../codec/namespace';
import { OpcPackage } from '../opc';
import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { WriteError, XcellError, XmlError } from '../util/errors';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

/** The first bytes of a PNG, enough for its size to be read. */
function png(w: number, h: number): Uint8Array {
  const data = new Uint8Array(24);
  data.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]);
  data.set([0x49, 0x48, 0x44, 0x52], 12);
  new DataView(data.buffer).setUint32(16, w);
  new DataView(data.buffer).setUint32(20, h);
  return data;
}

const FIXTURE = new URL(
  '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
  import.meta.url,
);

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return utf8Decode(await (await OpcPackage.open(bytes)).read(name));
}

function filled(header: readonly (string | number | boolean | undefined)[]) {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  header.forEach((value, i) => {
    if (value !== undefined) ws.cell(1, i + 1).value = value;
  });
  for (let r = 2; r <= 4; r++)
    header.forEach((_, i) => (ws.cell(r, i + 1).value = r * 10 + i));
  return { wb, ws };
}

describe('tables API', () => {
  it('reads the tables of a file and keeps them untouched', async () => {
    const bytes = readFileSync(FIXTURE);
    const wb = await Workbook.read(bytes);
    expect(wb.sheets[0]!.tables).toEqual([
      {
        name: 'Sales',
        ref: 'A6:D9',
        columns: ['Region', 'Q1', 'Q2', 'Q3'],
        totals: [undefined, undefined, undefined, undefined],
        headerRow: true,
        totalsRow: false,
        autoFilter: true,
        buttons: [true, true, true, true],
        style: {
          name: 'TableStyleMedium9',
          firstColumn: false,
          lastColumn: false,
          rowStripes: true,
          columnStripes: false,
        },
      },
    ]);
    wb.sheets[0]!.cell('F1').value = 'edited';
    const out = await wb.write();
    expect(await part(out, '/xl/tables/table1.xml')).toBe(
      await part(bytes, '/xl/tables/table1.xml'),
    );
  });

  it('adds a table named after its header cells', async () => {
    const { wb, ws } = filled(['Name', 7, undefined, 'name', true, ' ', false]);
    ws.cell('A1').style = { font: { bold: true } };
    ws.cell('C1').style = { font: { italic: true } }; // a cell, but empty
    ws.addTable({ name: 'Data', ref: 'A1:G4' });
    const columns = [
      'Name',
      '7',
      'Column3',
      'name2',
      'TRUE',
      'Column6',
      'FALSE',
    ];
    expect(ws.tables[0]).toMatchObject({ name: 'Data', ref: 'A1:G4', columns });
    expect(columns.map((_, i) => ws.cell(1, i + 1).value)).toEqual(
      columns.map((value) => ({ kind: 'string', value })),
    );
    expect(ws.cell('A1').style.font?.bold).toBe(true); // styles stay
    const back = await Workbook.read(await wb.write());
    expect(back.sheet('S')!.tables[0]!.columns).toEqual(columns);
  });

  it('takes rich text headers as their text', () => {
    const { ws } = filled(['a', 'b']);
    ws.cell('B1').value = {
      kind: 'richText',
      runs: [{ text: 'x' }, { text: 'y', font: { bold: true } }],
    };
    ws.addTable({ name: 'T', ref: 'A1:B4' });
    expect(ws.tables[0]!.columns).toEqual(['a', 'xy']);
  });

  it('writes given column names to the header cells', async () => {
    const { wb, ws } = filled(['Name', 'Qty']);
    ws.addTable({
      name: 'T',
      ref: 'A1:B4',
      columns: ['Name', 'Amount'],
      style: {
        name: 'TableStyleLight9',
        columnStripes: true,
        rowStripes: false,
      },
      autoFilter: false,
    });
    expect(ws.cell('B1').value).toEqual({ kind: 'string', value: 'Amount' });
    const xml = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(xml).not.toContain('<autoFilter');
    expect(xml).toContain(
      '<tableStyleInfo name="TableStyleLight9" showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="1"/>',
    );
  });

  it('adds tables without a header row or a style', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addTable({ name: 'Plain', ref: 'A1:B1', headerRow: false, style: null });
    ws.addTable({
      name: 'Named',
      ref: 'D1:E2',
      headerRow: false,
      columns: ['x', 'y'],
      style: 'TableStyleDark11',
    });
    expect(
      ws.tables.map((t) => [t.columns, t.autoFilter, t.style?.name]),
    ).toEqual([
      [['Column1', 'Column2'], false, undefined],
      [['x', 'y'], false, 'TableStyleDark11'],
    ]);
    expect(ws.cell('A1').value).toEqual({ kind: 'empty' });
    const bytes = await wb.write();
    expect(await part(bytes, '/xl/worksheets/sheet1.xml')).toContain(
      '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts></worksheet>',
    );
    expect(
      (await OpcPackage.open(bytes)).contentTypeOf('/xl/tables/table2.xml'),
    ).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
    );
  });

  it('keeps table names and ids unique across the workbook', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    const notes = wb.sheets[1]!;
    expect(() => notes.addTable({ name: 'SALES', ref: 'C1:D3' })).toThrow(
      /taken by another table/,
    );
    // A defined name takes the name too.
    expect(() =>
      notes.addTable({ name: '_xlnm._FilterDatabase', ref: 'C1:D3' }),
    ).toThrow(/reserved/);
    // A formula cannot name a table `TRUE`: Excel writes `TRUE_` instead.
    expect(() => notes.addTable({ name: 'true', ref: 'C1:D3' })).toThrow(
      /reads as a logical value/,
    );
    notes.addTable({ name: 'Second', ref: 'C1:D3' });
    notes.addTable({ name: 'Third', ref: 'F1:G3' });
    const bytes = await wb.write();
    expect(await part(bytes, '/xl/tables/table2.xml')).toContain(
      'id="2" name="Second"',
    );
    expect(await part(bytes, '/xl/tables/table3.xml')).toContain(
      'id="3" name="Third"',
    );
    // The sheet's relationships keep their ids: new ones follow.
    const rels = await part(bytes, '/xl/worksheets/_rels/sheet2.xml.rels');
    expect(rels).toContain(
      'Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table2.xml"',
    );
  });

  it('adds to a sheet that has tables, and counts both names of a table', async () => {
    const pkg = await OpcPackage.open(readFileSync(FIXTURE));
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(xml.replace('name="Sales"', 'name="OldName"')),
    );
    const wb = await Workbook.read(await pkg.write());
    const ws = wb.sheets[0]!;
    expect(ws.tables[0]!.name).toBe('Sales');
    expect(() => ws.addTable({ name: 'oldname', ref: 'F1:G3' })).toThrow(
      /taken/,
    );
    ws.addTable({ name: 'More', ref: 'F1:G3' });
    const sheet = await part(await wb.write(), '/xl/worksheets/sheet1.xml');
    expect(sheet).toContain(
      '<tableParts count="2"><tablePart r:id="rId4"/><tablePart r:id="rId6"/></tableParts>',
    );
  });

  it('refuses defined names as table names', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.autoFilter = 'A1:B3';
    const back = await Workbook.read(await wb.write());
    // The autofilter's hidden name is a defined name.
    const names = back.document.takenTableNames();
    expect(names.has('_xlnm._filterdatabase')).toBe(true);
  });

  it('refuses tables Excel would repair or drop', () => {
    const { ws } = filled(['a', 'b', 'c']);
    ws.merge('E5:F5');
    ws.autoFilter = 'H1:I3';
    ws.addTable({ name: 'First', ref: 'A1:B4' });
    const cases: [unknown, RegExp | typeof TypeError][] = [
      [null, TypeError],
      [{ name: 'T', ref: 5 }, TypeError],
      [{ name: 'T', ref: 'nope' }, /invalid range/],
      [{ name: 'T', ref: 'C1:D1' }, /needs a row below its header row/],
      [{ name: 'T', ref: 'B4:C9' }, /overlaps table "First" \(A1:B4\)/],
      [{ name: 'T', ref: 'E4:E6' }, /overlaps the merged range E5:F5/],
      [
        { name: 'T', ref: 'I3:J4' },
        /overlaps the sheet's autofilter \(H1:I3\)/,
      ],
      [{ name: 'T', ref: 'C1:D4', columns: 'ab' }, TypeError],
      [
        { name: 'T', ref: 'C1:D4', columns: ['a'] },
        /spans 2 columns but 1 names/,
      ],
      [{ name: 'T', ref: 'C1:D4', columns: ['a', 'A'] }, /used twice/],
      [{ name: 'T', ref: 'C1:D4', headerRow: 'yes' }, TypeError],
      [{ name: 'T', ref: 'C1:D4', style: 'Fancy' }, /built-in/],
      [{ name: 'T', ref: 'C1:D4', style: 3 }, TypeError],
      [{ name: 'T', ref: 'C1:D4', style: { name: 5 } }, /built-in/],
      [{ name: 'T', ref: 'C1:D4', style: { rowStripes: 1 } }, TypeError],
      [{ name: 'T', ref: 'C1:D4', style: 'TableStyleMedium29' }, /built-in/],
    ];
    for (const [input, error] of cases)
      expect(() => ws.addTable(input as never)).toThrow(error as never);
    expect(ws.tables).toHaveLength(1);
  });

  it('refuses headers it cannot name', () => {
    const { ws } = filled(['a', 'b']);
    ws.cell('B1').value = { kind: 'formula', formula: '1+1' };
    expect(() => ws.addTable({ name: 'T', ref: 'A1:B4' })).toThrow(
      /header cell B1 holds a formula; give the column names instead/,
    );
    ws.cell('B1').setDate(new Date(Date.UTC(2026, 0, 1)), 'utc');
    expect(() => ws.addTable({ name: 'T', ref: 'A1:B4' })).toThrow(
      /holds a date/,
    );
    ws.cell('B1').value = 'a\nb';
    expect(() => ws.addTable({ name: 'T', ref: 'A1:B4' })).toThrow(
      /line break/,
    );
    expect(ws.tables).toEqual([]);
  });

  it('checks every header cell before writing any', () => {
    const { ws } = filled(['a', 'b', 'c']);
    ws.cell('B2').value = { kind: 'formula', formula: 'ROW()' };
    ws.cell('A1').value = {
      kind: 'formula',
      formula: '{1,2}',
      array: { ref: 'A1:C1' },
    } as never;
    expect(() =>
      ws.addTable({ name: 'T', ref: 'A1:C4', columns: ['x', 'y', 'z'] }),
    ).toThrow(/array formula/);
    expect(ws.cell('A1').value.kind).toBe('formula');
    expect(ws.tables).toEqual([]);
  });

  it('keeps header cells holding their column names', () => {
    const { ws } = filled(['a', 'b']);
    ws.addTable({ name: 'T', ref: 'A1:B4' });
    ws.cell('A1').value = 'a'; // unchanged
    ws.cell('A1').style = { font: { italic: true } };
    expect(() => (ws.cell('A1').value = 'z')).toThrow(
      /A1 is a table header: it must hold the column name "a"/,
    );
    expect(() => (ws.cell('B1').value = 3)).toThrow(WriteError);
    expect(() => (ws.cell('B1').value = undefined)).toThrow(/table header/);
    ws.cell('A2').value = 'data is free';
    ws.cell('C1').value = 'outside';
  });

  it('guards headers of tables read from a file without listing them first', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    expect(() => (wb.sheets[0]!.cell('B6').value = 'Quarter 1')).toThrow(
      /table header/,
    );
  });

  it('refuses merges and autofilters over tables', () => {
    const { ws } = filled(['a', 'b']);
    ws.addTable({ name: 'T', ref: 'A1:B4' });
    expect(() => ws.merge('B4:C4')).toThrow(
      /a merge over B4:C4: it overlaps table "T"/,
    );
    expect(() => (ws.autoFilter = 'A1:B4')).toThrow(
      /the autofilter over A1:B4/,
    );
    ws.merge('C4:D4');
    ws.autoFilter = 'D1:E2';
    ws.autoFilter = undefined;
  });

  it('stops at a table part whose bytes are no text it reads', async () => {
    // The document writes every part it reads back, so one it cannot
    // read it cannot keep: it says so rather than dropping the table.
    // (The streaming reader's `info()`, which only looks, leaves that
    // table out and reads the rest.)
    const pkg = await OpcPackage.open(readFileSync(FIXTURE));
    pkg.setPart('/xl/tables/table1.xml', new Uint8Array([0x3c, 0xff, 0xfe]));
    await expect(Workbook.read(await pkg.write())).rejects.toThrow(XmlError);
  });

  it('removes tables with their parts', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    const ws = wb.sheets[0]!;
    expect(ws.removeTable('missing')).toBe(false);
    expect(ws.removeTable('sales')).toBe(true);
    expect(ws.tables).toEqual([]);
    ws.cell('B6').value = 'free again';
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    expect(pkg.has('/xl/tables/table1.xml')).toBe(false);
    expect(
      utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml')),
    ).not.toContain('tableParts');
    expect(
      utf8Decode(await pkg.read('/xl/worksheets/_rels/sheet1.xml.rels')),
    ).not.toContain('/table');
    // Its override went with it; only the default for .xml is left.
    expect(pkg.contentTypeOf('/xl/tables/table1.xml')).toBe('application/xml');
    // Writing again changes nothing more.
    const again = await OpcPackage.open(await wb.write());
    expect(again.has('/xl/tables/table1.xml')).toBe(false);
  });

  it('refuses to remove a table that formulas refer to', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    const [report, notes] = wb.sheets as [Worksheet, Worksheet];
    notes.cell('A20').formula = 'SUM(XSales[Q1])+Sales2[x]'; // other names
    report.cell('F1').formula = 'SUM(sales[Q1])';
    expect(() => report.removeTable('Sales')).toThrow(
      /cannot remove table "Sales": cell Report!F1 refers to it.*#REF!/,
    );
    report.cell('F1').value = 1;
    notes.cell('A21').formula = 'COUNTA(SALES[#All])';
    expect(() => report.removeTable('Sales')).toThrow(/cell Notes!A21/);
    notes.cell('A21').value = undefined;
    // A formula inside the table (a calculated column) counts on its own.
    report.cell('D8').formula = '[@Q1]*2';
    expect(() => report.removeTable('Sales')).toThrow(/cell Report!D8/);
    report.cell('D8').value = 2;
    expect(report.removeTable('Sales')).toBe(true);
  });

  it('refuses to remove a table a defined name refers to', async () => {
    const pkg = await OpcPackage.open(readFileSync(FIXTURE));
    const xml = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        xml.replace(
          '<definedNames>',
          '<definedNames><definedName name="Total">SUM(Sales[Q1])</definedName>',
        ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    expect(() => wb.sheets[0]!.removeTable('Sales')).toThrow(
      /defined name "Total" refers to it/,
    );
  });

  it('finds references by either name of a table', async () => {
    const pkg = await OpcPackage.open(readFileSync(FIXTURE));
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(xml.replace('name="Sales"', 'name="OldName"')),
    );
    const wb = await Workbook.read(await pkg.write());
    const ws = wb.sheets[0]!;
    ws.cell('F1').formula = 'OldName[Q1]';
    expect(() => ws.removeTable('Sales')).toThrow(/cell Report!F1/);
  });

  it('adds a table where a removed one was, under a new part', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    const ws = wb.sheets[0]!;
    ws.removeTable('Sales');
    ws.addTable({ name: 'Sales', ref: 'A6:D9' });
    const pkg = await OpcPackage.open(await wb.write());
    expect(utf8Decode(await pkg.read('/xl/tables/table2.xml'))).toContain(
      'name="Sales"',
    );
    expect(pkg.has('/xl/tables/table1.xml')).toBe(false);
  });

  it('writes nothing for a table added and removed again', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({ name: 'T', ref: 'A1:B4' });
    ws.removeTable('T');
    const pkg = await OpcPackage.open(await wb.write());
    expect(
      utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml')),
    ).not.toContain('tablePart');
    expect(pkg.has('/xl/tables/table1.xml')).toBe(false);
  });

  it('does not remove a part another sheet took after a save', async () => {
    const wb = new Workbook();
    const first = wb.addSheet('First');
    const second = wb.addSheet('Second');
    second.addTable({ name: 'Old', ref: 'A1:B3' });
    await wb.write();
    second.removeTable('Old');
    await wb.write(); // table1.xml is gone from the package
    // The first sheet is written before the second one's removal comes round.
    first.addTable({ name: 'Reused', ref: 'A1:B3' });
    const pkg = await OpcPackage.open(await wb.write());
    expect(utf8Decode(await pkg.read('/xl/tables/table1.xml'))).toContain(
      'name="Reused"',
    );
    expect(
      utf8Decode(await pkg.read('/xl/worksheets/_rels/sheet1.xml.rels')),
    ).toContain('Target="../tables/table1.xml"');
    const back = await Workbook.read(await pkg.write());
    expect(back.sheet('First')!.tables.map((t) => t.name)).toEqual(['Reused']);
  });

  // Measured in Excel 16.115 (2026-11-21): turning the totals row on writes
  // `totalsRowCount="1"`, keeps the totals row out of `<autoFilter ref>`,
  // labels the first column and sums the last with SUBTOTAL(109, …).
  it('adds a totals row with labels, functions and a custom formula', async () => {
    const { wb, ws } = filled(['item', 'qty', 'price']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [
        { name: 'item', totalsLabel: 'Total' },
        { name: 'qty', totalsFunction: 'average' },
        { name: 'price', totalsFunction: 'custom', totalsFormula: 'C2+C3' },
      ],
    });
    expect(ws.cell('A5').value).toEqual({ kind: 'string', value: 'Total' });
    // No cached result: Excel works it out when it opens the file.
    expect(ws.cell('B5').value).toEqual({
      kind: 'formula',
      formula: 'SUBTOTAL(101,Sales[qty])',
    });
    expect(ws.cell('C5').formula).toBe('C2+C3');
    expect(ws.tables[0]).toMatchObject({
      ref: 'A1:C5',
      totalsRow: true,
      totals: [
        { label: 'Total' },
        { function: 'average' },
        { function: 'custom', formula: 'C2+C3' },
      ],
    });

    const bytes = await wb.write();
    const xml = await part(bytes, '/xl/tables/table1.xml');
    expect(xml).toContain('ref="A1:C5" headerRowCount="1" totalsRowCount="1"');
    expect(xml).toContain('<autoFilter ref="A1:C4"/>');
    expect(xml).toContain('name="item" totalsRowLabel="Total"');
    expect(xml).toContain('name="qty" totalsRowFunction="average"');
    expect(xml).toContain(
      '<tableColumn id="3" name="price" totalsRowFunction="custom">' +
        '<totalsRowFormula>C2+C3</totalsRowFormula></tableColumn>',
    );
    const back = (await Workbook.read(bytes)).sheets[0]!;
    expect(back.tables[0]).toEqual(ws.tables[0]);
  });

  it('writes every totals function as the SUBTOTAL Excel reads back', async () => {
    const { wb, ws } = filled(['a', 'b']);
    const codes: Record<string, number> = {
      average: 101,
      countNums: 102,
      count: 103,
      max: 104,
      min: 105,
      stdDev: 107,
      sum: 109,
      var: 110,
    };
    let row = 1;
    for (const [name, code] of Object.entries(codes)) {
      const sheet = wb.addSheet(`S${row}`);
      sheet.cell('A1').value = 'a';
      sheet.cell('A2').value = 1;
      sheet.addTable({
        name: `Totals${row}`,
        ref: 'A1:A3',
        totalsRow: true,
        columns: [{ name: 'a', totalsFunction: name as 'sum' }],
      });
      expect(sheet.cell('A3').formula).toBe(
        `SUBTOTAL(${code},Totals${row}[a])`,
      );
      row++;
    }
    expect(ws.tables).toEqual([]); // the first sheet is untouched
  });

  it('takes column objects that total nothing, and a formula alone', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Plain',
      ref: 'A1:B4',
      columns: [{ name: 'a' }, 'b'], // objects without totals are names
    });
    expect(ws.tables[0]!.totals).toEqual([undefined, undefined]);

    const other = wb.addSheet('T');
    other.cell('A1').value = 'a';
    other.cell('A2').value = 1;
    other.addTable({
      name: 'Formula',
      ref: 'A1:A3',
      totalsRow: true,
      columns: [{ name: 'a', totalsFormula: 'A2*2' }], // custom is implied
    });
    expect(other.tables[0]!.totals).toEqual([
      { function: 'custom', formula: 'A2*2' },
    ]);
    expect(other.cell('A3').formula).toBe('A2*2');

    // Without a header row the totals row still needs a data row above it.
    const bare = wb.addSheet('U');
    bare.cell('A1').value = 1;
    expect(() =>
      bare.addTable({
        name: 'Bare',
        ref: 'A1:A1',
        headerRow: false,
        totalsRow: true,
      }),
    ).toThrow(/needs a row above its totals row/);
    bare.addTable({
      name: 'Bare',
      ref: 'A1:A2',
      headerRow: false,
      totalsRow: true,
      columns: [{ name: 'a', totalsFunction: 'sum' }],
    });
    expect(bare.cell('A2').formula).toBe('SUBTOTAL(109,Bare[a])');
  });

  it('keeps what the columns total where the row is not shown', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'T',
      ref: 'A1:B4',
      totalsRow: false,
      columns: [
        { name: 'a', totalsLabel: 'All' },
        { name: 'b', totalsFunction: 'sum' },
      ],
    });
    expect(ws.cell('B5').value).toEqual({ kind: 'empty' });
    const back = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(back.tables[0]).toMatchObject({
      totalsRow: false,
      totals: [{ label: 'All' }, { function: 'sum' }],
    });
    back.setTableTotalsRow('T', true);
    expect(back.cell('A5').value).toEqual({ kind: 'string', value: 'All' });
    expect(back.cell('B5').formula).toBe('SUBTOTAL(109,T[b])');
  });

  it('leaves the totals reading the same cells once the table is gone', () => {
    const made = (columns: readonly unknown[], sheet = 'S', name = 'T') => {
      const ws = new Workbook().addSheet(sheet);
      ws.cell('A2').value = 1;
      ws.addTable({
        name,
        ref: 'A1:C4',
        totalsRow: true,
        columns: columns as never,
      });
      return ws;
    };
    const custom = (name: string, totalsFormula: string) => ({
      name,
      totalsFunction: 'custom',
      totalsFormula,
    });
    // Columns spelled the way a reference has to spell them, and a sheet
    // and a table of one name.
    const ws = made(
      [
        { name: 'a]$&', totalsFunction: 'count' },
        custom(' b', "MAX(Mine[ b],0)-SUM(Mine[[ b]],Mine[a']$&])"),
        'c',
      ],
      'Mine',
      'Mine',
    );
    expect(() => ws.removeTable('Mine')).toThrow(/Mine!B4 refers to it/);
    const fine = made(
      [
        { name: 'a]$&', totalsFunction: 'count' },
        custom(' b', "SUM(Mine[[ b]],Mine[a']$&])"),
        'c',
      ],
      'Mine',
      'Mine',
    );
    fine.removeTable('Mine');
    expect(fine.cell('A4').formula).toBe('SUBTOTAL(103,Mine!$A$2:$A$3)');
    expect(fine.cell('B4').formula).toBe('SUM(Mine!$B$2:$B$3,Mine!$A$2:$A$3)');
    const spaced = made(
      ['a', { name: 'b', totalsFunction: 'sum' }, 'c'],
      'x y',
    );
    spaced.removeTable('T');
    expect(spaced.cell('B4').formula).toBe("SUBTOTAL(109,'x y'!$B$2:$B$3)");

    const headless = new Workbook().addSheet('S');
    headless.addTable({
      name: 'T',
      ref: 'B2:B4',
      headerRow: false,
      totalsRow: true,
      columns: [{ name: 'b', totalsFunction: 'sum' }],
    });
    headless.removeTable('T');
    expect(headless.cell('B4').formula).toBe('SUBTOTAL(109,S!$B$2:$B$3)');

    // What is more than a column read whole is not worked out, and then
    // nothing of the sheet has changed.
    for (const formula of [
      'T[[#All],[b]]',
      'COUNTIF(T[b],"T[b]")',
      'ROWS(T)',
    ]) {
      const kept = made([
        { name: 'a', totalsFunction: 'sum' },
        custom('b', formula),
        'c',
      ]);
      expect(() => kept.removeTable('T')).toThrow(/S!B4 refers to it/);
      expect(kept.cell('A4').formula).toBe('SUBTOTAL(109,T[a])');
    }
    // A total that reads no table stays as it is.
    const plain = made([custom('a', 'SUM(A2:A3)'), 'b', 'c']);
    plain.removeTable('T');
    expect(plain.cell('A4').formula).toBe('SUM(A2:A3)');
  });

  it('keeps the totals cells and the part saying the same thing', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsLabel: 'Total' },
        { name: 'b', totalsFunction: 'sum' },
      ],
    });
    // Excel rewrites the part from these cells: a value we did not put there
    // leaves the two disagreeing, and Excel fixes one as it opens the file
    // (measured 2026-11-21: the workbook comes up already changed).
    expect(() => (ws.cell('A5').value = 'Other')).toThrow(
      /A5 is in the totals row of table "Sales"/,
    );
    expect(() => (ws.cell('B5').value = 42)).toThrow(WriteError);
    // Its own SUBTOTAL goes on adding up the same cells.
    expect(ws.removeTable('Sales')).toBe(true);
    expect(ws.cell('A5').value).toEqual({ kind: 'string', value: 'Total' });
    expect(ws.cell('B5').formula).toBe('SUBTOTAL(109,S!$B$2:$B$4)');
    expect(ws.cell('A4').value).toEqual({ kind: 'number', value: 40 });
    await wb.write();
  });

  it('moves a custom totals formula with the rows and columns', async () => {
    const { wb, ws } = filled(['a', 'b', 'c']);
    ws.addTable({
      name: 'T',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [
        'a',
        { name: 'b', totalsFunction: 'sum' },
        { name: 'c', totalsFormula: 'C2+C3' },
      ],
    });
    ws.insertRows(1, 1);
    expect(ws.cell('C6').formula).toBe('C3+C4');
    expect(ws.tables[0]).toMatchObject({
      ref: 'A2:C6',
      totals: [undefined, { function: 'sum' }, { formula: 'C3+C4' }],
    });
    const bytes = await wb.write();
    expect(await part(bytes, '/xl/tables/table1.xml')).toContain(
      '<totalsRowFormula>C3+C4</totalsRowFormula>',
    );
    expect((await Workbook.read(bytes)).sheets[0]!.tables[0]).toEqual(
      ws.tables[0],
    );

    // A column the formula reads goes: both sides say #REF!.
    const read = (await Workbook.read(bytes)).sheets[0]!;
    read.deleteColumns('B');
    expect(read.cell('B6').formula).toBe('B3+B4'); // the column it reads moved left
    const { wb: other, ws: sheet } = filled(['a', 'b', 'c']);
    sheet.addTable({
      name: 'U',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [
        'a',
        { name: 'b', totalsFunction: 'sum' },
        { name: 'c', totalsFormula: 'SUBTOTAL(109,U[b])*2' },
      ],
    });
    const file = (await Workbook.read(await other.write())).sheets[0]!;
    file.deleteColumns('B');
    expect(file.cell('B5').formula).toBe('SUBTOTAL(109,#REF!)*2');
    expect(file.tables[0]!.totals).toEqual([
      undefined,
      { function: 'custom', formula: 'SUBTOTAL(109,#REF!)*2' },
    ]);
  });

  it('writes a structured reference to a column name with a space', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'unit price';
    ws.cell('A2').value = 2;
    ws.cell('A3').value = 3;
    ws.addTable({
      name: 'P',
      ref: 'A1:A4',
      totalsRow: true,
      columns: [{ name: 'unit price', totalsFunction: 'sum' }],
    });
    // Excel reads it (measured 2026-11-21: the totals cell shows 5).
    expect(ws.cell('A4').formula).toBe('SUBTOTAL(109,P[unit price])');
    await wb.write();
  });

  it('escapes a column name in a totals formula as Excel does', async () => {
    const names = ['#Totals', 'a]b', "a'b", 'a@b', 'a[b', ' a '];
    const { wb, ws } = filled(names);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:F5',
      totalsRow: true,
      columns: names.map((name) => ({ name, totalsFunction: 'sum' as const })),
    });
    // Measured in Excel 16.115 (2026-11-22): `'` escapes [, ], #, ' and @,
    // and a name with a leading or trailing space stands in brackets of its own.
    expect(names.map((_, i) => ws.cell(5, i + 1).formula)).toEqual([
      "SUBTOTAL(109,Sales['#Totals])",
      "SUBTOTAL(109,Sales[a']b])",
      "SUBTOTAL(109,Sales[a''b])",
      "SUBTOTAL(109,Sales[a'@b])",
      "SUBTOTAL(109,Sales[a'[b])",
      'SUBTOTAL(109,Sales[[ a ]])',
    ]);
    // The part keeps the names themselves, as Excel does.
    const bytes = await wb.write();
    const read = (await Workbook.read(bytes)).sheets[0]!;
    expect(read.tables[0]!.columns).toEqual(names);
    // The escapes are read back: a reference to a deleted column goes.
    read.deleteColumns('B');
    expect(read.cell('B5').formula).toBe("SUBTOTAL(109,Sales[a''b])");
    expect(read.cell('A5').formula).toBe("SUBTOTAL(109,Sales['#Totals])");
  });

  it("makes a new table's custom total #REF! on both sides", async () => {
    const { wb, ws } = filled(['a', 'b', 'c']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: ['a', 'b', { name: 'c', totalsFormula: 'SUM(Sales[b])' }],
    });
    // The table has not been written yet: its part is its model.
    ws.deleteColumns('B');
    expect(ws.cell('B5').formula).toBe('SUM(#REF!)');
    const read = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(read.tables[0]!.totals).toEqual([
      undefined,
      { function: 'custom', formula: 'SUM(#REF!)' },
    ]);
    expect(read.cell('B5').formula).toBe('SUM(#REF!)');
  });

  it('leaves a new table alone where no total reads a deleted column', () => {
    const { wb, ws } = filled(['a', 'b', 'c']);
    ws.cell('B5').style = { font: { bold: true } };
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsFunction: 'sum' },
        'b',
        { name: 'c', totalsFormula: 'SUM(1)' },
      ],
    });
    // Clearing a cell of a column that totals nothing changes nothing, and
    // neither does clearing one away from the totals row.
    ws.cell('B5').clear();
    ws.cell('B2').clear();
    // The total of a deleted column goes with it; the others stay as they are.
    wb.sheet('S')!.deleteColumns('C');
    expect(ws.tables[0]!.totals).toEqual([{ function: 'sum' }, undefined]);
    ws.deleteColumns('B');
    expect(ws.cell('A5').formula).toBe('SUBTOTAL(109,Sales[a])');
  });

  it('leaves the cells beside a totals row alone', () => {
    const { ws } = filled([undefined, 'a', 'b', undefined]);
    ws.cell('A5').style = { font: { bold: true } };
    ws.cell('D5').style = { font: { bold: true } };
    ws.addTable({
      name: 'Sales',
      ref: 'B1:C5',
      totalsRow: true,
      columns: [{ name: 'a', totalsFunction: 'sum' }, 'b'],
    });
    ws.cell('A5').clear();
    ws.cell('D5').clear();
    expect(ws.tables[0]!.totals).toEqual([{ function: 'sum' }, undefined]);
  });

  it("makes a copied table's custom total #REF! too", async () => {
    const { wb, ws } = filled(['a', 'b', 'c']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: ['a', 'b', { name: 'c', totalsFormula: 'SUM(Sales[b])' }],
    });
    // The copy is a table of its own, written from the model like a new one.
    const copy = wb.copySheet('S');
    expect(copy.cell('C5').formula).toBe('SUM(Sales3[b])');
    copy.deleteColumns('B');
    expect(copy.cell('B5').formula).toBe('SUM(#REF!)');
    const read = (await Workbook.read(await wb.write())).sheet('S (2)')!;
    expect(read.tables[0]!.totals![1]!.formula).toBe('SUM(#REF!)');
  });

  it('stores a custom total as Excel stores the formula', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [
        'a',
        { name: 'b', totalsFormula: '=XLOOKUP(1,Sales[a],Sales[b])' },
      ],
    });
    // The cell and the part hold the same text, prefixed as Excel stores it.
    const read = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(read.tables[0]!.totals![1]!.formula).toBe(
      '_xlfn.XLOOKUP(1,Sales[a],Sales[b])',
    );
    expect(read.cell('B5').formula).toBe('XLOOKUP(1,Sales[a],Sales[b])');
  });

  it('takes the total off a column whose totals cell is cleared', async () => {
    const { wb, ws } = filled(['a', 'b', 'c']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsLabel: 'Total' },
        { name: 'b', totalsFunction: 'sum' },
        { name: 'c', totalsFormula: 'SUM(Sales[b])' },
      ],
    });
    // Excel sets such a column to `none` (measured 2026-11-22), so the cell
    // and the part agree.
    ws.cell('B5').clear();
    expect(ws.tables[0]!.totals).toEqual([
      { label: 'Total' },
      undefined,
      { function: 'custom', formula: 'SUM(Sales[b])' },
    ]);
    const bytes = await wb.write();
    expect(await part(bytes, '/xl/tables/table1.xml')).toContain(
      '<tableColumn id="2" name="b"/>',
    );
    // The same for a table read from a file, whose part is rewritten.
    const file = await Workbook.read(bytes);
    const read = file.sheets[0]!;
    read.cell('C5').value = null;
    read.cell('A5').clear();
    expect(read.tables[0]!.totals).toEqual([undefined, undefined, undefined]);
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    // The totals row stays; no column totals anything any more.
    expect(again).toContain('totalsRowCount="1"');
    expect(again).not.toContain('totalsRowFormula');
    expect(again).not.toContain('totalsRowLabel');
    expect(again).toContain('<tableColumn id="3" name="c"/>');
  });

  it('keeps what else a column holds when its total goes', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: ['a', { name: 'b', totalsFunction: 'sum' }],
    });
    // A column of a file may hold more than its total.
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableColumn id="2" name="b" totalsRowFunction="sum"/>',
          '<tableColumn id="2" name="b" totalsRowFunction="sum">' +
            '<calculatedColumnFormula>Sales[[#This Row],[a]]*2</calculatedColumnFormula>' +
            '</tableColumn>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheets[0]!.cell('B5').clear();
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    expect(again).toContain(
      '<tableColumn id="2" name="b"><calculatedColumnFormula>' +
        'Sales[[#This Row],[a]]*2</calculatedColumnFormula></tableColumn>',
    );
  });

  it('clears a total written under a prefix bound on its list', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: ['a', { name: 'b', totalsFormula: 'B2+B3' }],
    });
    // A part may bind the main namespace to a prefix anywhere above the
    // element, and name its elements with it.
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml
          .replace('<tableColumns ', `<tableColumns xmlns:m="${NS_MAIN}" `)
          .replace('<totalsRowFormula>', '<m:totalsRowFormula>')
          .replace('</totalsRowFormula>', '</m:totalsRowFormula>'),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.tables[0]!.totals![1]).toEqual({
      function: 'custom',
      formula: 'B2+B3',
    });
    read.cell('B5').clear();
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    expect(again).not.toContain('totalsRowFormula');
    const back = await Workbook.read(await file.write());
    expect(back.sheets[0]!.tables[0]!.totals![1]).toBeUndefined();
  });

  it('keeps a comment beside a total that goes', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: ['a', { name: 'b', totalsFunction: 'sum' }],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableColumn id="2" name="b" totalsRowFunction="sum"/>',
          '<tableColumn id="2" name="b" totalsRowFunction="sum">' +
            '<!-- kept --></tableColumn>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheets[0]!.cell('B5').clear();
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    expect(again).toContain(
      '<tableColumn id="2" name="b"><!-- kept --></tableColumn>',
    );
  });

  it('clears a total whose formulas have moved since the file was read', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: ['a', { name: 'b', totalsFormula: 'B2+B3' }],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<totalsRowFormula>',
          '<calculatedColumnFormula>A2+1</calculatedColumnFormula>' +
            '<totalsRowFormula>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    // Both formulas of the column move; then its totals cell is cleared.
    read.insertRows(1);
    expect(read.cell('B6').formula).toBe('B3+B4');
    read.cell('B6').clear();
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    expect(again).toContain(
      '<tableColumn id="2" name="b"><calculatedColumnFormula>' +
        'A3+1</calculatedColumnFormula></tableColumn>',
    );
    expect(again).not.toContain('totalsRowFormula');
    expect(
      (await Workbook.read(await file.write())).sheets[0]!.tables[0]!.totals,
    ).toEqual([undefined, undefined]);
  });

  it('puts a totals row on cells that hold only a style', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.cell('A5').style = { font: { bold: true } };
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [{ name: 'a', totalsLabel: 'Total' }, 'b'],
    });
    expect(ws.cell('A5').value).toEqual({ kind: 'string', value: 'Total' });
    expect(ws.cell('A5').style.font?.bold).toBe(true);
    await wb.write();
  });

  it('changes no cell when a totals row is refused', () => {
    const { ws } = filled(['a', 'b']);
    const before = ws.cell('A1').value;
    expect(() =>
      ws.addTable({
        name: 'Sales',
        ref: 'A1:B5',
        totalsRow: true,
        columns: [{ name: 'renamed', totalsLabel: 'bad\u0001label' }, 'b'],
      }),
    ).toThrow(/U\+0001/);
    expect(() =>
      ws.addTable({
        name: 'Sales',
        ref: 'A1:B5',
        totalsRow: true,
        columns: [{ name: 'a', totalsFormula: 'SUM(\u0001)' }, 'b'],
      }),
    ).toThrow(/U\+0001/);
    expect(() =>
      ws.addTable({
        name: 'Sales',
        ref: 'A1:B5',
        totalsRow: true,
        columns: [
          { name: 'a', totalsLabel: 'T', totalsFormula: 'SUM(1)' },
          'b',
        ],
      }),
    ).toThrow(/both a totals label and a totals formula/);
    expect(ws.cell('A1').value).toEqual(before);
    expect(ws.cell('A5').value).toEqual({ kind: 'empty' });
    expect(ws.tables).toEqual([]);
  });

  it('refuses a totals row it cannot write as Excel does', async () => {
    const { ws } = filled(['a', 'b']);
    const add = (input: Record<string, unknown>) => () =>
      ws.addTable({ name: 'T', ref: 'A1:B4', ...input } as never);
    // A totals row with no data row above it.
    expect(() =>
      ws.addTable({ name: 'T', ref: 'A1:B2', totalsRow: true }),
    ).toThrow(/needs a row above its totals row/);
    expect(
      add({ columns: [{ name: 'a', totalsFunction: 'sum' }, 'b'] }),
    ).toThrow(/the table has no totals row/);
    expect(
      add({
        totalsRow: true,
        columns: [{ name: 'a', totalsLabel: 'T', totalsFunction: 'sum' }, 'b'],
      }),
    ).toThrow(/both a totals label and a totals function/);
    expect(
      add({
        totalsRow: true,
        columns: [{ name: 'a', totalsFunction: 'custom' }, 'b'],
      }),
    ).toThrow(/needs a totalsFormula/);
    expect(
      add({
        totalsRow: true,
        columns: [
          { name: 'a', totalsFunction: 'sum', totalsFormula: 'A2' },
          'b',
        ],
      }),
    ).toThrow(/only a custom total writes/);
    expect(
      add({
        totalsRow: true,
        columns: [{ name: 'a', totalsFunction: 'median' }, 'b'],
      }),
    ).toThrow(/unknown totals function/);
    // A name every object inherits is not a function Excel knows: the
    // list is read by its own keys, not by what it is built on.
    for (const named of ['toString', 'constructor', 'valueOf'])
      expect(
        add({
          totalsRow: true,
          columns: [{ name: 'a', totalsFunction: named }, 'b'],
        }),
      ).toThrow(/unknown totals function/);
    // A formula of nothing is not one, however it is spelled.
    for (const blank of ['', '=', '   ', ' = '])
      expect(
        add({
          totalsRow: true,
          columns: [{ name: 'a', totalsFormula: blank }, 'b'],
        }),
      ).toThrow(/a totalsFormula of nothing/);
    expect(
      add({ totalsRow: true, columns: [{ name: 'a', totalsLabel: 1 }, 'b'] }),
    ).toThrow(TypeError);
    expect(add({ columns: [{ title: 'a' }, 'b'] })).toThrow(/needs a name/);
    expect(add({ columns: [null, 'b'] })).toThrow(
      /a column must be a name or an object/,
    );
    // The cells of the totals row must be free.
    const { ws: other } = filled(['a', 'b']);
    other.cell('A5').value = 'taken';
    expect(() =>
      other.addTable({ name: 'T', ref: 'A1:B5', totalsRow: true }),
    ).toThrow(/the totals cell A5 is not empty/);
  });

  it('writes the same tables when saved twice', async () => {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({ name: 'T', ref: 'A1:B4' });
    const first = await wb.write();
    const second = await wb.write();
    expect(await part(second, '/xl/worksheets/_rels/sheet1.xml.rels')).toBe(
      await part(first, '/xl/worksheets/_rels/sheet1.xml.rels'),
    );
  });
});

describe('streamed tables', () => {
  async function stream(
    build: (writer: WorkbookWriter) => Promise<void>,
  ): Promise<Workbook> {
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      build(writer).then(() => writer.close()),
    ]);
    return Workbook.read(bytes);
  }

  it('writes a totals row of its own', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({
        name: 'T',
        ref: 'A1:C4',
        totalsRow: true,
        columns: [
          { name: 'a', totalsLabel: 'Total' },
          { name: 'b', totalsFunction: 'sum' },
          { name: 'c', totalsFormula: 'COUNTIF(T[a],">0")' },
        ],
      });
      await ws.addRow(['a', 'b', 'c']);
      await ws.addRow([1, 10, 100]);
      await ws.addRow([2, 20, 200]);
      // The totals row is written at the commit, as a header row is.
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('A4').value).toEqual({ kind: 'string', value: 'Total' });
    expect(ws.cell('B4').formula).toBe('SUBTOTAL(109,T[b])');
    expect(ws.cell('C4').formula).toBe('COUNTIF(T[a],">0")');
    expect(ws.tables[0]!.ref).toBe('A1:C4');
    expect(ws.tables[0]!.totalsRow).toBe(true);
  });

  it('puts the totals row before a row that comes after it', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({
        name: 'T',
        ref: 'A1:B4',
        totalsRow: true,
        columns: ['a', { name: 'b', totalsFunction: 'count' }],
      });
      await ws.addRow(['a', 'b']);
      await ws.addRow([1, 10]);
      await ws.addRow([2, 20]);
      // A row of its own below the table: the totals row goes first, and
      // a row written without a number lands under it.
      await ws.addRow(['below']);
      await ws.addRow(['lower']);
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('B4').formula).toBe('SUBTOTAL(103,T[b])');
    expect(ws.cell('A4').value).toEqual({ kind: 'empty' });
    expect(ws.cell('A5').text).toBe('below');
    expect(ws.cell('A6').text).toBe('lower');
  });

  it('refuses a cell of its own in the totals row', async () => {
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({
        name: 'T',
        ref: 'A1:B4',
        totalsRow: true,
        columns: ['a', { name: 'b', totalsFunction: 'sum' }],
      });
      await ws.addRow(['a', 'b']);
      await ws.addRow([1, 10]);
      await ws.addRow([2, 20]);
      await expect(ws.addRow([undefined, 99], { row: 4 })).rejects.toThrow(
        /B4 is in the totals row of table "T"/,
      );
      // A cell beside the table is fine, and the totals cell is written.
      await ws.addRow([undefined, undefined, 'note'], { row: 4 });
    });
  });

  it('keeps the whole totals row for the table, totals or not', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      // Nothing in this one totals anything: the row is still the
      // table's, and Excel reads it from the part.
      ws.addTable({
        name: 'T',
        ref: 'A1:B4',
        totalsRow: true,
        columns: ['a', 'b'],
      });
      await ws.addRow(['a', 'b']);
      await ws.addRow([1, 10]);
      await ws.addRow([2, 20]);
      await expect(ws.addRow(['x'], { row: 4 })).rejects.toThrow(
        /A4 is in the totals row of table "T"/,
      );
      // A row without a number goes below it, and the empty totals row
      // is written first.
      await ws.addRow(['below']);
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('A4').value).toEqual({ kind: 'empty' });
    expect(ws.cell('A5').text).toBe('below');
    expect(ws.tables[0]!.ref).toBe('A1:B4');
  });

  it('refuses an array formula over a cell it has to write', async () => {
    // The table is there first: the row bringing the array is refused,
    // and the sheet goes on without it.
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({
        name: 'T',
        ref: 'A1:B4',
        totalsRow: true,
        columns: ['a', { name: 'b', totalsFunction: 'sum' }],
      });
      await ws.addRow(['a', 'b']);
      await ws.addRow([1, 10]);
      await expect(
        ws.addRow([
          2,
          { kind: 'formula', formula: 'A2:A3*2', array: { ref: 'B3:B4' } },
        ]),
      ).rejects.toThrow(/array formula over B3:B4 covers B4/);
      await ws.addRow([2, 20]);
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('B3').value).toEqual({ kind: 'number', value: 20 });
    expect(ws.cell('B4').formula).toBe('SUBTOTAL(109,T[b])');

    // An array formula in the row the writer fills is the same, even
    // when its own cell is outside the table.
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({
        name: 'T',
        ref: 'B1:C5',
        totalsRow: true,
        columns: ['a', { name: 'b', totalsFunction: 'sum' }],
      });
      await ws.addRow([undefined, 'a', 'b']);
      // Beside the table, over rows it does not write: fine.
      await ws.addRow([
        { kind: 'formula', formula: 'B1*2', array: { ref: 'A2:A3' } },
        1,
        10,
      ]);
      await ws.addRow([undefined, 2, 20]);
      await expect(
        ws.addRow(
          [{ kind: 'formula', formula: 'A1*2', array: { ref: 'A5:B5' } }],
          { row: 5 },
        ),
      ).rejects.toThrow(/array formula over A5:B5 covers B5/);
      // In the totals row but left of the table's columns: fine.
      await ws.addRow(
        [{ kind: 'formula', formula: 'B1*2', array: { ref: 'A5:A5' } }],
        { row: 5 },
      );
      await ws.commit();
    });

    // The array formula first: the table that would write over it is
    // refused instead.
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await ws.addRow([
        1,
        { kind: 'formula', formula: 'A1*2', array: { ref: 'B1:B2' } },
      ]);
      expect(() =>
        ws.addTable({
          name: 'T',
          ref: 'A1:B2',
          headerRow: false,
          totalsRow: true,
          columns: ['a', { name: 'b', totalsFunction: 'sum' }],
        }),
      ).toThrow(/array formula over B1:B2 covers B2/);
      expect(() =>
        ws.addTable({ name: 'U', ref: 'A2:B3', columns: ['a', 'b'] }),
      ).toThrow(/array formula over B1:B2 covers B2/);
    });
  });

  it('gives two rows written at once two row numbers', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({
        name: 'T',
        ref: 'A1:B2',
        headerRow: false,
        totalsRow: true,
        columns: ['a', { name: 'b', totalsFunction: 'sum' }],
      });
      await ws.addRow([1, 10]);
      // The first writes the totals row on its way; the second must not
      // take the row number it is already writing.
      await Promise.all([ws.addRow(['first']), ws.addRow(['second'])]);
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('B2').formula).toBe('SUBTOTAL(109,T[b])');
    expect(ws.cell('A3').text).toBe('first');
    expect(ws.cell('A4').text).toBe('second');
  });

  it('refuses a table whose totals row is already written', async () => {
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await ws.addRow([1], { row: 4 });
      expect(() =>
        ws.addTable({
          name: 'T',
          ref: 'A1:B4',
          headerRow: false,
          totalsRow: true,
          columns: ['a', 'b'],
        }),
      ).toThrow(/add it before its totals row \(4\) is written/);
    });
  });

  it('takes a header given as string values', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({ name: 'T', ref: 'A1:B3', columns: ['Name', 'Qty'] });
      await ws.addRow([
        { kind: 'string', value: 'Name' },
        {
          value: { kind: 'string', value: 'Qty' },
          style: { font: { bold: true } },
        },
      ]);
      await ws.addRow(['a', 1]);
      // Another kind of value is data: the header goes first.
      ws.addTable({ name: 'U', ref: 'D3:D5', columns: ['n'] });
      await ws.addRow([
        undefined,
        undefined,
        undefined,
        { kind: 'number', value: 1 },
      ]);
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('D3').text).toBe('n');
    expect(ws.cell('D4').text).toBe('1');
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: 'Name' });
    // Not pushed down by a header row written first.
    expect(ws.cell('A2').value).toEqual({ kind: 'string', value: 'a' });
    expect(ws.cell('A3').value).toEqual({ kind: 'empty' });
  });

  it('leaves due header rows unwritten when a row is refused', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({ name: 'T', ref: 'A2:B5', columns: ['a', 'b'] });
      await expect(ws.addRow([Infinity], { row: 5 })).rejects.toThrow();
      await expect(ws.addRow([Infinity])).rejects.toThrow();
      // Nothing was written: row 1 can still come first.
      await ws.addRow(['title'], { row: 1 });
      await ws.addRow([1, 2], { row: 3 });
    });
    const ws = wb.sheets[0]!;
    expect(ws.cell('A1').text).toBe('title');
    expect(ws.cell('A2').text).toBe('a');
    expect(ws.cell('A3').text).toBe('1');
  });

  it('writes header rows with the names', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await ws.addRow(['title']);
      ws.addTable({
        name: 'Data',
        ref: 'A3:C6',
        columns: ['Name', 'Qty', 'Price'],
      });
      ws.addTable({
        name: 'Side',
        ref: 'E3:F4',
        columns: ['x', 'y'],
        style: null,
      });
      await ws.addRow([undefined, 'Qty', undefined, undefined, 'x'], {
        row: 3,
      });
      await ws.addRow(['a', 1, 2]);
      ws.addTable({ name: 'Below', ref: 'A8:B9', columns: ['p', 'q'] });
      ws.addTable({ name: 'Mid', ref: 'C10:D11', columns: ['r', 's'] });
      ws.addTable({ name: 'Last', ref: 'D20:E21', columns: ['m', 'n'] });
      ws.addTable({ name: 'Final', ref: 'A25:A26', columns: ['f'] });
      await ws.addRow(['after'], { row: 12 }); // writes row 8 first
      ws.addTable({ name: 'Bare', ref: 'H1:H2', headerRow: false });
      await ws.commit(); // writes row 20
      const next = writer.addSheet('T');
      expect(() =>
        next.addTable({ name: 'data', ref: 'A1:B2', columns: ['a', 'b'] }),
      ).toThrow(/taken/);
      next.addTable({ name: 'Other', ref: 'A1:B2', columns: ['a', 'b'] });
    });
    const ws = wb.sheet('S')!;
    expect(ws.tables.map((t) => `${t.name}@${t.ref}`)).toEqual([
      'Data@A3:C6',
      'Side@E3:F4',
      'Below@A8:B9',
      'Mid@C10:D11',
      'Last@D20:E21',
      'Final@A25:A26',
      'Bare@H1:H2',
    ]);
    const text = (a: string) => ws.cell(a).value;
    expect([text('A3'), text('B3'), text('C3'), text('F3')]).toEqual(
      ['Name', 'Qty', 'Price', 'y'].map((value) => ({ kind: 'string', value })),
    );
    expect(text('A8')).toEqual({ kind: 'string', value: 'p' });
    expect(text('A12')).toEqual({ kind: 'string', value: 'after' });
    expect(text('E20')).toEqual({ kind: 'string', value: 'n' });
    expect(wb.sheet('T')!.cell('B1').value).toEqual({
      kind: 'string',
      value: 'b',
    });
  });

  it('puts unnumbered rows below a header row that is due', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({ name: 'T', ref: 'A1:B3', columns: ['Name', 'Qty'] });
      await ws.addRow(['a', 1]);
      await ws.addRow(['b', 2]);
    });
    const ws = wb.sheet('S')!;
    expect(['A1', 'A2', 'B3'].map((a) => ws.cell(a).value)).toEqual([
      { kind: 'string', value: 'Name' },
      { kind: 'string', value: 'a' },
      { kind: 'number', value: 2 },
    ]);
  });

  it('takes an unnumbered row that gives the names as the header row', async () => {
    const wb = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.addTable({ name: 'T', ref: 'B1:C3', columns: ['Name', 'Qty'] });
      await ws.addRow([
        'note',
        'Name',
        { value: 'Qty', style: { font: { bold: true } } },
      ]);
      await ws.addRow([undefined, 'a', 1]);
      ws.addTable({ name: 'U', ref: 'B5:C6', columns: ['x', 'y'] });
      await ws.addRow([undefined, undefined, undefined], { row: 4 });
      await ws.addRow([]); // no names given: not the header row
      ws.addTable({ name: 'V', ref: 'B8:C9', columns: ['p', 'q'] });
      await ws.addRow([], { row: 7 });
      await ws.addRow([undefined, 'p', 'other']); // a different value: data
    });
    const ws = wb.sheet('S')!;
    expect(
      ['A1', 'B1', 'B2', 'B5', 'B6', 'B8', 'C9'].map((a) => ws.cell(a).value),
    ).toEqual([
      { kind: 'string', value: 'note' },
      { kind: 'string', value: 'Name' },
      { kind: 'string', value: 'a' },
      { kind: 'string', value: 'x' },
      { kind: 'empty' },
      { kind: 'string', value: 'p' },
      { kind: 'string', value: 'other' },
    ]);
    expect(ws.cell('C1').style.font?.bold).toBe(true);
  });

  it('refuses what it cannot write', async () => {
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await ws.addRow(['x']);
      expect(() =>
        ws.addTable({ name: 'T', ref: 'A1:B3', columns: ['a', 'b'] }),
      ).toThrow(/add it before its header row \(1\) is written/);
      expect(() => ws.addTable({ name: 'T', ref: 'A2:B3' })).toThrow(
        /give the column names/,
      );
      // A totals row is the table's last, and this one is already out.
      expect(() =>
        ws.addTable({
          name: 'T',
          ref: 'A1:B1',
          headerRow: false,
          totalsRow: true,
          columns: ['a', 'b'],
        }),
      ).toThrow(/needs a row above its totals row/);
      ws.addTable({ name: 'T', ref: 'A3:B4', columns: ['a', 'b'] });
      await expect(ws.addRow(['a', 'nope'], { row: 3 })).rejects.toThrow(
        /B3 is a table header: it must hold the column name "b"/,
      );
      await expect(ws.addRow([1], { row: 3 })).rejects.toThrow(XcellError);
      expect(() => ws.merge('A4:B4')).toThrow(/overlaps table "T"/);
      ws.merge('D4:E4');
      expect(() =>
        ws.addTable({ name: 'U', ref: 'D3:E5', columns: ['c', 'd'] }),
      ).toThrow(/merged range D4:E4/);
    });
  });
});

describe('renaming a table column', () => {
  /** A table whose columns are read by its own totals and another sheet. */
  function named() {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsFunction: 'sum' },
        { name: 'b', totalsFormula: 'SUM(Sales[a])*2' },
      ],
    });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Sales[a])';
    other.cell('A2').formula = 'SUM(Sales[[#Totals],[a]])';
    other.cell('A3').formula = 'SUM(Sales[[a]:[b]])';
    // Left alone: a string, a name reached through text and another table.
    other.cell('B1').value = 'Sales[a]';
    other.cell('B2').formula = 'INDIRECT("Sales[a]")';
    other.cell('B3').formula = 'SUM([1]!Sales[a])';
    return { wb, ws, other };
  }

  it('renames a column and every reference to it', async () => {
    const { wb, ws, other } = named();
    expect(ws.renameTableColumn('sales', 'A', 'qty')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['qty', 'b']);
    // The header cell says the new name, as Excel writes it.
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: 'qty' });
    expect(ws.cell('A5').formula).toBe('SUBTOTAL(109,Sales[qty])');
    expect(ws.cell('B5').formula).toBe('SUM(Sales[qty])*2');
    expect(ws.tables[0]!.totals[1]).toEqual({
      function: 'custom',
      formula: 'SUM(Sales[qty])*2',
    });
    expect(other.cell('A1').formula).toBe('SUM(Sales[qty])');
    expect(other.cell('A2').formula).toBe('SUM(Sales[[#Totals],[qty]])');
    expect(other.cell('A3').formula).toBe('SUM(Sales[[qty]:[b]])');
    expect(other.cell('B1').value).toEqual({
      kind: 'string',
      value: 'Sales[a]',
    });
    expect(other.cell('B2').formula).toBe('INDIRECT("Sales[a]")');
    expect(other.cell('B3').formula).toBe('SUM([1]!Sales[a])');
    const xml = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(xml).toContain('<tableColumn id="1" name="qty"');
    expect(xml).toContain('<totalsRowFormula>SUM(Sales[qty])*2<');
  });

  it('says beforehand what a rename would be turned down for', () => {
    const { ws, other } = named();
    // Nothing stands in the way of these.
    expect(ws.whyTableRenameIsStuck('Sales', 'Takings')).toBeUndefined();
    expect(ws.whyTableColumnsAreStuck('Sales', ['qty', 'b'])).toBeUndefined();
    // The same names it already has are no rename at all.
    expect(ws.whyTableColumnsAreStuck('Sales', ['a', 'b'])).toBeUndefined();
    // And these are what the renames themselves would say.
    expect(ws.whyTableRenameIsStuck('Sales', 'A1')).toMatch(
      /reads as a cell reference/,
    );
    expect(ws.whyTableColumnsAreStuck('Sales', ['b', 'b'])).toMatch(
      /used twice/,
    );
    other.addTable({ name: 'Taken', ref: 'D1:E2' });
    expect(ws.whyTableRenameIsStuck('Sales', 'Taken')).toMatch(
      /another table or defined name is called that/,
    );
    // A table this sheet has not got has nothing in its way either.
    expect(ws.whyTableRenameIsStuck('Nope', 'Takings')).toBeUndefined();
    expect(ws.whyTableColumnsAreStuck('Nope', ['q'])).toBeUndefined();
    // Nothing was changed by the asking.
    expect(ws.tables[0]!.name).toBe('Sales');
    expect(ws.tables[0]!.columns).toEqual(['a', 'b']);
  });

  it('says when there is no such table or column', async () => {
    const { ws } = named();
    expect(ws.renameTableColumn('Nope', 'a', 'q')).toBe(false);
    expect(ws.renameTableColumn('Sales', 'zz', 'q')).toBe(false);
    expect(ws.tables[0]!.columns).toEqual(['a', 'b']);
  });

  it('writes the same bytes when the name does not change', async () => {
    const { wb, ws } = named();
    const before = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(ws.renameTableColumn('Sales', 'a', 'a')).toBe(true);
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toBe(before);
    // Only the case changes: the part says it the new way.
    expect(ws.renameTableColumn('Sales', 'a', 'A')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['A', 'b']);
  });

  it('refuses a name it cannot use, changing nothing', async () => {
    const { wb, ws, other } = named();
    const before = await part(await wb.write(), '/xl/tables/table1.xml');
    for (const name of ['B', '  ', 'x'.repeat(256), 'x\u0001'])
      expect(() => ws.renameTableColumn('Sales', 'a', name)).toThrow();
    expect(ws.tables[0]!.columns).toEqual(['a', 'b']);
    expect(other.cell('A1').formula).toBe('SUM(Sales[a])');
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toBe(before);
  });

  it('renames a column of a table read from a file', async () => {
    const { wb } = named();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<totalsRowFormula>',
          '<calculatedColumnFormula>Sales[[#This Row],[a]]*2' +
            '</calculatedColumnFormula><totalsRowFormula>',
        ),
      ),
    );
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="SalesA">' +
            'SUM(Sales[a])</definedName></definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    // Renaming the other one keeps the first: the part is read again.
    expect(read.renameTableColumn('Sales', 'b', 'price')).toBe(true);
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    expect(again).toContain('<tableColumn id="1" name="qty"');
    expect(again).toContain('<tableColumn id="2" name="price"');
    expect(again).toContain(
      '<calculatedColumnFormula>Sales[[#This Row],[qty]]*2',
    );
    expect(await part(await file.write(), '/xl/workbook.xml')).toContain(
      '<definedName name="SalesA">SUM(Sales[qty])</definedName>',
    );
    // A row edit after it writes the new names, not the ones it read.
    read.insertRows(3);
    const moved = await part(await file.write(), '/xl/tables/table1.xml');
    expect(moved).toContain('name="qty"');
    expect(moved).toContain('name="price"');
  });

  it('gives a shared formula its own text before renaming it', async () => {
    const { wb } = named();
    const pkg = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      new TextEncoder().encode(
        sheet.replace(
          '</sheetData>',
          // A shared formula naming no column is left shared.
          '<row r="7"><c r="A7"><f t="shared" ref="A7" si="1">B7+1</f></c></row>' +
            '<row r="8"><c r="A8"><f t="shared" ref="A8:A9" si="0">' +
            'SUM(Sales[a])+1</f></c></row>' +
            '<row r="9"><c r="A9"><f t="shared" si="0"/></c></row></sheetData>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    const other = file.sheets[1]!;
    expect(other.cell('A8').formula).toBe('SUM(Sales[qty])+1');
    expect(other.cell('A9').formula).toBe('SUM(Sales[qty])+1');
  });

  it('leaves the tables beside it alone', async () => {
    function pair(reads: string) {
      const { wb, ws } = named();
      ws.cell('D1').value = 'q';
      for (let r = 2; r <= 4; r++) ws.cell(r, 4).value = r;
      ws.addTable({
        name: 'Buys',
        ref: 'D1:D5',
        totalsRow: true,
        columns: [{ name: 'q', totalsFormula: reads }],
      });
      return { wb, ws };
    }
    // A table whose own total names its own column is left as it is.
    const own = pair('SUM(Buys[q])');
    expect(own.ws.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    expect(own.ws.cell('D5').formula).toBe('SUM(Buys[q])');
    expect(own.ws.tables.map((t) => t.columns.join())).toEqual(['qty,b', 'q']);

    // Read back from a file, a table whose total reads the renamed column
    // follows it, and keeps its own name.
    const reads = pair('SUM(Sales[a])');
    const pkg = await OpcPackage.open(await reads.wb.write());
    // A table part xcelljs cannot read is kept as it is.
    pkg.setPart(
      '/xl/tables/table2.xml',
      new TextEncoder().encode('<table ref="bad"/>'),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    expect(await part(await file.write(), '/xl/tables/table2.xml')).toBe(
      '<table ref="bad"/>',
    );

    const both = pair('SUM(Sales[a])');
    const file2 = await Workbook.read(await both.wb.write());
    const sheet = file2.sheets[0]!;
    expect(sheet.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    const parts = await file2.write();
    expect(await part(parts, '/xl/tables/table2.xml')).toContain(
      '<totalsRowFormula>SUM(Sales[qty])</totalsRowFormula>',
    );
    expect(await part(parts, '/xl/tables/table2.xml')).toContain('name="q"');
  });

  it('leaves a column whose name only differs by its spaces', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'a';
    ws.cell('B1').value = ' a ';
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({ name: 'Sales', ref: 'A1:B4' });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Sales[a])';
    // A space at either end is part of the name: another column.
    other.cell('A2').formula = 'SUM(Sales[[ a ]])';
    other.cell('A3').formula = 'SUM(Sales[ a ])';
    expect(ws.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['qty', ' a ']);
    expect(other.cell('A1').formula).toBe('SUM(Sales[qty])');
    expect(other.cell('A2').formula).toBe('SUM(Sales[[ a ]])');
    expect(other.cell('A3').formula).toBe('SUM(Sales[ a ])');
    // The one with the spaces is renamed on its own, in both spellings;
    // a reference keeps the brackets it was written with.
    expect(ws.renameTableColumn('Sales', ' a ', 'rate')).toBe(true);
    expect(other.cell('A2').formula).toBe('SUM(Sales[[rate]])');
    expect(other.cell('A3').formula).toBe('SUM(Sales[rate])');
  });

  it('keeps another table out of it when a name attribute clashes', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'a';
    ws.cell('C1').value = 'a';
    for (let r = 2; r <= 4; r++) {
      ws.cell(r, 1).value = r;
      ws.cell(r, 3).value = r;
    }
    ws.addTable({ name: 'Sales', ref: 'A1:A4' });
    ws.addTable({ name: 'Buys', ref: 'C1:C4' });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Buys[a])';
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    // The first table's `name` attribute says what the second is called;
    // only `displayName` is what a formula names.
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(xml.replace('name="Sales"', 'name="Buys"')),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    expect(read.tables.map((t) => t.columns.join())).toEqual(['qty', 'a']);
    expect(read.cell('A1').value).toEqual({ kind: 'string', value: 'qty' });
    expect(read.cell('C1').value).toEqual({ kind: 'string', value: 'a' });
    expect(file.sheets[1]!.cell('A1').formula).toBe('SUM(Buys[a])');
    expect(await part(await file.write(), '/xl/tables/table2.xml')).toContain(
      'name="a"',
    );
  });

  it('renames a column of a table with no header row', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let r = 1; r <= 3; r++) ws.cell(r, 1).value = r;
    ws.addTable({ name: 'Plain', ref: 'A1:A3', headerRow: false });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Plain[Column1])';
    expect(ws.renameTableColumn('Plain', 'Column1', 'qty')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['qty']);
    // There is no header cell to write: the first row is data.
    expect(ws.cell('A1').value).toEqual({ kind: 'number', value: 1 });
    expect(other.cell('A1').formula).toBe('SUM(Plain[qty])');
  });

  it('refuses what cannot follow the rename', async () => {
    const { wb } = named();
    const held = await (async () => {
      const pkg = await OpcPackage.open(await wb.write());
      const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
      pkg.setPart(
        '/xl/tables/table1.xml',
        new TextEncoder().encode(
          xml.replace('<totalsRowFormula>', '<totalsRowFormula><x/>'),
        ),
      );
      return await Workbook.read(await pkg.write());
    })();
    expect(() =>
      held.sheets[0]!.renameTableColumn('Sales', 'a', 'qty'),
    ).toThrow(/does not model/);
    expect(held.sheets[0]!.tables[0]!.columns).toEqual(['a', 'b']);
    for (const [partName, text, type] of [
      [
        '/xl/pivotCache/pivotCacheDefinition1.xml',
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource>' +
          '<worksheetSource name="Sales"/></cacheSource></pivotCacheDefinition>',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
      ],
      [
        '/xl/charts/chart1.xml',
        '<c:chartSpace xmlns:c="urn:c"><c:f>Other!Sales[a]</c:f></c:chartSpace>',
        'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
      ],
    ] as const) {
      const pkg = await OpcPackage.open(await named().wb.write());
      pkg.setPart(partName, new TextEncoder().encode(text), type);
      const file = await Workbook.read(await pkg.write());
      expect(() =>
        file.sheets[0]!.renameTableColumn('Sales', 'a', 'qty'),
      ).toThrow(/pivot table or chart/);
    }
  });
});

describe('resizing a table', () => {
  /** A sheet with a table over A1:B4, data below it and a header cell at C1. */
  function sized() {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 6; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.cell('C1').value = 'c';
    ws.addTable({ name: 'Sales', ref: 'A1:B4' });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Sales[b])';
    return { wb, ws, other };
  }

  it('takes in rows, and lets rows go with their values', async () => {
    const { wb, ws } = sized();
    expect(ws.resizeTable('sales', 'A1:B6')).toBe(true);
    expect(ws.tables[0]!.ref).toBe('A1:B6');
    const grown = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(grown).toContain('ref="A1:B6"');
    expect(grown).toContain('<autoFilter ref="A1:B6"/>');
    expect(ws.resizeTable('Sales', 'A1:B3')).toBe(true);
    expect(ws.tables[0]!.ref).toBe('A1:B3');
    // The cells it let go say what they said.
    expect(ws.cell('A4').value).toEqual({ kind: 'number', value: 41 });
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toContain(
      '<autoFilter ref="A1:B3"/>',
    );
  });

  it('names a column it takes in after its header cell', async () => {
    const { wb, ws } = sized();
    expect(ws.resizeTable('Sales', 'A1:D4')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['a', 'b', 'c', 'Column1']);
    // The cell that said `c` still says it; the empty one is written.
    expect(ws.cell('C1').value).toEqual({ kind: 'string', value: 'c' });
    expect(ws.cell('D1').value).toEqual({ kind: 'string', value: 'Column1' });
    const xml = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(xml).toContain('<tableColumns count="4">');
    expect(xml).toContain('<tableColumn id="4" name="Column1"/>');
  });

  it('breaks what reads a column it takes off', async () => {
    const { wb, ws, other } = sized();
    const pkg = await OpcPackage.open(await wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="SalesB">' +
            'SUM(Sales[b])</definedName></definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:A4')).toBe(true);
    expect(await part(await file.write(), '/xl/workbook.xml')).toContain(
      '<definedName name="SalesB">SUM(#REF!)</definedName>',
    );
    expect(ws.resizeTable('Sales', 'A1:A4')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['a']);
    expect(other.cell('A1').formula).toBe('SUM(#REF!)');
    // The cells stay, header text and all.
    expect(ws.cell('B1').value).toEqual({ kind: 'string', value: 'b' });
    expect(ws.cell('B2').value).toEqual({ kind: 'number', value: 22 });
  });

  it('says when there is no table by that name', async () => {
    const { ws } = sized();
    expect(ws.resizeTable('Nope', 'A1:B6')).toBe(false);
    expect(ws.tables[0]!.ref).toBe('A1:B4');
  });

  it('refuses a range that cannot be the table', async () => {
    const { wb, ws } = sized();
    const same = ws.tables[0]!.ref;
    // Excel refuses a resize that moves the header row or does not overlap.
    expect(() => ws.resizeTable('Sales', 'A2:B6')).toThrow(/top-left/);
    expect(() => ws.resizeTable('Sales', 'B1:C4')).toThrow(/top-left/);
    expect(() => ws.resizeTable('Sales', 'A1:B1')).toThrow(/below the header/);
    expect(() => ws.resizeTable('Sales', 'nope')).toThrow(/invalid range/);
    expect(() => ws.resizeTable('Sales', 4 as unknown as string)).toThrow(
      TypeError,
    );
    ws.addTable({ name: 'Buys', ref: 'E1:E3' });
    expect(() => ws.resizeTable('Sales', 'A1:E4')).toThrow(/overlaps table/);
    ws.merge('A8:B8');
    expect(() => ws.resizeTable('Sales', 'A1:B8')).toThrow(/merged range/);
    expect(ws.tables[0]!.ref).toBe(same);
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toContain(
      `ref="${same}"`,
    );
  });

  it('reads a header cell of any kind it can name a column with', async () => {
    const { ws } = sized();
    ws.cell('C1').value = {
      kind: 'richText',
      runs: [{ text: 'ri' }, { text: 'ch' }],
    };
    ws.cell('D1').value = 12.5;
    ws.cell('E1').value = true;
    ws.cell('G1').value = false;
    ws.cell('F1').value = 'rich';
    expect(ws.resizeTable('Sales', 'A1:G4')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual([
      'a',
      'b',
      'rich',
      '12.5',
      'TRUE',
      // A repeat is numbered, as Excel numbers one.
      'rich2',
      'FALSE',
    ]);
    // The cell that said `rich` already is left as it is.
    expect(ws.cell('F1').value).toEqual({ kind: 'string', value: 'rich2' });
  });

  it('names columns it takes in where the header row says nothing', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let r = 1; r <= 3; r++) ws.cell(r, 1).value = r;
    // Without a header row there is no cell to read or to write.
    ws.addTable({ name: 'Plain', ref: 'A1:A3', headerRow: false });
    ws.cell('B1').value = 'kept';
    expect(ws.resizeTable('Plain', 'A1:B3')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['Column1', 'Column2']);
    expect(ws.cell('B1').value).toEqual({ kind: 'string', value: 'kept' });

    const { ws: other } = sized();
    // A column already called `Column1`, and a header cell saying nothing.
    expect(other.resizeTable('Sales', 'A1:D4')).toBe(true);
    other.cell('E1').value = '  ';
    expect(other.resizeTable('Sales', 'A1:E4')).toBe(true);
    expect(other.tables[0]!.columns).toEqual([
      'a',
      'b',
      'c',
      'Column1',
      'Column2',
    ]);
  });

  it('takes a column off that a total of a column it keeps reads', async () => {
    function totalled() {
      const wb = new Workbook();
      const ws = wb.addSheet('S');
      ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
      for (let r = 2; r <= 4; r++)
        for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
      ws.addTable({
        name: 'Sales',
        ref: 'A1:B5',
        totalsRow: true,
        columns: [{ name: 'a', totalsFormula: 'SUM(Sales[b])' }, 'b'],
      });
      const other = wb.addSheet('Other');
      other.cell('A1').formula = 'SUM(Sales[b])';
      return { wb, ws, other };
    }
    const { ws, other } = totalled();
    expect(ws.resizeTable('Sales', 'A1:A5')).toBe(true);
    expect(ws.tables[0]!.ref).toBe('A1:A5');
    expect(ws.tables[0]!.totals[0]).toEqual({
      function: 'custom',
      formula: 'SUM(#REF!)',
    });
    expect(ws.cell('A5').formula).toBe('SUM(#REF!)');
    expect(other.cell('A1').formula).toBe('SUM(#REF!)');
    // The same table read back from a file.
    const written = await totalled().wb.write();
    const file = await Workbook.read(written);
    const read = file.sheets[0]!;
    expect(read.resizeTable('Sales', 'A1:A5')).toBe(true);
    const cut = await part(await file.write(), '/xl/tables/table1.xml');
    expect(cut).toContain('ref="A1:A5"');
    expect(cut).toContain('<totalsRowFormula>SUM(#REF!)</totalsRowFormula>');
    expect(read.cell('A5').formula).toBe('SUM(#REF!)');
  });

  it('takes a sort state inside the filter with it', async () => {
    const { file, ws } = await read((xml) =>
      xml.replace(
        '<autoFilter ref="A1:B4"/>',
        '<autoFilter ref="A1:B4"><sortState ref="A2:B4">' +
          '<sortCondition ref="B2:B4"/></sortState></autoFilter>',
      ),
    );
    expect(ws.resizeTable('Sales', 'A1:B6')).toBe(true);
    const grown = await part(await file.write(), '/xl/tables/table1.xml');
    expect(grown).toContain('<autoFilter ref="A1:B6">');
    expect(grown).toContain('<sortState ref="A2:B6">');
    expect(grown).toContain('<sortCondition ref="B2:B6"/>');
    // Taking a column in stretches the sort state, not the condition.
    expect(ws.resizeTable('Sales', 'A1:C6')).toBe(true);
    const wider = await part(await file.write(), '/xl/tables/table1.xml');
    expect(wider).toContain('<sortState ref="A2:C6">');
    expect(wider).toContain('<sortCondition ref="B2:B6"/>');
    // The column that sort reads cannot go either.
    expect(() => ws.resizeTable('Sales', 'A1:A6')).toThrow(/sorted by/);
    expect(ws.tables[0]!.ref).toBe('A1:C6');
  });

  it('takes a sort state on the first column off with the rows', async () => {
    const { file, ws } = await read((xml) =>
      xml.replace(
        '<autoFilter ref="A1:B4"/>',
        '<autoFilter ref="A1:B4"><sortState ref="A2:B4">' +
          '<sortCondition ref="A2:A4"/></sortState></autoFilter>',
      ),
    );
    // Its column stays, so letting columns go only narrows it.
    expect(ws.resizeTable('Sales', 'A1:A6')).toBe(true);
    const cut = await part(await file.write(), '/xl/tables/table1.xml');
    expect(cut).toContain('<sortState ref="A2:A6">');
    expect(cut).toContain('<sortCondition ref="A2:A6"/>');
  });

  it('refuses to leave a sort state with nothing to sort', async () => {
    const { ws } = await read((xml) =>
      xml.replace(
        '<autoFilter ref="A1:B4"/>',
        // A sort over the last data row alone: xcelljs would write the
        // whole sort state away, so the rows it reads cannot go.
        '<autoFilter ref="A1:B4"/><sortState ref="A4:B4">' +
          '<sortCondition ref="B4:B4"/></sortState>',
      ),
    );
    expect(() => ws.resizeTable('Sales', 'A1:B3')).toThrow(
      /the rows it is sorted by/,
    );
    expect(ws.tables[0]!.ref).toBe('A1:B4');
  });

  it('takes columns off without touching a table of the same name', async () => {
    async function clash() {
      const wb = new Workbook();
      const ws = wb.addSheet('S');
      ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
      ws.cell('D1').value = 'b';
      for (let r = 2; r <= 4; r++) {
        ws.cell(r, 1).value = r;
        ws.cell(r, 2).value = r;
        ws.cell(r, 4).value = r;
      }
      ws.addTable({ name: 'Sales', ref: 'A1:B4' });
      ws.addTable({ name: 'Buys', ref: 'D1:D4' });
      wb.addSheet('Other').cell('A1').formula = 'SUM(Buys[b])';
      const pkg = await OpcPackage.open(await wb.write());
      const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
      // Sales says `Buys` where the part says its internal name; only
      // `displayName` is what a formula calls a table by.
      pkg.setPart(
        '/xl/tables/table1.xml',
        new TextEncoder().encode(xml.replace('name="Sales"', 'name="Buys"')),
      );
      const file = await Workbook.read(await pkg.write());
      return { ws: file.sheets[0]!, other: file.sheets[1]! };
    }
    const shrunk = await clash();
    shrunk.ws.resizeTable('Sales', 'A1:A4');
    expect(shrunk.other.cell('A1').formula).toBe('SUM(Buys[b])');
    const deleted = await clash();
    deleted.ws.deleteColumns('B');
    expect(deleted.other.cell('A1').formula).toBe('SUM(Buys[b])');
  });

  it('refuses a totals cell that is not empty', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [{ name: 'a', totalsFunction: 'sum' }, 'b'],
    });
    ws.cell('C5').value = 99;
    expect(() => ws.resizeTable('Sales', 'A1:C5')).toThrow(/is not empty/);
    expect(ws.tables[0]!.ref).toBe('A1:B5');
  });

  it('refuses a column a chart reads', async () => {
    const { wb } = sized();
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/charts/chart1.xml',
      new TextEncoder().encode(
        '<c:chartSpace xmlns:c="urn:c"><c:f>Other!Sales[b]</c:f></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:A4')).toThrow(
      /pivot table or chart/,
    );
  });

  it('refuses a header cell it cannot read as a name', async () => {
    const { ws } = sized();
    ws.cell('C1').formula = 'A1';
    expect(() => ws.resizeTable('Sales', 'A1:C4')).toThrow(/holds a formula/);
    expect(ws.tables[0]!.ref).toBe('A1:B4');
  });

  /**
   * A read table over A1:B4 whose `b` is a calculated column, with the two
   * rows below it empty there: what a resize taking them in fills.
   */
  async function calculated(
    body: string,
    attributes = '',
    rows: (row: number) => string = () => 'Sales[[#This Row],[a]]*2',
  ) {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let row = 2; row <= 4; row++) {
      ws.cell(row, 1).value = row;
      ws.cell(row, 2).formula = rows(row);
    }
    ws.cell('A5').value = 5;
    ws.cell('A6').value = 6;
    ws.addTable({ name: 'Sales', ref: 'A1:B4' });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableColumn id="2" name="b"/>',
          `<tableColumn id="2" name="b"><calculatedColumnFormula${attributes}>` +
            `${body}</calculatedColumnFormula></tableColumn>`,
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    return { file, ws: file.sheets[0]! };
  }

  it('fills a calculated column into the rows it takes in', async () => {
    const { file, ws } = await calculated('Sales[[#This Row],[a]]*2');
    expect(ws.resizeTable('Sales', 'A1:B6')).toBe(true);
    // Excel fills them with the column formula (measured 2026-11-22).
    for (const cell of ['B5', 'B6'])
      expect(ws.cell(cell).formula).toBe('Sales[[#This Row],[a]]*2');
    // The part says what it said: the formula is the first data row's.
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      '<calculatedColumnFormula>Sales[[#This Row],[a]]*2',
    );
  });

  it('gives each new row the formula as that row reads it', async () => {
    const { ws } = await calculated('A2*2', '', (row) => `A${row}*2`);
    expect(ws.resizeTable('Sales', 'A1:B6')).toBe(true);
    // Excel moved `A2*2` down a row at a time (measured 2026-11-22).
    expect(ws.cell('B5').formula).toBe('A5*2');
    expect(ws.cell('B6').formula).toBe('A6*2');
  });

  it('leaves a cell that already says something, and a column it takes in', async () => {
    const { ws } = await calculated('Sales[[#This Row],[a]]*2');
    ws.cell('B6').value = 99;
    ws.cell('C5').value = 'kept';
    expect(ws.resizeTable('Sales', 'A1:C6')).toBe(true);
    expect(ws.cell('B5').formula).toBe('Sales[[#This Row],[a]]*2');
    // Excel left the cell that said something (measured 2026-11-22).
    expect(ws.cell('B6').value).toEqual({ kind: 'number', value: 99 });
    // A column it takes in totals nothing and calculates nothing.
    expect(ws.cell('C5').value).toEqual({ kind: 'string', value: 'kept' });
    expect(ws.cell('C6').value).toEqual({ kind: 'empty' });
  });

  it('fills the column as it reads now, not as the part was read', async () => {
    const { ws } = await calculated('Sales[[#This Row],[a]]*2');
    expect(ws.renameTableColumn('Sales', 'a', 'qty')).toBe(true);
    expect(ws.resizeTable('Sales', 'A1:B6')).toBe(true);
    expect(ws.cell('B5').formula).toBe('Sales[[#This Row],[qty]]*2');
  });

  it('fills nothing for a calculated column it takes off', async () => {
    const { ws } = await calculated('Sales[[#This Row],[a]]*2');
    // `b` is the calculated column, and this takes it off the table.
    expect(ws.resizeTable('Sales', 'A1:A6')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['a']);
    expect(ws.cell('B5').value).toEqual({ kind: 'empty' });
  });

  it('fills a column with what taking another off left of its formula', async () => {
    // `b` reads `c`, and this takes `c` off while taking in two rows.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b', 'c'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let row = 2; row <= 4; row++) {
      ws.cell(row, 1).value = row;
      ws.cell(row, 2).formula = 'Sales[[#This Row],[c]]*2';
      ws.cell(row, 3).value = row * 10;
    }
    ws.addTable({ name: 'Sales', ref: 'A1:C4' });
    ws.cell('A5').value = 5;
    ws.cell('A6').value = 6;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableColumn id="2" name="b"/>',
          '<tableColumn id="2" name="b"><calculatedColumnFormula>' +
            'Sales[[#This Row],[c]]*2</calculatedColumnFormula></tableColumn>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.resizeTable('Sales', 'A1:B6')).toBe(true);
    // The rows it takes in read what the rows it had read: Excel gave
    // both `#REF!*2` in the same resize (measured 2026-11-22).
    for (const cell of ['B2', 'B5', 'B6'])
      expect(read.cell(cell).formula).toBe('#REF!*2');
  });

  it('counts the rows of a headerless table from its first', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 3; row++) {
      ws.cell(row, 1).value = row;
      ws.cell(row, 2).formula = `A${row}*2`;
    }
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B3',
      headerRow: false,
      columns: ['a', 'b'],
    });
    ws.cell('A4').value = 4;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableColumn id="2" name="b"/>',
          '<tableColumn id="2" name="b">' +
            '<calculatedColumnFormula>A1*2</calculatedColumnFormula>' +
            '</tableColumn>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.resizeTable('Sales', 'A1:B4')).toBe(true);
    // Its first data row is row 1, so the fourth reads three rows down.
    expect(read.cell('B4').formula).toBe('A4*2');
  });

  it('fills #REF! where the formula falls off the sheet', async () => {
    const { ws } = await calculated('A1048575+1', '', () => 'A1048575+1');
    expect(ws.resizeTable('Sales', 'A1:B6')).toBe(true);
    // The third row down reads past the last row. Excel wrote `#REF!+1`
    // there too (measured 2026-11-22), as an ordinary row move does.
    expect(ws.cell('B5').formula).toBe('#REF!+1');
    expect(ws.cell('B6').formula).toBe('#REF!+1');
  });

  it('refuses a calculated column it cannot write as one cell formula', async () => {
    const extras = await calculated('Sales[<x/>a]');
    expect(() => extras.ws.resizeTable('Sales', 'A1:B6')).toThrow(/elements/);
    expect(extras.ws.tables[0]!.ref).toBe('A1:B4');
    const array = await calculated('Sales[[#This Row],[a]]*2', ' array="1"');
    expect(() => array.ws.resizeTable('Sales', 'A1:B6')).toThrow(
      /array formula/,
    );
    expect(array.ws.tables[0]!.ref).toBe('A1:B4');
  });

  it('refuses to fill a cell inside an array formula', async () => {
    const { ws } = await calculated('Sales[[#This Row],[a]]*2');
    // B5 is the anchor, which the fill leaves alone; B6 is inside it.
    ws.cell('B5').value = {
      kind: 'formula',
      formula: 'A5*2',
      array: { ref: 'B5:B6' },
    };
    expect(() => ws.resizeTable('Sales', 'A1:B6')).toThrow(/only its anchor/);
    expect(ws.tables[0]!.ref).toBe('A1:B4');
  });

  /** The sized workbook, written and read back, with its part patched. */
  async function read(patch: (xml: string) => string) {
    const { wb } = sized();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart('/xl/tables/table1.xml', new TextEncoder().encode(patch(xml)));
    const file = await Workbook.read(await pkg.write());
    return { file, ws: file.sheets[0]!, other: file.sheets[1]! };
  }

  it('takes the filter and the sort state with it', async () => {
    const { file, ws } = await read((xml) =>
      xml.replace(
        '<autoFilter ref="A1:B4"/>',
        '<autoFilter ref="A1:B4"><filterColumn colId="1">' +
          '<filters><filter val="22"/></filters></filterColumn></autoFilter>' +
          '<sortState ref="A2:B4"><sortCondition ref="B2:B4"/>' +
          // One that says no range, and one that stops short of the
          // last data row: neither is at the edge that moves.
          '<sortCondition/><sortCondition ref="A2:A3"/></sortState>',
      ),
    );
    expect(ws.resizeTable('Sales', 'A1:B6')).toBe(true);
    const grown = await part(await file.write(), '/xl/tables/table1.xml');
    expect(grown).toContain('<autoFilter ref="A1:B6">');
    expect(grown).toContain('<filterColumn colId="1">');
    expect(grown).toContain('<sortState ref="A2:B6">');
    expect(grown).toContain('<sortCondition ref="B2:B6"/>');
    expect(grown).toContain('<sortCondition/>');
    expect(grown).toContain('<sortCondition ref="A2:A3"/>');
    // Taking a column in leaves the filtered and sorted column where it is.
    expect(ws.resizeTable('Sales', 'A1:C6')).toBe(true);
    const wider = await part(await file.write(), '/xl/tables/table1.xml');
    expect(wider).toContain('<autoFilter ref="A1:C6">');
    expect(wider).toContain('<filterColumn colId="1">');
    expect(wider).toContain('<sortState ref="A2:C6">');
    expect(wider).toContain('<sortCondition ref="B2:B6"/>');
    // A column the sort reads cannot go.
    expect(() => ws.resizeTable('Sales', 'A1:A6')).toThrow(/sorted by/);
    expect(ws.tables[0]!.ref).toBe('A1:C6');
  });

  it('takes a filtered column off with its column', async () => {
    const { file, ws } = await read((xml) =>
      xml.replace(
        '<autoFilter ref="A1:B4"/>',
        '<autoFilter ref="A1:B4"><filterColumn colId="1">' +
          '<filters><filter val="22"/></filters></filterColumn></autoFilter>',
      ),
    );
    expect(ws.resizeTable('Sales', 'A1:A4')).toBe(true);
    const cut = await part(await file.write(), '/xl/tables/table1.xml');
    // The filter the column had goes with it.
    expect(cut).toContain('<autoFilter ref="A1:A4"></autoFilter>');
    expect(cut).toContain('<tableColumns count="1">');
  });

  it('takes columns off a read part beside its totals row', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      autoFilter: false,
      columns: [
        { name: 'a', totalsFunction: 'sum' },
        { name: 'b', totalsFunction: 'count' },
      ],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    // A sort state with a condition that says no range of its own.
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableColumns',
          '<sortState ref="A2:B4"><sortCondition/></sortState><tableColumns',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.resizeTable('Sales', 'A1:A5')).toBe(true);
    expect(read.tables[0]!.columns).toEqual(['a']);
    expect(read.tables[0]!.totals).toEqual([{ function: 'sum' }]);
    const cut = await part(await file.write(), '/xl/tables/table1.xml');
    expect(cut).toContain('ref="A1:A5"');
    expect(cut).toContain('<tableColumns count="1">');
    expect(cut).toContain('<sortState ref="A2:A4">');
    // The totals cell stays where it is and reads #REF!, as Excel leaves
    // it (measured 2026-11-22); the one it kept says what it said.
    expect(read.cell('B5').formula).toBe('SUBTOTAL(103,#REF!)');
    expect(read.cell('A5').formula).toBe('SUBTOTAL(109,Sales[a])');
  });

  it('refuses what a read part cannot follow yet', async () => {
    const calc = await read((xml) =>
      xml.replace(
        '<tableColumn id="2" name="b"/>',
        '<tableColumn id="2" name="b"><calculatedColumnFormula>' +
          'Sales[[#This Row],[a]]*2</calculatedColumnFormula></tableColumn>',
      ),
    );
    // Letting rows go leaves it alone.
    expect(calc.ws.resizeTable('Sales', 'A1:B3')).toBe(true);
    expect(
      await part(await calc.file.write(), '/xl/tables/table1.xml'),
    ).toContain('<calculatedColumnFormula>');
    const query = await read((xml) =>
      xml.replace('<table ', '<table tableType="queryTable" '),
    );
    expect(() => query.ws.resizeTable('Sales', 'A1:B6')).toThrow(/query/);
    const ext = await read((xml) =>
      xml.replace(
        '<autoFilter ref="A1:B4"/>',
        '<autoFilter ref="A1:B4"><extLst><ext uri="x"/></extLst></autoFilter>',
      ),
    );
    expect(() => ext.ws.resizeTable('Sales', 'A1:B6')).toThrow(/extensions/);
    const short = await read((xml) =>
      xml.replace('<tableColumn id="2" name="b"/>', ''),
    );
    expect(() => short.ws.resizeTable('Sales', 'A1:B6')).toThrow(
      /one column per cell/,
    );
  });

  it('refuses a column a pivot cache or a formula it cannot rewrite reads', async () => {
    const { wb } = sized();
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/pivotCache/pivotCacheDefinition1.xml',
      new TextEncoder().encode(
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource>' +
          '<worksheetSource name="Sales"/></cacheSource></pivotCacheDefinition>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:A4')).toThrow(
      /pivot table or chart/,
    );
    // Taking in a column asks nothing of the cache.
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:C4')).toBe(true);
    const held = await read((xml) =>
      xml.replace(
        '<tableColumn id="1" name="a"/>',
        '<tableColumn id="1" name="a"><calculatedColumnFormula>' +
          'SUM(Sales[b])<x/></calculatedColumnFormula></tableColumn>',
      ),
    );
    expect(() => held.ws.resizeTable('Sales', 'A1:A4')).toThrow(
      /does not model/,
    );
    expect(held.ws.tables[0]!.ref).toBe('A1:B4');
  });

  it('keeps every cell of the totals row for the table', () => {
    const { ws } = totalled();
    // Column `a` only labels the row; its cell is the table's all the same.
    expect(() => (ws.cell('A5').value = 'x')).toThrow(
      /A5 is in the totals row of table "Sales"/,
    );
  });

  it('widens a table beside its totals row', async () => {
    const { ws } = totalled();
    expect(ws.resizeTable('Sales', 'A1:C5')).toBe(true);
    expect(ws.tables[0]!.columns).toEqual(['a', 'b', 'Column1']);
    // A column it takes in totals nothing, as Excel writes it.
    expect(ws.tables[0]!.totals[2]).toBeUndefined();
    expect(ws.cell('B5').formula).toBe('SUBTOTAL(109,Sales[b])');
    expect(ws.cell('C5').value).toEqual({ kind: 'empty' });
  });

  /** A table with a totals row over A1:B5: header, data 2-4, totals 5. */
  function totalled() {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let row = 2; row <= 4; row++) {
      ws.cell(row, 1).value = row;
      ws.cell(row, 2).value = row * 10;
    }
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsLabel: 'Total' },
        { name: 'b', totalsFunction: 'sum' },
      ],
    });
    // Below the table, where a grown one takes the cells in.
    ws.cell('A6').value = 6;
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'S!B5';
    other.cell('A2').formula = 'SUM(S!B2:B5)';
    other.cell('A3').formula = 'S!A6';
    return { wb, ws, other };
  }

  it('takes its totals row to the new last row', async () => {
    const { wb, ws } = totalled();
    expect(ws.resizeTable('Sales', 'A1:B7')).toBe(true);
    expect(ws.tables[0]!.ref).toBe('A1:B7');
    // Excel takes the totals row to the new last row and the cells
    // between one row the other way (measured 2026-11-23).
    expect(ws.cell('A7').value).toEqual({ kind: 'string', value: 'Total' });
    expect(ws.cell('B7').formula).toBe('SUBTOTAL(109,Sales[b])');
    expect(ws.cell('A5').value).toEqual({ kind: 'number', value: 6 });
    expect(ws.cell('A6').value).toEqual({ kind: 'empty' });
    const grown = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(grown).toContain('ref="A1:B7"');
    // The filter ends on the last data row, before the totals row.
    expect(grown).toContain('<autoFilter ref="A1:B6"/>');
  });

  it('lets a data row out below the totals row when it shrinks', async () => {
    const { ws, other } = totalled();
    expect(ws.resizeTable('Sales', 'A1:B4')).toBe(true);
    expect(ws.tables[0]!.ref).toBe('A1:B4');
    expect(ws.cell('A4').value).toEqual({ kind: 'string', value: 'Total' });
    // The data row it let go keeps its values, below the table.
    expect(ws.cell('A5').value).toEqual({ kind: 'number', value: 4 });
    expect(ws.cell('B5').value).toEqual({ kind: 'number', value: 40 });
    expect(other.cell('A1').formula).toBe('S!B4');
  });

  it('points what read the moved cells at their new places', async () => {
    const { wb, ws, other } = totalled();
    expect(ws.resizeTable('Sales', 'A1:B7')).toBe(true);
    expect(other.cell('A1').formula).toBe('S!B7');
    // A range end on a moved cell follows it, as Excel left it.
    expect(other.cell('A2').formula).toBe('SUM(S!B2:B7)');
    expect(other.cell('A3').formula).toBe('S!A5');
    expect(await part(await wb.write(), '/xl/worksheets/sheet2.xml')).toContain(
      '<f>S!B7</f>',
    );
  });

  it('points a defined name at the moved cells too', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="Last">' +
            'S!$B$5</definedName></definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toBe(true);
    expect(await part(await file.write(), '/xl/workbook.xml')).toContain(
      '<definedName name="Last">S!$B$7</definedName>',
    );
  });

  it('fills a calculated column into the rows a totals row leaves', async () => {
    const { file, ws } = await totalledPart((xml) =>
      xml.replace(
        '<tableColumn id="2" name="b" totalsRowFunction="sum"/>',
        '<tableColumn id="2" name="b" totalsRowFunction="sum">' +
          '<calculatedColumnFormula>A2*3</calculatedColumnFormula>' +
          '</tableColumn>',
      ),
    );
    expect(ws.resizeTable('Sales', 'A1:B7')).toBe(true);
    // The rows the totals row left behind are data rows now, and the
    // column fills them as each row reads it (measured 2026-11-23).
    expect(ws.cell('B5').formula).toBe('A5*3');
    expect(ws.cell('B6').formula).toBe('A6*3');
    expect(ws.cell('B7').formula).toBe('SUBTOTAL(109,Sales[b])');
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      '<calculatedColumnFormula>A2*3</calculatedColumnFormula>',
    );
  });

  /** {@link totalled} written, patched and read back. */
  async function totalledPart(patch: (xml: string) => string) {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart('/xl/tables/table1.xml', new TextEncoder().encode(patch(xml)));
    const file = await Workbook.read(await pkg.write());
    return { file, ws: file.sheets[0]!, other: file.sheets[1]! };
  }

  it('refuses to move a totals row and change the width at once', () => {
    const { ws } = totalled();
    expect(() => ws.resizeTable('Sales', 'A1:C7')).toThrow(/width at once/);
    expect(ws.tables[0]!.ref).toBe('A1:B5');
    // A totals row needs a data row above it.
    expect(() => ws.resizeTable('Sales', 'A1:B2')).toThrow(/no data row/);
  });

  it('refuses a totals row move the cells cannot follow', async () => {
    for (const [reason, set] of [
      [
        /array formula/,
        (ws: Worksheet) =>
          (ws.cell('A6').value = {
            kind: 'formula',
            formula: 'B2',
            array: { ref: 'A6:A7' },
          }),
      ],
      [
        /the link over/,
        (ws: Worksheet) => (ws.cell('A6').hyperlink = 'https://x/'),
      ],
      [/holds a note/, (ws: Worksheet) => (ws.cell('D3').note = 'hi')],
    ] as const) {
      const { ws } = totalled();
      set(ws);
      expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(reason);
      expect(ws.tables[0]!.ref).toBe('A1:B5');
    }
  });

  it('moves the totals row past what it does not touch', () => {
    const { ws, other } = totalled();
    // None of these meets the cells the move takes elsewhere (A5:B7).
    ws.merge('D1:D2');
    ws.cell('D4').value = {
      kind: 'formula',
      formula: 'A2',
      array: { ref: 'D4:D4' },
    };
    ws.cell('D3').hyperlink = 'https://x/';
    // Its one formula reads nothing the move takes elsewhere, and it has
    // no second one.
    ws.addDataValidation('D1', {
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    });
    other.addConditionalFormat('B1', {
      type: 'expression',
      formula: 'S!B2>0',
      style: { font: { bold: true } },
    });
    expect(ws.resizeTable('Sales', 'A1:B7')).toBe(true);
    expect(ws.cell('A7').value).toEqual({ kind: 'string', value: 'Total' });
  });

  it('gives each cell of a shared formula its own before moving it', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        xml
          // It reads a column outside the table, so its text never
          // changes: only the cells holding it move.
          .replace(
            '<c r="B2"><v>20</v></c>',
            '<c r="B2"><f t="shared" ref="B2:B4" si="0">C2*2</f></c>',
          )
          .replace(
            '<c r="B3"><v>30</v></c>',
            '<c r="B3"><f t="shared" si="0"/></c>',
          )
          .replace(
            '<c r="B4"><v>40</v></c>',
            '<c r="B4"><f t="shared" si="0"/></c>',
          ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const ws = file.sheets[0]!;
    expect(ws.resizeTable('Sales', 'A1:B4')).toBe(true);
    // The row that went below the table reads what it read there.
    expect(ws.cell('B5').formula).toBe('C4*2');
    expect(ws.cell('B3').formula).toBe('C3*2');
    const written = await part(await file.write(), '/xl/worksheets/sheet1.xml');
    expect(written).not.toContain('t="shared"');
  });

  it('refuses a totals row move an anchored thing would have to follow', async () => {
    const drawn = totalled();
    drawn.ws.addImage({ data: png(8, 8), at: 'D2' });
    expect(() => drawn.ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /drawing or a control/,
    );
    // One on another sheet is refused too: a shape may be linked to a
    // cell of this one.
    const elsewhere = totalled();
    elsewhere.other.addImage({ data: png(8, 8), at: 'D2' });
    expect(() => elsewhere.ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /drawing or a control/,
    );
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<tableParts',
          '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/' +
            'markup-compatibility/2006"><mc:Choice Requires="x14"><controls>' +
            '<mc:AlternateContent><mc:Choice Requires="x14"><control ' +
            'shapeId="1" r:id="rId9" name="Check"/></mc:Choice>' +
            '</mc:AlternateContent></controls></mc:Choice>' +
            '</mc:AlternateContent><tableParts',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toThrow(
      /drawing or a control/,
    );
  });

  it('refuses a totals row move an Excel 2010 rule reads', async () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const rules = (sheet: string) =>
      `<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">` +
      '<x14:conditionalFormattings><x14:conditionalFormatting>' +
      '<x14:cfRule type="expression" priority="1" id="{1}">' +
      `<xm:f xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${sheet}B5&gt;0</xm:f>` +
      '</x14:cfRule><xm:sqref xmlns:xm="http://schemas.microsoft.com/office/' +
      'excel/2006/main">D9</xm:sqref></x14:conditionalFormatting>' +
      '</x14:conditionalFormattings></ext></extLst>';
    for (const [sheetPart, prefix] of [
      ['/xl/worksheets/sheet1.xml', ''],
      ['/xl/worksheets/sheet2.xml', 'S!'],
    ] as const) {
      const { wb } = totalled();
      const pkg = await OpcPackage.open(await wb.write());
      const xml = utf8Decode(await pkg.read(sheetPart));
      pkg.setPart(
        sheetPart,
        new TextEncoder().encode(
          xml.replace('</worksheet>', `${rules(prefix)}</worksheet>`),
        ),
      );
      const file = await Workbook.read(await pkg.write());
      expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toThrow(
        /an Excel 2010 rule, a sparkline/,
      );
    }
  });

  it('refuses a totals row move an extension or a data table reads', async () => {
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    // A sparkline of another sheet reads the cells that would move, and
    // nothing here moves what the `<extLst>` keeps.
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      new TextEncoder().encode(
        xml.replace(
          '</worksheet>',
          `<extLst><ext xmlns:x14="${X14}" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}">` +
            `<x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup>` +
            '<x14:sparklines><x14:sparkline>' +
            '<xm:f>S!B2:B5</xm:f><xm:sqref>D9</xm:sqref>' +
            '</x14:sparkline></x14:sparklines></x14:sparklineGroup>' +
            '</x14:sparklineGroups></ext></extLst></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const ws = file.sheets[0]!;
    expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /an Excel 2010 rule, a sparkline/,
    );
    expect(ws.tables[0]!.ref).toBe('A1:B5');
    expect(ws.cell('A5').value).toEqual({ kind: 'string', value: 'Total' });
    expect(ws.cell('A7').value).toEqual({ kind: 'empty' });

    // A data table names the cells it reads in attributes of its own.
    const table = totalled();
    const sheet = await OpcPackage.open(await table.wb.write());
    const main = utf8Decode(await sheet.read('/xl/worksheets/sheet1.xml'));
    sheet.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        main.replace(
          '<c r="A6"><v>6</v></c>',
          '<c r="A6"><f t="dataTable" ref="A6:A7" dt2D="0" dtr="0" r1="B2"/>' +
            '</c>',
        ),
      ),
    );
    const read = await Workbook.read(await sheet.write());
    expect(() => read.sheets[0]!.resizeTable('Sales', 'A1:B7')).toThrow(
      /data table/,
    );
  });

  it('refuses a rule over the cells it would move, or reading them', () => {
    const over = totalled();
    over.ws.addDataValidation('A6:A7', {
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    });
    expect(() => over.ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /data validation over/,
    );
    const reads = totalled();
    reads.other.addConditionalFormat('A9', {
      type: 'expression',
      formula: 'S!B5>0',
      style: { font: { bold: true } },
    });
    expect(() => reads.ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /conditional format over/,
    );
  });

  it('refuses a reference it cannot move with the cells', () => {
    for (const [reason, formula] of [
      // Both ends move, and the range would read the other way round:
      // Excel wrote a range there that reads neither (measured 2026-11-23).
      [/inside out/, 'SUM(S!B5:B7)'],
      [/across sheets/, 'SUM(S:Other!B5)'],
    ] as const) {
      const { ws, other } = totalled();
      other.cell('A4').formula = formula;
      expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(reason);
      // Nothing moved: the refusal came before any cell did.
      expect(ws.tables[0]!.ref).toBe('A1:B5');
      expect(ws.cell('A5').value).toEqual({ kind: 'string', value: 'Total' });
      expect(ws.cell('A7').value).toEqual({ kind: 'empty' });
      expect(other.cell('A1').formula).toBe('S!B5');
    }
  });

  it('refuses a totals row move a chart or pivot table reads', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/charts/chart1.xml',
      new TextEncoder().encode(
        '<c:chartSpace xmlns:c="urn:c"><c:f>S!$B$2:$B$4</c:f></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toThrow(
      /chart or pivot table/,
    );
  });

  it('refuses a totals row move a pivot cache or table reads', async () => {
    for (const [partName, type, text] of [
      [
        '/xl/pivotCache/pivotCacheDefinition1.xml',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource><worksheetSource ' +
          'ref="A1:B5" sheet="S"/></cacheSource></pivotCacheDefinition>',
      ],
    ] as const) {
      const { wb } = totalled();
      const pkg = await OpcPackage.open(await wb.write());
      pkg.setPart(partName, new TextEncoder().encode(text), type);
      const file = await Workbook.read(await pkg.write());
      expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toThrow(
        /chart or pivot table/,
      );
    }
    // One sitting on the sheet, which xcelljs reads through the sheet's
    // own relationship to it.
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/pivotTables/pivotTable1.xml',
      new TextEncoder().encode(
        '<pivotTableDefinition xmlns="urn:x" name="PT1" cacheId="1">' +
          '<location ref="D1:E2" firstHeaderRow="1"/></pivotTableDefinition>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
    );
    await pkg.setRelationships('/xl/worksheets/sheet1.xml', [
      ...(await pkg.relationships('/xl/worksheets/sheet1.xml')),
      {
        id: 'rId9',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable',
        target: '../pivotTables/pivotTable1.xml',
      },
    ]);
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toThrow(
      /chart or pivot table/,
    );
  });

  it('leaves a shared formula the move says nothing of alone', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    // Two cells of one group, well away from the table and reading
    // nothing the move touches.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        xml.replace(
          '</sheetData>',
          '<row r="8"><c r="E8"><f t="shared" ref="E8:E9" si="3">D8*2</f></c></row>' +
            '<row r="9"><c r="E9"><f t="shared" si="3"/></c></row></sheetData>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:B6')).toBe(true);
    const written = await part(await file.write(), '/xl/worksheets/sheet1.xml');
    expect(written).toContain('<f t="shared" ref="E8:E9" si="3">D8*2</f>');
    expect(written).toContain('<f t="shared" si="3"/>');
  });

  it('takes apart the shared group whose own cells the move carries', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    // A group of the sheet's own, one cell of it in the row the move
    // takes elsewhere (row 6, which a grown table pulls up).
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        xml
          .replace(
            '<c r="A6"><v>6</v></c>',
            '<c r="A6"><f t="shared" ref="A6:A7" si="4">C6*2</f></c>',
          )
          .replace(
            '</sheetData>',
            '<row r="7"><c r="A7"><f t="shared" si="4"/></c></row></sheetData>',
          ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:B6')).toBe(true);
    const written = await part(await file.write(), '/xl/worksheets/sheet1.xml');
    // The cell moved, so the anchor it was read from is no longer where
    // it was: each cell of the group says what it says on its own.
    expect(written).not.toContain('si="4"');
    expect(written).toContain('<c r="A5"><f>C6*2</f></c>');
    expect(written).toContain('<c r="A7"><f>C7*2</f></c>');
  });

  it('expands the shared formula that reads the cells it would move, and only that one', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      new TextEncoder().encode(
        xml
          // The first reads a cell the move leaves where it is, the
          // second one the cells it takes elsewhere.
          .replace('<f>S!B5</f>', '<f t="shared" ref="A1:A1" si="0">S!A1</f>')
          .replace(
            '<f>SUM(S!B2:B5)</f>',
            '<f t="shared" ref="A2:A2" si="1">SUM(S!B2:B5)</f>',
          ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toBe(true);
    // Each cell of that group says what it says on its own now.
    expect(file.sheets[1]!.cell('A2').formula).toBe('SUM(S!B2:B7)');
    const written = await part(await file.write(), '/xl/worksheets/sheet2.xml');
    expect(written).toContain('<f>SUM(S!B2:B7)</f>');
    // The other group says nothing of the cells that move, so it keeps
    // its `si` and its range: a move takes apart only what it has to.
    expect(written).toContain('<f t="shared" ref="A1:A1" si="0">S!A1</f>');
    expect(written).not.toContain('si="1"');
  });

  it('counts the rows of a headerless table with a totals row', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 2; row++) ws.cell(row, 1).value = row;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:A3',
      headerRow: false,
      totalsRow: true,
      columns: [{ name: 'a', totalsFunction: 'sum' }],
    });
    // One data row above the totals row is enough without a header row.
    expect(ws.resizeTable('Sales', 'A1:A2')).toBe(true);
    expect(ws.tables[0]!.ref).toBe('A1:A2');
    expect(ws.cell('A2').formula).toBe('SUBTOTAL(109,Sales[a])');
    expect(() => ws.resizeTable('Sales', 'A1:A1')).toThrow(/no data row/);
  });

  it('moves a shared formula that reads the cells from one of its cells', async () => {
    const { wb } = totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    const shared = (text: string) =>
      new TextEncoder().encode(
        xml
          .replace(
            '<f>S!B5</f>',
            `<f t="shared" ref="A1:A2" si="0">${text}</f>`,
          )
          .replace('<f>SUM(S!B2:B5)</f>', '<f t="shared" si="0"/>'),
      );
    // The anchor reads a cell that stays; only its second cell reads one
    // the move takes elsewhere.
    pkg.setPart('/xl/worksheets/sheet2.xml', shared('S!B4'));
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.resizeTable('Sales', 'A1:B7')).toBe(true);
    expect(file.sheets[1]!.cell('A1').formula).toBe('S!B4');
    expect(file.sheets[1]!.cell('A2').formula).toBe('S!B7');

    // One whose second cell reads a range that would turn inside out is
    // refused before a cell moves.
    pkg.setPart('/xl/worksheets/sheet2.xml', shared('SUM(S!B4:B6)'));
    const held = await Workbook.read(await pkg.write());
    const ws = held.sheets[0]!;
    expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(/inside out/);
    expect(ws.tables[0]!.ref).toBe('A1:B5');
    expect(ws.cell('A5').value).toEqual({ kind: 'string', value: 'Total' });
    expect(ws.cell('A7').value).toEqual({ kind: 'empty' });
    expect(held.sheets[1]!.cell('A1').formula).toBe('SUM(S!B4:B6)');
  });

  it('lets a moved formula follow a cell that moves with it', () => {
    const { ws } = totalled();
    ws.cell('B6').value = 5;
    ws.cell('A6').formula = 'B6+1';
    expect(ws.resizeTable('Sales', 'A1:B7')).toBe(true);
    // Both cells went up a row together, and the formula reads the cell
    // where it is now — Excel wrote `B6+1` there too (measured
    // 2026-11-23) for the same pair a row lower.
    expect(ws.cell('A5').formula).toBe('B5+1');
    expect(ws.cell('B5').value).toEqual({ kind: 'number', value: 5 });
  });

  it('refuses the totals formula of a table added here that reads them', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let row = 2; row <= 4; row++) {
      ws.cell(row, 1).value = row;
      ws.cell(row, 2).value = row * 10;
    }
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsLabel: 'Total' },
        { name: 'b', totalsFormula: 'A5*2' },
      ],
    });
    // Its cell and the table part say the same thing, and moving the cell
    // would leave the two saying different ones.
    expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(/table formula/);
    expect(ws.tables[0]!.ref).toBe('A1:B5');
    expect(ws.cell('B5').formula).toBe('A5*2');
  });

  it('refuses a rule whose threshold reads the cells it would move', () => {
    const { ws } = totalled();
    ws.addConditionalFormat('E10:E12', {
      type: 'dataBar',
      color: { rgb: '638ec6' },
      thresholds: [{ type: 'formula', value: '$B$5' }, { type: 'max' }],
    });
    expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /conditional format over/,
    );
    expect(ws.tables[0]!.ref).toBe('A1:B5');
  });

  it('refuses a rule whose other cells read the cells it would move', () => {
    const { ws } = totalled();
    // Written as E1 reads it; E3 reads `B5`, the totals cell that moves.
    ws.addConditionalFormat('E1:E3', {
      type: 'expression',
      formula: 'B3>0',
      style: { font: { bold: true } },
    });
    expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /conditional format over/,
    );
    expect(ws.tables[0]!.ref).toBe('A1:B5');
    // One whose reference cannot reach them is left alone.
    const kept = totalled();
    kept.ws.addConditionalFormat('E1:E3', {
      type: 'expression',
      formula: '$B$3>0',
      style: { font: { bold: true } },
    });
    expect(kept.ws.resizeTable('Sales', 'A1:B7')).toBe(true);
  });

  it('weighs what a rule reads before refusing it', () => {
    const bold = { font: { bold: true } } as const;
    const expression = (formula: string) =>
      ({ type: 'expression', formula, style: bold }) as const;
    // A column range covers every row, so it reaches the cells too.
    const column = totalled();
    column.ws.addConditionalFormat('E1:E3', expression('COUNT(B:B)>0'));
    expect(() => column.ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /conditional format over/,
    );
    // One spanning sheets may cover this one, and nothing moves it.
    const across = totalled();
    across.ws.addConditionalFormat('E1', expression('SUM(S:Other!B5)>0'));
    expect(() => across.ws.resizeTable('Sales', 'A1:B7')).toThrow(
      /conditional format over/,
    );
    // These read another sheet, or cells of their own one.
    const elsewhere = totalled();
    elsewhere.ws.addConditionalFormat('E1', expression('Other!B5>0'));
    // Nothing in this one can name the sheet whose cells move.
    elsewhere.other.addConditionalFormat(
      'A9:A11',
      expression('COUNT(B1:B3)>0'),
    );
    expect(elsewhere.ws.resizeTable('Sales', 'A1:B7')).toBe(true);
  });

  it('moves the totals row on a sheet whose images were only read', () => {
    const { ws } = totalled();
    // Reading them makes the model, which holds no drawing of its own.
    expect(ws.images).toEqual([]);
    expect(ws.resizeTable('Sales', 'A1:B7')).toBe(true);
    expect(ws.cell('A7').value).toEqual({ kind: 'string', value: 'Total' });
  });

  it('refuses a table formula that reads the cells it would move', async () => {
    const { ws } = await totalledPart((xml) =>
      xml.replace(
        '<tableColumn id="1" name="a" totalsRowLabel="Total"/>',
        '<tableColumn id="1" name="a" totalsRowFunction="custom">' +
          '<totalsRowFormula>B5+1</totalsRowFormula></tableColumn>',
      ),
    );
    expect(() => ws.resizeTable('Sales', 'A1:B7')).toThrow(/table formula/);
    expect(ws.tables[0]!.ref).toBe('A1:B5');
  });
});

describe('renaming a table', () => {
  /** A sheet with a table, a second table and formulas naming the first. */
  async function named() {
    const { wb, ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: [
        { name: 'a', totalsFunction: 'sum' },
        { name: 'b', totalsFormula: 'SUM(Sales[a])*2' },
      ],
    });
    ws.cell('A8').value = 'x';
    ws.cell('A9').formula = 'SUM(Sales[b])';
    ws.addTable({ name: 'Buys', ref: 'A8:A9' });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Sales[b])';
    other.cell('A2').formula = 'SUM(Sales[[#Totals],[b]])';
    other.cell('A3').formula = 'ROWS(Sales)';
    // Left alone: a string, a name reached through text, a longer name, a
    // sheet of the same name, another workbook's table and a LET parameter.
    other.cell('B1').value = 'Sales[b]';
    other.cell('B2').formula = 'INDIRECT("Sales[b]")';
    other.cell('B3').formula = 'SUM(SalesX[b])';
    other.cell('B4').formula = "SUM('Sales'!A1:A2)";
    other.cell('B5').formula = 'SUM([1]!Sales[b])';
    other.cell('B6').formula = 'LET(_xlpm.Sales,1,_xlpm.Sales)';
    // A 3-D reference over the sheets Sales to Other, not the table.
    other.cell('B7').formula = 'SUM(Sales:Other!A1)';
    wb.addSheet('Sales').cell('A1').value = 1;
    return { wb, ws, other };
  }

  it('renames a table and every reference to it', async () => {
    const { wb, ws, other } = await named();
    expect(ws.renameTable('sales', 'Revenue')).toBe(true);
    expect(ws.tables.map((t) => t.name)).toEqual(['Revenue', 'Buys']);
    expect(ws.cell('A5').formula).toBe('SUBTOTAL(109,Revenue[a])');
    expect(ws.cell('B5').formula).toBe('SUM(Revenue[a])*2');
    expect(ws.tables[0]!.totals[1]).toEqual({
      function: 'custom',
      formula: 'SUM(Revenue[a])*2',
    });
    expect(ws.cell('A9').formula).toBe('SUM(Revenue[b])');
    expect(other.cell('A1').formula).toBe('SUM(Revenue[b])');
    expect(other.cell('A2').formula).toBe('SUM(Revenue[[#Totals],[b]])');
    expect(other.cell('A3').formula).toBe('ROWS(Revenue)');
    expect(other.cell('B1').value).toEqual({
      kind: 'string',
      value: 'Sales[b]',
    });
    expect(other.cell('B2').formula).toBe('INDIRECT("Sales[b]")');
    expect(other.cell('B3').formula).toBe('SUM(SalesX[b])');
    expect(other.cell('B4').formula).toBe("SUM('Sales'!A1:A2)");
    expect(other.cell('B5').formula).toBe('SUM([1]!Sales[b])');
    // A LET parameter is stored as `_xlpm.Sales`, which is not the table.
    expect(other.cell('B6').formula).toBe('LET(Sales,1,Sales)');
    expect(other.cell('B7').formula).toBe('SUM(Sales:Other!A1)');
    // The part says the new name on both attributes, as Excel writes them.
    const bytes = await wb.write();
    const xml = await part(bytes, '/xl/tables/table1.xml');
    expect(xml).toContain('name="Revenue" displayName="Revenue"');
    const sheet = await part(bytes, '/xl/worksheets/sheet2.xml');
    expect(sheet).toContain('LET(_xlpm.Sales,1,_xlpm.Sales)');
    expect(xml).toContain('<totalsRowFormula>SUM(Revenue[a])*2<');
    // The rewritten formulas now stand in the way of removing it.
    expect(() => ws.removeTable('Revenue')).toThrow(/refers to it/);
  });

  it('says when there is no table by that name', async () => {
    const { ws } = await named();
    expect(ws.renameTable('Nope', 'Revenue')).toBe(false);
    expect(ws.tables.map((t) => t.name)).toEqual(['Sales', 'Buys']);
  });

  it('renames a table read from a file, and what its part holds', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml
          .replace(
            '<tableColumn id="1" name="a" totalsRowFunction="sum"/>',
            '<tableColumn id="1" name="a" totalsRowFunction="sum">' +
              '<calculatedColumnFormula>SUM(Sales[b])</calculatedColumnFormula>' +
              '</tableColumn>',
          )
          // A formula naming nothing renamed stays as it is.
          .replace(
            '<totalsRowFormula>',
            '<calculatedColumnFormula>A2*2</calculatedColumnFormula>' +
              '<totalsRowFormula>',
          ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    expect(read.renameTable('Sales', 'Revenue')).toBe(true);
    const again = await part(await file.write(), '/xl/tables/table1.xml');
    expect(again).toContain('name="Revenue" displayName="Revenue"');
    expect(again).toContain(
      '<calculatedColumnFormula>SUM(Revenue[b])</calculatedColumnFormula>',
    );
    expect(again).toContain('<totalsRowFormula>SUM(Revenue[a])*2<');
    expect(again).toContain(
      '<calculatedColumnFormula>A2*2</calculatedColumnFormula>',
    );
    expect(read.cell('A5').formula).toBe('SUBTOTAL(109,Revenue[a])');
    expect(file.sheets[1]!.cell('A1').formula).toBe('SUM(Revenue[b])');
  });

  it('renames a defined name that reads the table', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="SalesSum">' +
            'SUM(Sales[b])</definedName></definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    const again = await part(await file.write(), '/xl/workbook.xml');
    expect(again).toContain(
      '<definedName name="SalesSum">SUM(Revenue[b])</definedName>',
    );
  });

  it('leaves out the name attribute a part leaves out', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(xml.replace(' name="Sales"', '')),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    // An edit of its own leaves the root as it was, apart from the range.
    read.insertRows(1);
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      '<table xmlns="' + NS_MAIN + '" id="1" displayName="Sales" ref="A2:B6"',
    );
    read.renameTable('Sales', 'Revenue');
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      '<table xmlns="' + NS_MAIN + '" id="1" displayName="Revenue" ref="A2:B6"',
    );
  });

  it('gives both name attributes the new name', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(xml.replace(' name="Sales"', ' name="Old"')),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    // The other name is taken too, so nothing else may be called that.
    expect(() => read.addTable({ name: 'Old', ref: 'D1:D3' })).toThrow(
      /taken by another table or a defined name/,
    );
    expect(read.renameTable('Sales', 'Revenue')).toBe(true);
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      'name="Revenue" displayName="Revenue"',
    );
  });

  it('changes nothing when the new name cannot be used', async () => {
    const { ws, other } = await named();
    const before = ws.cell('A5').formula;
    for (const [to, message] of [
      ['1Sales', /must start with/],
      ['Buys', /another table or defined name is called that/],
    ] as const) {
      expect(() => ws.renameTable('Sales', to)).toThrow(message);
      expect(ws.tables[0]!.name).toBe('Sales');
      expect(ws.cell('A5').formula).toBe(before);
      expect(other.cell('A1').formula).toBe('SUM(Sales[b])');
    }
  });

  it('refuses a name a defined name holds', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="Revenue">' +
            'Sheet1!$A$1</definedName></definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.renameTable('Sales', 'Revenue')).toThrow(
      /another table or defined name is called that/,
    );
  });

  it('refuses a rename that would lose what a formula holds', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        xml.replace(
          '<totalsRowFormula>',
          '<totalsRowFormula><z:meta xmlns:z="urn:z"/>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.renameTable('Sales', 'Revenue')).toThrow(
      /holds elements xcelljs does not model/,
    );
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      '<z:meta xmlns:z="urn:z"/>',
    );
  });

  it('refuses a rename that would lose a comment in a formula', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(
        // A comment is no element of the formula, and rewriting the text
        // would lose it the same way.
        xml.replace('SUM(Sales[a])*2', 'SUM(Sales[a])<!-- x -->*2'),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.renameTable('Sales', 'Revenue')).toThrow(
      /holds elements xcelljs does not model/,
    );
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      'SUM(Sales[a])<!-- x -->*2',
    );
  });

  it('refuses a rename a pivot table or chart may follow', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/pivotCache/pivotCacheDefinition1.xml',
      new TextEncoder().encode(
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource>' +
          '<worksheetSource name="Sales"/></cacheSource></pivotCacheDefinition>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
    );
    const file = await Workbook.read(await pkg.write());
    expect(() => file.sheets[0]!.renameTable('Sales', 'Revenue')).toThrow(
      /a pivot table or chart may refer to it/,
    );
  });

  it('refuses a rename a chart reads, and makes the one it does not', async () => {
    const CHART =
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
    const CHARTEX = 'application/vnd.ms-office.chartex+xml';
    const charted = async (body: string, type = CHART) => {
      const { wb } = await named();
      const pkg = await OpcPackage.open(await wb.write());
      pkg.setPart(
        '/xl/charts/chart1.xml',
        new TextEncoder().encode(
          `<c:chartSpace xmlns:c="urn:c">${body}</c:chartSpace>`,
        ),
        type,
      );
      return await Workbook.read(await pkg.write());
    };
    // A series reading the table by name cannot follow the rename.
    const reads = await charted('<c:f>Other!Sales</c:f>');
    expect(() => reads.sheets[0]!.renameTable('Sales', 'Revenue')).toThrow(
      /a pivot table or chart may refer to it/,
    );
    // A chart kind xcelljs does not read holds its references of its own.
    const ex = await charted('<cx:f>Other!Sales</cx:f>', CHARTEX);
    expect(() => ex.sheets[0]!.renameTable('Sales', 'Revenue')).toThrow(
      /a pivot table or chart may refer to it/,
    );
    // Its series names are no references either.
    const exNames = await charted(
      '<cx:f>Other!$A$1</cx:f><cx:v>Sales</cx:v>',
      CHARTEX,
    );
    expect(exNames.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    // A series name or a cached label is no reference, even one shaped
    // like a structured reference.
    const names = await charted(
      '<c:f>Other!$A$1</c:f><c:v>Sales</c:v>' +
        '<c:pt idx="0"><c:v>Sales[Q1]</c:v></c:pt>' +
        '<c:tx>Other!Sales</c:tx><c:f>Other!#DIV/0!</c:f>',
    );
    expect(names.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
  });

  it('leaves an error constant spelled like the table alone', async () => {
    const { wb } = filled(['a']);
    const ws = wb.sheets[0]!;
    ws.addTable({ name: 'DIV', ref: 'A1:A4' });
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'IFERROR(#DIV/0!,SUM(DIV[a]))';
    other.cell('A2').formula = 'ISNA(#N/A)';
    expect(ws.renameTable('DIV', 'Revenue')).toBe(true);
    expect(other.cell('A1').formula).toBe('IFERROR(#DIV/0!,SUM(Revenue[a]))');
    expect(other.cell('A2').formula).toBe('ISNA(#N/A)');
  });

  it('keeps a comment inside a cell formula it rewrites', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      new TextEncoder().encode(
        sheet
          .replace(
            '<f>SUM(Sales[b])</f>',
            '<f><!--k-->SUM(Sales[b])<!--j--></f>',
          )
          // A formula the rename does not touch keeps its comment too.
          .replace('<f>SUM(SalesX[b])</f>', '<f>SUM(SalesX[b])<!--u--></f>'),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    const again = await part(await file.write(), '/xl/worksheets/sheet2.xml');
    expect(again).toContain('<f><!--k-->SUM(Revenue[b])<!--j--></f>');
    expect(again).toContain('<f>SUM(SalesX[b])<!--u--></f>');
  });

  it('keeps a comment in a formula a row edit moves', async () => {
    const { wb, ws } = filled(['a']);
    ws.cell('A6').formula = 'SUM(A2:A4)';
    const pkg = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        sheet.replace('<f>SUM(A2:A4)</f>', '<f>SUM(A2:A4)<!--m--></f>'),
      ),
    );
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="Top">' +
            "<!--d-->'S'!$A$2</definedName></definedNames>",
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const read = file.sheets[0]!;
    read.insertRows(1);
    // A defined name the edit moves keeps what it holds too.
    expect(await part(await file.write(), '/xl/workbook.xml')).toContain(
      '<definedName name="Top"><!--d-->\'S\'!$A$3</definedName>',
    );
    expect(
      await part(await file.write(), '/xl/worksheets/sheet1.xml'),
    ).toContain('<f>SUM(A3:A5)<!--m--></f>');
    // A copy of the row takes them, and styling the cell leaves them.
    read.insertCopiedRows(8, 7);
    read.cell('A8').style = { font: { bold: true } };
    const again = await part(await file.write(), '/xl/worksheets/sheet1.xml');
    expect(again).toContain('<f>SUM(A4:A6)<!--m--></f>');
    expect(again).toContain('<f>SUM(A3:A5)<!--m--></f>');
  });

  it('tells a comment in a defined name from one inside CDATA', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="SalesSum">' +
            // Space before the first comment: no text of the name yet.
            ' <!--a-->SUM(Sales[b])<![CDATA[<!--x]]><!--n--></definedName>' +
            '</definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    // The CDATA is text of the name, written escaped; only the comment
    // after it is markup, and it is written back as markup.
    expect(await part(await file.write(), '/xl/workbook.xml')).toContain(
      '<definedName name="SalesSum"><!--a--> SUM(Revenue[b])&lt;!--x' +
        '<!--n--></definedName>',
    );
  });

  it('keeps a comment inside a defined name it rewrites', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames>' +
            // A name the rename leaves alone keeps whatever it holds.
            '<definedName name="Plain">1<!--p--></definedName>' +
            '<definedName name="SalesSum">' +
            'SUM(Sales[b])<!--n--></definedName></definedNames>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    const again = await part(await file.write(), '/xl/workbook.xml');
    expect(again).toContain(
      '<definedName name="SalesSum">SUM(Revenue[b])<!--n--></definedName>',
    );
    // A name the rename leaves alone is not written again at all.
    expect(again).toContain(
      '<definedName name="Plain">1<!--p--></definedName>',
    );
  });

  it('leaves a total that does not name the renamed table', async () => {
    const { wb, ws } = await named();
    ws.cell('D1').value = 'q';
    ws.cell('D2').value = 1;
    ws.addTable({
      name: 'Costs',
      ref: 'D1:D3',
      totalsRow: true,
      columns: [{ name: 'q', totalsFormula: 'SUM(Costs[q])' }],
    });
    expect(ws.renameTable('Sales', 'Revenue')).toBe(true);
    expect(ws.tables[2]!.totals[0]).toEqual({
      function: 'custom',
      formula: 'SUM(Costs[q])',
    });
    expect(await part(await wb.write(), '/xl/tables/table3.xml')).toContain(
      '<totalsRowFormula>SUM(Costs[q])</totalsRowFormula>',
    );
  });

  it('renames beside a table part xcelljs cannot read', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/tables/table2.xml',
      new TextEncoder().encode('<table ref="bad"/>'),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      'name="Revenue" displayName="Revenue"',
    );
    // The part it cannot read is kept as it is.
    expect(await part(await file.write(), '/xl/tables/table2.xml')).toBe(
      '<table ref="bad"/>',
    );
  });

  it('gives a shared formula its own text before renaming it', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      new TextEncoder().encode(
        sheet.replace(
          '</sheetData>',
          // A shared formula naming no table is left shared.
          '<row r="7"><c r="A7"><f t="shared" ref="A7" si="1">B7+1</f></c></row>' +
            '<row r="8"><c r="A8"><f t="shared" ref="A8:A9" si="0">' +
            'SUM(Sales[b])+B8<!--s--></f></c></row>' +
            '<row r="9"><c r="A9"><f t="shared" si="0"/></c></row></sheetData>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    expect(file.sheets[0]!.renameTable('Sales', 'Revenue')).toBe(true);
    const other = file.sheets[1]!;
    expect(other.cell('A8').formula).toBe('SUM(Revenue[b])+B8');
    expect(other.cell('A9').formula).toBe('SUM(Revenue[b])+B9');
    const again = await part(await file.write(), '/xl/worksheets/sheet2.xml');
    expect(again).not.toContain('t="shared"');
    // The anchor keeps its comment; the members it is expanded into get none.
    expect(again).toContain('<f>SUM(Revenue[b])+B8<!--s--></f>');
    expect(again).toContain('<f>SUM(Revenue[b])+B9</f>');
  });

  it('writes the same bytes when the name does not change', async () => {
    const { wb } = await named();
    const pkg = await OpcPackage.open(await wb.write());
    const file = await Workbook.read(await pkg.write());
    const first = await part(await file.write(), '/xl/tables/table1.xml');
    expect(file.sheets[0]!.renameTable('Sales', 'Sales')).toBe(true);
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toBe(first);
    // Only the case changes: the part says the name as given.
    expect(file.sheets[0]!.renameTable('Sales', 'SALES')).toBe(true);
    expect(await part(await file.write(), '/xl/tables/table1.xml')).toContain(
      'name="SALES" displayName="SALES"',
    );
  });
});

describe('a table whose two names differ', () => {
  /** A table written, its `name` attribute changed, and read back. */
  async function read(name: string) {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'a';
    ws.cell('A2').value = 1;
    ws.addTable({ name: 'Sales', ref: 'A1:A2' });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      new TextEncoder().encode(xml.replace('name="Sales"', `name="${name}"`)),
    );
    return Workbook.read(await pkg.write());
  }

  it('reads the file’s own `name` beside the one formulas use', async () => {
    // Excel writes the two the same, and so does xcelljs; a file that
    // says something else is read as it is written, because its `name` is
    // how other readers find the table (ExcelJS keys its tables on it —
    // `getTable("Internal")`, measured 4.4.0, 2026-11-27).
    const file = await read('Internal');
    const table = file.sheets[0]!.tables[0]!;
    expect(table.name).toBe('Sales');
    expect(table.nameAttribute).toBe('Internal');
    // Both are still there after a write that did not touch the table.
    const written = await part(await file.write(), '/xl/tables/table1.xml');
    expect(written).toContain('name="Internal"');
    expect(written).toContain('displayName="Sales"');
  });

  it('says nothing where the two agree', async () => {
    const file = await read('Sales');
    expect(file.sheets[0]!.tables[0]!.nameAttribute).toBeUndefined();
  });

  /** A sheet holding a table, with whatever `addTable` was given. */
  function made(input: Partial<TableInput>) {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'q';
    ws.cell('A2').value = 1;
    ws.cell('A3').value = 2;
    ws.addTable({ name: 'D', ref: 'A1:A4', totalsRow: true, ...input });
    return { wb, ws };
  }

  it('writes a `name` of its own where one is asked for', async () => {
    // Excel 16.115.2 (2026-12-19) opened this file without repair
    // (`saved` true), called the table `T` in its object model — the
    // `name` attribute — and answered `=SUM(D[q])` on another sheet cell
    // with the totals, so `displayName` is what a reference resolves
    // against.
    const { wb, ws } = made({
      nameAttribute: 'T',
      columns: [{ name: 'q', totalsFunction: 'sum' }],
    });
    expect(ws.tables[0]!.name).toBe('D');
    expect(ws.tables[0]!.nameAttribute).toBe('T');
    // The totals cell names the table the way a formula must.
    expect(ws.cell('A4').formula).toBe('SUBTOTAL(109,D[q])');
    const written = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(written).toContain('name="T" displayName="D"');
  });

  it('leaves one name where both say the very same', async () => {
    const { wb, ws } = made({ nameAttribute: 'D' });
    expect(ws.tables[0]!.nameAttribute).toBeUndefined();
    const written = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(written).toContain('name="D" displayName="D"');
  });

  it('writes both where they differ only in case', async () => {
    // Names ignore case when one is looked up, but the file still holds
    // two spellings and a reader may show either: `name` is what the
    // object model says. ExcelJS writes both here too (4.4.0, measured
    // 2026-12-19), and Excel 16.115.2 opened this file without repair
    // (2026-12-19).
    const { wb, ws } = made({ nameAttribute: 'd' });
    expect(ws.tables[0]!.nameAttribute).toBe('d');
    const written = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(written).toContain('name="d" displayName="D"');
  });

  it('holds the second name to the same rules as the first', () => {
    expect(() => made({ nameAttribute: '1nope' })).toThrow(
      /table name "1nope" must start with a letter/u,
    );
    expect(() => made({ nameAttribute: 7 as unknown as string })).toThrow(
      TypeError,
    );
  });

  it('keeps either name from taking another table’s', () => {
    // `getTable` on another reader keys on `name`, a formula on
    // `displayName`: a collision on either hands back the wrong table.
    const { ws } = made({ nameAttribute: 'T' });
    ws.cell('C1').value = 'z';
    ws.cell('C2').value = 1;
    for (const taken of ['T', 't', 'D', 'd'])
      expect(() => ws.addTable({ name: taken, ref: 'C1:C2' })).toThrow(
        /is taken by another table or a defined name/u,
      );
    for (const taken of ['T', 'D'])
      expect(() =>
        ws.addTable({ name: 'Free', nameAttribute: taken, ref: 'C1:C2' }),
      ).toThrow(/is taken by another table or a defined name/u);
    // A name no one holds goes in, under both of its own names.
    ws.addTable({ name: 'Free', nameAttribute: 'Other', ref: 'C1:C2' });
    expect(ws.tables[1]!.nameAttribute).toBe('Other');
  });

  it('checks both names against a name given before the table', async () => {
    // Tables and defined names share one namespace in formulas, and the
    // streaming writer's `setName` already turns down a name a table
    // holds. The other order has to say the same, or the two would both
    // land in the file. An in-memory workbook refused it all along.
    for (const how of ['name', 'nameAttribute'] as const) {
      const writer = new WorkbookWriter();
      const bytes = collectStream(writer.readable);
      const ws = writer.addSheet('S');
      writer.setName('Taken', "'S'!$A$1");
      expect(() =>
        ws.addTable(
          how === 'name'
            ? { name: 'Taken', ref: 'A1:A3', columns: ['q'] }
            : {
                name: 'Vis',
                nameAttribute: 'Taken',
                ref: 'A1:A3',
                columns: ['q'],
              },
        ),
      ).toThrow(/is taken by another table or a defined name/u);
      // A name nobody holds still goes in, and the sheet is still good.
      ws.addTable({ name: 'Free', ref: 'A1:A3', columns: ['q'] });
      await ws.addRow(['q']);
      await ws.addRow([1]);
      await ws.addRow([2]);
      await writer.close();
      const wb = await Workbook.read(await bytes);
      expect(wb.sheets[0]!.tables.map((t) => t.name)).toEqual(['Free']);
    }
  });

  it('reads the second name once, and writes what it checked', () => {
    // A getter answering differently each time would otherwise be
    // checked on one name and written with another.
    let reads = 0;
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'q';
    ws.cell('A2').value = 1;
    ws.addTable({
      name: 'Vis',
      ref: 'A1:A2',
      get nameAttribute() {
        reads += 1;
        return reads === 1 ? 'Good' : '1invalid';
      },
    });
    expect(reads).toBe(1);
    expect(ws.tables[0]!.nameAttribute).toBe('Good');
  });

  it('writes both names from a streaming sheet, and claims both', async () => {
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        ws.addTable({
          name: 'D',
          nameAttribute: 'T',
          ref: 'A1:A3',
          columns: ['q'],
        });
        expect(() =>
          ws.addTable({ name: 'T', ref: 'C1:C3', columns: ['z'] }),
        ).toThrow(/is taken by another table or a defined name/u);
        await ws.addRow(['q']);
        await ws.addRow([1]);
        await ws.addRow([2]);
        await writer.close();
      })(),
    ]);
    const wb = await Workbook.read(bytes);
    expect(wb.sheets[0]!.tables[0]!.nameAttribute).toBe('T');
  });
});

describe("a column's totals row", () => {
  /** A table with a totals row, its first column labelled. */
  function totalled() {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b', 'c'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 3; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [{ name: 'a', totalsLabel: 'Total' }, 'b', 'c'],
    });
    return { wb, ws };
  }

  it('writes a function, a label and a custom formula', async () => {
    const { wb, ws } = totalled();
    expect(ws.setTableTotal('sales', 'b', { totalsFunction: 'sum' })).toBe(
      true,
    );
    ws.setTableTotal('Sales', 2, { totalsFormula: 'ROW()' });
    ws.setTableTotal('Sales', 0, { totalsLabel: 'Sum of all' });
    expect(ws.cell('A5').value).toEqual({
      kind: 'string',
      value: 'Sum of all',
    });
    expect(ws.cell('B5').formula).toBe('SUBTOTAL(109,Sales[b])');
    expect(ws.cell('C5').formula).toBe('ROW()');
    expect(ws.tables[0]!.totals).toEqual([
      { label: 'Sum of all' },
      { function: 'sum' },
      { function: 'custom', formula: 'ROW()' },
    ]);
    const xml = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(xml).toContain(
      '<tableColumn id="1" name="a" totalsRowLabel="Sum of all"/>',
    );
    expect(xml).toContain(
      '<tableColumn id="2" name="b" totalsRowFunction="sum"/>',
    );
    expect(xml).toContain(
      '<tableColumn id="3" name="c" totalsRowFunction="custom"><totalsRowFormula>ROW()</totalsRowFormula></tableColumn>',
    );
  });

  it('writes the part of a table read from a file', async () => {
    const { wb } = totalled();
    const back = await Workbook.read(await wb.write());
    const ws = back.sheets[0]!;
    ws.setTableTotal('Sales', 'c', { totalsFunction: 'average' });
    const xml = await part(await back.write(), '/xl/tables/table1.xml');
    expect(xml).toContain('name="c" totalsRowFunction="average"');
    expect(ws.cell('C5').formula).toBe('SUBTOTAL(101,Sales[c])');
  });

  it('takes the total off and empties the cell', async () => {
    const { wb, ws } = totalled();
    ws.setTableTotal('Sales', 1, { totalsFormula: 'ROW()' });
    expect(ws.whyTableTotalIsStuck('Sales', 1, undefined)).toBeUndefined();
    ws.setTableTotal('Sales', 1, undefined);
    expect(ws.cell('B5').value).toEqual({ kind: 'empty' });
    expect(ws.tables[0]!.totals[1]).toBeUndefined();
    const xml = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(xml).toContain('<tableColumn id="2" name="b"/>');
  });

  it('leaves the formula the rename of a column carries', () => {
    const { ws } = totalled();
    ws.setTableTotal('Sales', 'b', { totalsFunction: 'sum' });
    ws.renameTableColumn('Sales', 'b', 'mid');
    expect(ws.cell('B5').formula).toBe('SUBTOTAL(109,Sales[mid])');
  });

  it('says there is no table by that name', () => {
    const { ws } = totalled();
    expect(ws.setTableTotal('Other', 0, undefined)).toBe(false);
    expect(ws.whyTableTotalIsStuck('Other', 0, undefined)).toBeUndefined();
  });

  it('keeps a total for a row the table does not show', async () => {
    const made = new Workbook();
    const sheet = made.addSheet('S');
    sheet.cell('A1').value = 'a';
    sheet.cell('A2').value = 1;
    sheet.cell('A3').value = 'below';
    sheet.addTable({ name: 'Flat', ref: 'A1:A2', columns: ['a'] });
    // The same on a table read from a file.
    for (const wb of [made, await Workbook.read(await made.write())]) {
      const ws = wb.sheets[0]!;
      const sum = { totalsFunction: 'sum' } as const;
      expect(ws.whyTableTotalIsStuck('Flat', 0, sum)).toBeUndefined();
      expect(ws.setTableTotal('Flat', 0, sum)).toBe(true);
      expect(ws.cell('A3').value).toEqual({ kind: 'string', value: 'below' });
      expect(ws.tables[0]).toMatchObject({
        totalsRow: false,
        totals: [{ function: 'sum' }],
      });
      ws.cell('A3').clear();
      ws.setTableTotalsRow('Flat', true);
      expect(ws.cell('A3').formula).toBe('SUBTOTAL(109,Flat[a])');
    }
  });

  it('turns down a column it has not got', () => {
    const { ws } = totalled();
    expect(() => ws.setTableTotal('Sales', 'q', undefined)).toThrow(
      /has no column "q"/,
    );
    expect(() => ws.setTableTotal('Sales', 3, undefined)).toThrow(
      /has no column 3/,
    );
    expect(ws.whyTableTotalIsStuck('Sales', 1.5, undefined)).toMatch(
      /has no column 1.5/,
    );
  });

  it('turns down a label and a function at once', () => {
    const { ws } = totalled();
    expect(() =>
      ws.setTableTotal('Sales', 1, {
        totalsLabel: 'Total',
        totalsFunction: 'sum',
      }),
    ).toThrow(/both a totals label and a totals function/);
  });

  it('turns down a formula the part holds markup inside', async () => {
    const { wb } = totalled();
    const bytes = await wb.write();
    const opened = await OpcPackage.open(bytes);
    const xml = utf8Decode(await opened.read('/xl/tables/table1.xml'));
    const edited = xml.replace(
      '<tableColumn id="2" name="b"/>',
      '<tableColumn id="2" name="b" totalsRowFunction="custom"><totalsRowFormula>ROW()<!-- kept --></totalsRowFormula></tableColumn>',
    );
    expect(edited).not.toBe(xml);
    opened.setPart('/xl/tables/table1.xml', utf8Encode(edited));
    const back = await Workbook.read(await opened.write());
    const ws = back.sheets[0]!;
    expect(ws.whyTableTotalIsStuck('Sales', 1, undefined)).toMatch(
      /holds elements xcelljs does not model/,
    );
    expect(() => ws.setTableTotal('Sales', 1, undefined)).toThrow(
      /holds elements xcelljs does not model/,
    );
  });
});

describe('a totals row in a part the file wrote', () => {
  /**
   * A table whose part is spelled as Excel spells a richer one: one
   * column carries a calculated column's formula, another a custom total.
   */
  async function crafted(): Promise<Workbook> {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b', 'c'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 3; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:C5',
      totalsRow: true,
      columns: ['a', 'b', { name: 'c', totalsFormula: 'SUM(Sales[c])' }],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const edited = xml.replace(
      '<tableColumn id="2" name="b"/>',
      '<tableColumn id="2" name="b"><calculatedColumnFormula>Sales[a]*2</calculatedColumnFormula></tableColumn>',
    );
    expect(edited).not.toBe(xml);
    pkg.setPart(name, utf8Encode(edited));
    return Workbook.read(await pkg.write());
  }

  it('puts a formula after a calculated column formula', async () => {
    const back = await crafted();
    const ws = back.sheets[0]!;
    expect(
      ws.whyTableTotalIsStuck('Sales', 1, { totalsFormula: 'ROW()' }),
    ).toBeUndefined();
    ws.setTableTotal('Sales', 1, { totalsFormula: 'ROW()' });
    const xml = await part(await back.write(), '/xl/tables/table1.xml');
    expect(xml).toContain(
      '<tableColumn id="2" name="b" totalsRowFunction="custom"><calculatedColumnFormula>Sales[a]*2</calculatedColumnFormula><totalsRowFormula>ROW()</totalsRowFormula></tableColumn>',
    );
    expect(ws.cell('B5').formula).toBe('ROW()');
  });

  it('writes a formula over the one the part holds', async () => {
    const back = await crafted();
    const ws = back.sheets[0]!;
    ws.setTableTotal('Sales', 2, { totalsFormula: 'ROW()*2' });
    const xml = await part(await back.write(), '/xl/tables/table1.xml');
    expect(xml).toContain('<totalsRowFormula>ROW()*2</totalsRowFormula>');
    expect(xml).not.toContain('SUM(Sales[c])<');
  });

  it('leaves what a column holds besides its total when it goes', async () => {
    const back = await crafted();
    const ws = back.sheets[0]!;
    ws.setTableTotal('Sales', 1, { totalsFormula: 'ROW()' });
    ws.setTableTotal('Sales', 1, undefined);
    const xml = await part(await back.write(), '/xl/tables/table1.xml');
    expect(xml).toContain(
      '<tableColumn id="2" name="b"><calculatedColumnFormula>Sales[a]*2</calculatedColumnFormula></tableColumn>',
    );
    expect(ws.cell('B5').value).toEqual({ kind: 'empty' });
  });

  it('gives the first total to a table that had none', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'a';
    ws.cell('A2').value = 1;
    ws.addTable({
      name: 'Flat',
      ref: 'A1:A3',
      totalsRow: true,
      columns: ['a'],
    });
    expect(ws.tables[0]!.totals).toEqual([undefined]);
    ws.setTableTotal('Flat', 0, { totalsFunction: 'sum' });
    expect(ws.tables[0]!.totals).toEqual([{ function: 'sum' }]);
    // And off again: the table is left holding no totals at all.
    ws.setTableTotal('Flat', 0, undefined);
    expect(ws.tables[0]!.totals).toEqual([undefined]);
    expect(ws.cell('A3').value).toEqual({ kind: 'empty' });
  });
});

describe('a totals row in a part no Excel wrote', () => {
  it('opens a column that closed on itself, and leaves one formula', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: ['a', { name: 'b', totalsFormula: 'ROW()' }],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    // A column saying twice what it totals: the schema allows one, and
    // the one that is left is the one the cell holds.
    const edited = xml.replace(
      '<totalsRowFormula>ROW()</totalsRowFormula>',
      '<totalsRowFormula>ROW()</totalsRowFormula><totalsRowFormula>ROW()</totalsRowFormula>',
    );
    expect(edited).not.toBe(xml);
    pkg.setPart(name, utf8Encode(edited));
    const back = await Workbook.read(await pkg.write());
    const ws2 = back.sheets[0]!;
    // The first column's tag closed on itself and now holds a formula.
    ws2.setTableTotal('Sales', 0, { totalsFormula: 'ROW()*3' });
    ws2.setTableTotal('Sales', 1, { totalsFormula: 'ROW()*2' });
    const out = await part(await back.write(), '/xl/tables/table1.xml');
    expect(out).toContain(
      '<tableColumn id="1" name="a" totalsRowFunction="custom"><totalsRowFormula>ROW()*3</totalsRowFormula></tableColumn>',
    );
    expect(out).toContain(
      '<tableColumn id="2" name="b" totalsRowFunction="custom"><totalsRowFormula>ROW()*2</totalsRowFormula></tableColumn>',
    );
    expect(out.match(/<totalsRowFormula>/gu)).toHaveLength(2);
  });
});

describe('a totals row a file spells with a name no function has', () => {
  it('reads a column saying what every object inherits as totalling nothing', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'a';
    ws.cell('A2').value = 1;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:A3',
      totalsRow: true,
      columns: [{ name: 'a', totalsFunction: 'sum' }],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const edited = xml.replace(
      'totalsRowFunction="sum"',
      'totalsRowFunction="toString"',
    );
    expect(edited).not.toBe(xml);
    pkg.setPart(name, utf8Encode(edited));
    const back = await Workbook.read(await pkg.write());
    // The list of functions is read by its own keys: a name Excel has
    // never heard of says nothing, as any other unknown one does.
    expect(back.sheets[0]!.tables[0]!.totals).toEqual([undefined]);
  });
});

describe('a totals row in a part that spells the namespace its own way', () => {
  /**
   * A part whose columns carry a prefix bound to the main namespace, which
   * is as good a spelling as the default one. Excel writes the default,
   * but nothing says a file must.
   */
  async function prefixed(): Promise<Workbook> {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({
      name: 'Sales',
      ref: 'A1:B5',
      totalsRow: true,
      columns: ['a', 'b'],
    });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const edited = xml
      .replace(/<tableColumn /gu, '<alt:tableColumn ')
      .replace('<table xmlns=', `<table xmlns:alt="${NS_MAIN}" xmlns=`);
    expect(edited).not.toBe(xml);
    pkg.setPart(name, utf8Encode(edited));
    return Workbook.read(await pkg.write());
  }

  it('opens and closes a column by the name the file gave it', async () => {
    const back = await prefixed();
    const ws = back.sheets[0]!;
    expect(
      ws.whyTableTotalIsStuck('Sales', 1, { totalsFormula: 'ROW()' }),
    ).toBeUndefined();
    ws.setTableTotal('Sales', 1, { totalsFormula: 'ROW()' });
    const out = await part(await back.write(), '/xl/tables/table1.xml');
    expect(out).toContain(
      '<alt:tableColumn id="2" name="b" totalsRowFunction="custom"><alt:totalsRowFormula>ROW()</alt:totalsRowFormula></alt:tableColumn>',
    );
    // The part is still a part: a reader finds the table in it.
    const read = await Workbook.read(await back.write());
    expect(read.sheets[0]!.tables[0]!.totals).toEqual([
      undefined,
      { function: 'custom', formula: 'ROW()' },
    ]);
    expect(read.sheets[0]!.cell('B5').formula).toBe('ROW()');
  });

  it('closes the column on itself again when the total goes', async () => {
    const back = await prefixed();
    const ws = back.sheets[0]!;
    ws.setTableTotal('Sales', 1, { totalsFormula: 'ROW()' });
    ws.setTableTotal('Sales', 1, undefined);
    const out = await part(await back.write(), '/xl/tables/table1.xml');
    expect(out).toContain('<alt:tableColumn id="2" name="b"/>');
  });
});

describe('how a table is drawn', () => {
  async function drawn(): Promise<Workbook> {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ['a', 'b'].forEach((h, i) => (ws.cell(1, i + 1).value = h));
    for (let r = 2; r <= 4; r++)
      for (let c = 1; c <= 2; c++) ws.cell(r, c).value = r * 10 + c;
    ws.addTable({ name: 'Sales', ref: 'A1:B4', columns: ['a', 'b'] });
    return Workbook.read(await wb.write());
  }

  /** The same workbook with the table part edited by hand. */
  async function edited(
    change: (xml: string) => string,
  ): Promise<{ workbook: Workbook; was: string }> {
    const wb = await drawn();
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const now = change(xml);
    expect(now).not.toBe(xml);
    pkg.setPart(name, utf8Encode(now));
    return { workbook: await Workbook.read(await pkg.write()), was: now };
  }

  it('draws a table made here, which has no part to rewrite yet', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addTable({ name: 'Sales', ref: 'A1:B3', columns: ['a', 'b'] });
    expect(ws.whyTableStyleIsStuck('Sales', 'TableStyleDark3')).toBeUndefined();
    ws.setTableStyle('Sales', { name: 'TableStyleDark3', lastColumn: true });
    const out = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(out).toContain('name="TableStyleDark3"');
    expect(out).toContain('showLastColumn="1"');
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.tables[0]!.style,
    ).toMatchObject({ name: 'TableStyleDark3', lastColumn: true });
  });

  it('writes only the flag it is given', async () => {
    const wb = await drawn();
    expect(wb.sheets[0]!.setTableStyle('Sales', { firstColumn: true })).toBe(
      true,
    );
    const out = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(out).toContain(
      '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>',
    );
    const back = await Workbook.read(await wb.write());
    expect(back.sheets[0]!.tables[0]!.style).toEqual({
      name: 'TableStyleMedium2',
      firstColumn: true,
      lastColumn: false,
      rowStripes: true,
      columnStripes: false,
    });
  });

  it('gives the table another style, and none at all', async () => {
    const wb = await drawn();
    wb.sheets[0]!.setTableStyle('Sales', 'TableStyleDark3');
    expect(
      (await part(await wb.write(), '/xl/tables/table1.xml')).match(
        /name="TableStyleDark3"/u,
      ),
    ).not.toBeNull();
    wb.sheets[0]!.setTableStyle('Sales', null);
    const out = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(out).toContain('<tableStyleInfo showFirstColumn="0"');
    expect(out).not.toContain('name="TableStyle');
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.tables[0]!.style,
    ).toMatchObject({ name: undefined });
  });

  it('says nothing is stuck, and no table is no change', async () => {
    const wb = await drawn();
    const ws = wb.sheets[0]!;
    expect(
      ws.whyTableStyleIsStuck('Sales', { rowStripes: false }),
    ).toBeUndefined();
    expect(
      ws.whyTableStyleIsStuck('Nope', { rowStripes: false }),
    ).toBeUndefined();
    expect(ws.setTableStyle('Nope', null)).toBe(false);
  });

  it('refuses a style name Excel does not know, changing nothing', async () => {
    const wb = await drawn();
    const was = await part(await wb.write(), '/xl/tables/table1.xml');
    const ws = wb.sheets[0]!;
    expect(ws.whyTableStyleIsStuck('Sales', 'Fancy')).toMatch(
      /must be a built-in one/u,
    );
    expect(() => ws.setTableStyle('Sales', 'Fancy')).toThrow(
      /must be a built-in one/u,
    );
    expect(() =>
      ws.setTableStyle('Sales', { name: 7 as unknown as string }),
    ).toThrow(/must be a built-in one/u);
    expect(() => ws.setTableStyle('Sales', 7 as unknown as string)).toThrow(
      TypeError,
    );
    expect(() =>
      ws.setTableStyle('Sales', { rowStripes: 1 as unknown as boolean }),
    ).toThrow(TypeError);
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toBe(was);
  });

  it('writes nothing when the table already says it', async () => {
    const wb = await drawn();
    const was = await part(await wb.write(), '/xl/tables/table1.xml');
    const ws = wb.sheets[0]!;
    expect(
      ws.setTableStyle('Sales', {
        name: 'TableStyleMedium2',
        rowStripes: true,
        firstColumn: false,
      }),
    ).toBe(true);
    expect(ws.whyTableStyleIsStuck('Sales', {})).toBeUndefined();
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toBe(was);
  });

  it('keeps the style a file names that xcelljs does not know', async () => {
    const { workbook } = await edited((xml) =>
      xml.replace('name="TableStyleMedium2"', 'name="MyOwnStyle"'),
    );
    const ws = workbook.sheets[0]!;
    expect(ws.tables[0]!.style!.name).toBe('MyOwnStyle');
    // The held name is not the one being set, so it is not checked.
    expect(
      ws.whyTableStyleIsStuck('Sales', { lastColumn: true }),
    ).toBeUndefined();
    ws.setTableStyle('Sales', { lastColumn: true });
    const out = await part(await workbook.write(), '/xl/tables/table1.xml');
    expect(out).toContain('name="MyOwnStyle"');
    expect(out).toContain('showLastColumn="1"');
  });

  it('gives a part with no tableStyleInfo one, where the schema puts it', async () => {
    // With an `<extLst>` where the schema puts it — after the style —
    // so the new element has to go in before it, not at the end.
    const { workbook } = await edited((xml) =>
      xml.replace(
        /<tableStyleInfo[^>]*\/>/u,
        '<extLst><ext uri="x"/></extLst>',
      ),
    );
    const ws = workbook.sheets[0]!;
    expect(ws.tables[0]!.style).toBeUndefined();
    // Excel bands the rows of a table whose part says nothing, so
    // asking for off is a change — and the new element spells every
    // flag out, since one that leaves a flag out says it is off.
    ws.setTableStyle('Sales', { rowStripes: false });
    expect(
      await part(await workbook.write(), '/xl/tables/table1.xml'),
    ).toContain(
      '<tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/>',
    );
    ws.setTableStyle('Sales', { name: 'TableStyleLight9', rowStripes: true });
    const out = await part(await workbook.write(), '/xl/tables/table1.xml');
    expect(out).toContain(
      '</tableColumns><tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0" name="TableStyleLight9"/><extLst>',
    );
    expect(
      (await Workbook.read(await workbook.write())).sheets[0]!.tables[0]!.style,
    ).toEqual({
      name: 'TableStyleLight9',
      firstColumn: false,
      lastColumn: false,
      rowStripes: true,
      columnStripes: false,
    });
  });

  it('puts a new one under the prefix the part binds', async () => {
    const { workbook } = await edited((xml) =>
      xml
        .replace(/<tableStyleInfo[^>]*\/>/u, '')
        .replace('<table xmlns=', `<table xmlns:alt="${NS_MAIN}" xmlns=`)
        .replace(/<table xmlns:alt="[^"]*" xmlns="[^"]*"/u, (open) =>
          open.replace(
            ' xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
            '',
          ),
        )
        .replace(
          /<(\/?)(table|tableColumns|tableColumn|autoFilter)([ />])/gu,
          '<$1alt:$2$3',
        ),
    );
    const ws = workbook.sheets[0]!;
    ws.setTableStyle('Sales', 'TableStyleDark3');
    const out = await part(await workbook.write(), '/xl/tables/table1.xml');
    // Banded rows survive the element going in: Excel draws a table
    // whose part says nothing with them, and an element that left the
    // flag out would turn them off.
    expect(out).toContain(
      '</alt:tableColumns><alt:tableStyleInfo name="TableStyleDark3" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></alt:table>',
    );
    expect(
      (await Workbook.read(await workbook.write())).sheets[0]!.tables[0]!.style!
        .name,
    ).toBe('TableStyleDark3');
  });

  it('reads a table part written in Strict OOXML, and writes nothing into it', async () => {
    // Strict is read-only: the part binds the
    // namespace this writes to nothing, so there is no name to put a
    // new element under — and reading must not stumble over that.
    const { workbook } = await edited((xml) =>
      xml.replaceAll(NS_MAIN, NS_MAIN_STRICT),
    );
    const ws = workbook.sheets[0]!;
    expect(ws.tables.map((table) => table.name)).toEqual(['Sales']);
    expect(ws.tables[0]!.style!.name).toBe('TableStyleMedium2');
    expect(ws.whyTableStyleIsStuck('Sales', 'TableStyleDark3')).toMatch(
      /written in Strict OOXML/u,
    );
    expect(() => ws.setTableStyle('Sales', 'TableStyleDark3')).toThrow(
      /written in Strict OOXML/u,
    );
  });

  it('says so when the part draws the table inside a compatibility branch', async () => {
    // `<mc:AlternateContent>` holds a style in each branch; a new one
    // beside it would give the table two, whichever branch is taken.
    const { workbook, was } = await edited((xml) =>
      xml.replace(
        /<tableStyleInfo[^>]*\/>/u,
        (held) =>
          `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x">${held}</mc:Choice><mc:Fallback>${held}</mc:Fallback></mc:AlternateContent>`,
      ),
    );
    const ws = workbook.sheets[0]!;
    expect(ws.tables[0]!.style).toBeUndefined();
    expect(ws.whyTableStyleIsStuck('Sales', 'TableStyleDark3')).toMatch(
      /somewhere xcelljs does not write/u,
    );
    expect(() => ws.setTableStyle('Sales', 'TableStyleDark3')).toThrow(
      /somewhere xcelljs does not write/u,
    );
    expect(await part(await workbook.write(), '/xl/tables/table1.xml')).toBe(
      was,
    );
  });

  it('says so when the part says it twice', async () => {
    const { workbook } = await edited((xml) =>
      xml.replace(/<tableStyleInfo[^>]*\/>/u, (held) => held + held),
    );
    expect(
      workbook.sheets[0]!.whyTableStyleIsStuck('Sales', 'TableStyleDark3'),
    ).toMatch(/more than once/u);
  });

  it('says so when the part has nowhere to put one', async () => {
    const { workbook } = await edited((xml) =>
      xml
        .replace(/<tableStyleInfo[^>]*\/>/u, '')
        .replace(/<tableColumns.*<\/tableColumns>/su, ''),
    );
    const ws = workbook.sheets[0]!;
    expect(ws.whyTableStyleIsStuck('Sales', 'TableStyleDark3')).toMatch(
      /nowhere to say how the table is drawn/u,
    );
    expect(() => ws.setTableStyle('Sales', 'TableStyleDark3')).toThrow(
      /nowhere to say how the table is drawn/u,
    );
  });
});

describe('whether a table has a header row', () => {
  /** A table with a header row and a totals row, read back from a file. */
  async function headed(): Promise<Workbook> {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(2, 2).value = 'Q1';
    ws.cell(2, 3).value = 'Q2';
    for (let r = 3; r <= 4; r++) {
      ws.cell(r, 2).value = r;
      ws.cell(r, 3).value = r * 2;
    }
    ws.addTable({
      name: 'T',
      ref: 'B2:C5',
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsLabel: 'All' },
        { name: 'Q2', totalsFunction: 'sum' },
      ],
    });
    return await Workbook.read(await wb.write());
  }

  /** `headed()` with its table part edited on the way back in. */
  async function edited(change: (xml: string) => string): Promise<Workbook> {
    const wb = await headed();
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const now = change(xml);
    expect(now).not.toBe(xml);
    pkg.setPart(name, utf8Encode(now));
    return await Workbook.read(await pkg.write());
  }

  it('hides the header row, emptying its cells and keeping the names', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    expect(ws.setTableHeaderRow('T', false)).toBe(true);
    expect(ws.tables[0]).toMatchObject({
      ref: 'B3:C5',
      headerRow: false,
      columns: ['Q1', 'Q2'],
      autoFilter: false,
    });
    // The data stays where it stands: only the header cells are emptied.
    expect(ws.cell(2, 2).value).toEqual({ kind: 'empty' });
    expect(ws.cell(2, 3).value).toEqual({ kind: 'empty' });
    expect(ws.cell(3, 2).value).toEqual({ kind: 'number', value: 3 });
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain('ref="B3:C5"');
    expect(text).toContain('headerRowCount="0"');
    // Excel repairs a table with no header row that keeps its filter
    // (16.115.2, measured 2026-12-15).
    expect(text).not.toContain('<autoFilter');
    // The names live on in the part, so showing it again brings them back.
    expect(text).toContain('name="Q1"');
    expect(text).toContain('name="Q2"');
  });

  it('shows it again, writing the names back over the row it takes', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    ws.setTableHeaderRow('T', false);
    expect(ws.setTableHeaderRow('T', true)).toBe(true);
    expect(ws.tables[0]).toMatchObject({ ref: 'B2:C5', headerRow: true });
    expect(ws.cell(2, 2).value).toEqual({ kind: 'string', value: 'Q1' });
    expect(ws.cell(2, 3).value).toEqual({ kind: 'string', value: 'Q2' });
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain('ref="B2:C5"');
    // Written out, since ExcelJS reads a part without it as headerless.
    expect(text).toContain('headerRowCount="1"');
    // The totals row is untouched throughout.
    expect(ws.cell(5, 2).value).toEqual({ kind: 'string', value: 'All' });
  });

  it('answers for a table that is not there, and for one already that way', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    expect(ws.setTableHeaderRow('Nope', false)).toBe(false);
    expect(ws.whyTableHeaderRowIsStuck('Nope', false)).toBeUndefined();
    expect(ws.setTableHeaderRow('T', true)).toBe(true);
    expect(ws.whyTableHeaderRowIsStuck('T', true)).toBeUndefined();
    expect(ws.tables[0]!.ref).toBe('B2:C5');
  });

  it('writes a table made here without reading a part first', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(2, 2).value = 'Q1';
    ws.cell(3, 2).value = 1;
    ws.addTable({ name: 'T', ref: 'B2:B3' });
    expect(ws.setTableHeaderRow('T', false)).toBe(true);
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain('ref="B3"');
    expect(text).toContain('headerRowCount="0"');
  });

  it('shows one on a table made without a header row', async () => {
    // The row it takes holds no cell at all, not even an emptied one.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (const r of [3, 4]) ws.cell(r, 2).value = r;
    ws.addTable({ name: 'T', ref: 'B3:B4', headerRow: false });
    expect(ws.setTableHeaderRow('T', true)).toBe(true);
    expect(ws.cell(2, 2).value).toEqual({ kind: 'string', value: 'Column1' });
    expect(ws.tables[0]!.ref).toBe('B2:B4');
  });

  it('refuses taking in a row that is not empty', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    ws.setTableHeaderRow('T', false);
    ws.cell(2, 3).value = 'mine';
    expect(ws.whyTableHeaderRowIsStuck('T', true)).toMatch(
      /the header cell C2 is not empty/u,
    );
  });

  it('refuses hiding it over a header cell that does not hold its name', async () => {
    const wb = await edited((xml) => xml.replace('name="Q2"', 'name="Other"'));
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /the header cell C2 does not hold column "Other"/u,
    );
  });

  it('refuses hiding it over a header cell the sheet does not hold', async () => {
    const wb = await headed();
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/worksheets/sheet1.xml';
    pkg.setPart(
      name,
      utf8Encode(
        utf8Decode(await pkg.read(name)).replace(
          /<c r="C2"[^>]*>.*?<\/c>/su,
          '',
        ),
      ),
    );
    const back = await Workbook.read(await pkg.write());
    expect(back.sheets[0]!.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /the header cell C2 does not hold column "Q2"/u,
    );
  });

  it('refuses a table that starts on the first row of the sheet', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 1;
    ws.cell(2, 1).value = 2;
    ws.addTable({ name: 'T', ref: 'A1:A2', headerRow: false });
    expect(ws.whyTableHeaderRowIsStuck('T', true)).toMatch(
      /starts on the first row of the sheet/u,
    );
  });

  it('refuses taking in a row an array formula reaches into', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    ws.setTableHeaderRow('T', false);
    ws.cell(2, 1).value = {
      kind: 'formula',
      formula: 'ROW(A2:B2)',
      array: { ref: 'A2:B2' },
    };
    expect(ws.whyTableHeaderRowIsStuck('T', true)).toMatch(
      /B2 is inside the array formula A2:B2/u,
    );
  });

  it('refuses hiding it while the table is filtered', async () => {
    const wb = await edited((xml) =>
      xml.replace(
        /<autoFilter[^>]*\/>/u,
        '<autoFilter ref="B2:C4"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /table "T" is filtered, which hiding its header row would take with it/u,
    );
  });

  it('lets a filter that only hides its buttons go with the row', async () => {
    // ExcelJS writes one for every column (4.4.0, measured 2026-12-15),
    // and a table with no header row draws no buttons anyway.
    const wb = await edited((xml) =>
      xml.replace(
        /<autoFilter[^>]*\/>/u,
        '<autoFilter ref="B2:C4"><filterColumn colId="0" hiddenButton="1"/></autoFilter>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toBeUndefined();
    expect(ws.setTableHeaderRow('T', false)).toBe(true);
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).not.toContain('<autoFilter');
  });

  it('refuses hiding it while the filter holds something else', async () => {
    const wb = await edited((xml) =>
      xml.replace(
        /<autoFilter[^>]*\/>/u,
        '<autoFilter ref="B2:C4"><extLst/></autoFilter>',
      ),
    );
    expect(wb.sheets[0]!.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /table "T" is filtered/u,
    );
  });

  it('hides it on a table whose part holds no filter at all', async () => {
    const wb = await edited((xml) => xml.replace(/<autoFilter[^>]*\/>/u, ''));
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toBeUndefined();
    expect(ws.setTableHeaderRow('T', false)).toBe(true);
    expect(ws.tables[0]!.ref).toBe('B3:C5');
  });

  it('refuses hiding it while the table is sorted', async () => {
    const wb = await edited((xml) =>
      xml.replace(
        '<tableColumns',
        '<sortState ref="B3:C4"><sortCondition ref="B3:B4"/></sortState><tableColumns',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /table "T" holds a sort state/u,
    );
  });

  it('refuses hiding it while a formula reads the header row', async () => {
    // Excel reads `[[#Headers],[Q1]]` on a table with no header row as
    // `#REF!` (16.115.2, measured 2026-12-15).
    const wb = await headed();
    const ws = wb.sheet('S')!;
    ws.cell(1, 5).value = { kind: 'formula', formula: 'T[[#Headers],[Q1]]' };
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /cell S!E1 reads the header row of table "T"/u,
    );
  });

  it('refuses hiding it while a name or a formula inside it reads the row', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    // Inside the table the reference says no name, as `tableReference`
    // reads it; the header row's own cells are left out.
    ws.cell(4, 3).value = {
      kind: 'formula',
      formula: 'SUM([[#Headers],[Q1]])',
    };
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /cell S!C4 reads the header row of table "T"/u,
    );
    ws.cell(4, 3).value = 8;
    wb.setName('Head', "'S'!$A$1");
    wb.setName('Reads', 'T[[#Headers],[Q1]]');
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /the name "Reads" reads the header row of table "T"/u,
    );
  });

  it('refuses hiding it while a column formula reads the row', async () => {
    const wb = await edited((xml) =>
      xml.replace(
        '<tableColumn id="1" name="Q1" totalsRowLabel="All"/>',
        '<tableColumn id="1" name="Q1" totalsRowLabel="All"><calculatedColumnFormula>SUM([[#Headers],[Q2]])</calculatedColumnFormula></tableColumn>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /a column formula of the table itself reads the header row of table "T"/u,
    );
  });

  it('refuses hiding it while another table calculates a column from it', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    ws.cell(2, 6).value = 'x';
    ws.cell(3, 6).value = 1;
    ws.addTable({ name: 'U', ref: 'F2:F3', columns: ['x'] });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table2.xml';
    pkg.setPart(
      name,
      utf8Encode(
        utf8Decode(await pkg.read(name)).replace(
          '<tableColumn id="1" name="x"/>',
          '<tableColumn id="1" name="x"><calculatedColumnFormula>SUM(T[[#Headers],[Q2]])</calculatedColumnFormula></tableColumn>',
        ),
      ),
    );
    const again = await Workbook.read(await pkg.write());
    expect(again.sheets[0]!.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /the column formula of table "U" reads the header row of table "T"/u,
    );
  });

  it("is held back by none of the table's own totals formulas", async () => {
    // Unlike the totals row, which carries them off, a totals formula
    // stays where it is while the header goes — so it is no reason to
    // refuse, and a `#Totals` reference in one is none either.
    const wb = await headed();
    const ws = wb.sheet('S')!;
    ws.setTableTotal('T', 0, { totalsFormula: 'T[[#Totals],[Q2]]*2' });
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toBeUndefined();
    expect(ws.setTableHeaderRow('T', false)).toBe(true);
    expect(ws.cell(5, 2).value).toEqual({
      kind: 'formula',
      formula: 'T[[#Totals],[Q2]]*2',
    });
  });

  it('reads headerRowCount the way Excel reads it', async () => {
    // `"00"` is zero as surely as `"0"` is, and a part that says one
    // has no header row: hiding one would take a data row. A spelling
    // Excel does not read is the part's default instead — see below.
    for (const said of ['0', '00']) {
      const wb = await edited((xml) =>
        xml.replace('headerRowCount="1"', `headerRowCount="${said}"`),
      );
      const ws = wb.sheets[0]!;
      expect(ws.tables[0]!.headerRow).toBe(false);
      // Already that way, so nothing is touched.
      expect(ws.setTableHeaderRow('T', false)).toBe(true);
      expect(ws.tables[0]!.ref).toBe('B2:C5');
    }
    // One Excel does not read is the part's default, and that is more
    // than the schema's type would say. The last three were opened and
    // Excel drew the header row for each (16.118, macOS, 2026-12-22);
    // the first five it never read as a count here either.
    for (const said of ['', 'none', '0x0', '1e0', '-1', ' 0 ', '+0', '-0']) {
      const wb = await edited((xml) =>
        xml.replace('headerRowCount="1"', `headerRowCount="${said}"`),
      );
      expect(wb.sheets[0]!.tables[0]!.headerRow).toBe(true);
    }
  });

  it('reads totalsRowCount the way Excel reads it', async () => {
    for (const [said, totalsRow] of [
      ['01', true],
      ['00', false],
      // Not read, so the part's default, which is no totals row. This
      // is the half the header spellings cannot settle: there the
      // default is 1, so falling back and reading a one look alike.
      // Asked where the totals row was, Excel 16.118 put one at row 4
      // for `1` and had none for `" 1 "` or `"+1"` (macOS,
      // 2026-12-22).
      [' 1 ', false],
      [' 0 ', false],
      ['-0', false],
      ['none', false],
      ['-1', false],
    ] as const) {
      const wb = await edited((xml) =>
        xml.replace('totalsRowCount="1"', `totalsRowCount="${said}"`),
      );
      expect(wb.sheets[0]!.tables[0]!.totalsRow).toBe(totalsRow);
    }
  });

  it('refuses hiding it on a part holding markup it does not model', async () => {
    // A filter can stand inside a compatibility wrapper, where nothing
    // here reads it — and keeping one with no header row is the file
    // Excel repairs.
    const wb = await edited((xml) =>
      xml.replace(
        /<autoFilter[^>]*\/>/u,
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><autoFilter ref="B2:C4"><filterColumn colId="0"><filters><filter val="4"/></filters></filterColumn></autoFilter></mc:Choice><mc:Fallback><autoFilter ref="B2:C4"/></mc:Fallback></mc:AlternateContent>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /holds markup xcelljs does not model, which may hold its filter/u,
    );
    expect(() => ws.setTableHeaderRow('T', false)).toThrow(
      /holds markup xcelljs does not model/u,
    );
    // Nothing was written: the part is still the one it was read as.
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toContain(
      '<filter val="4"/>',
    );
  });

  it('refuses a toggle on a part naming fewer columns than it covers', async () => {
    // Columns can stand inside a compatibility wrapper too, and then
    // there is no name to write in the row or to look for in it.
    const wb = await edited((xml) =>
      xml.replace(
        /<tableColumns.*?<\/tableColumns>/su,
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><tableColumns count="2"><tableColumn id="1" name="Q1"/><tableColumn id="2" name="Q2"/></tableColumns></mc:Choice></mc:AlternateContent>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.tables[0]!.columns).toEqual([]);
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /names 0 of its 2 columns, so its header row cannot be written/u,
    );
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /names 0 of its 2 columns, so its totals row cannot be written/u,
    );
  });

  it('refuses hiding the totals row on a table with no data row either', async () => {
    // ExcelJS writes a header row and a totals row over no data at all
    // for `rows: []` (4.4.0, measured 2026-12-15); hiding either would
    // leave an upside-down range in the file.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(2, 2).value = 'Q1';
    ws.cell(3, 2).value = 1;
    ws.addTable({ name: 'T', ref: 'B2:B4', totalsRow: true });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    pkg.setPart(
      name,
      utf8Encode(utf8Decode(await pkg.read(name)).replaceAll('B2:B4', 'B2:B3')),
    );
    const back = await Workbook.read(await pkg.write());
    expect(back.sheets[0]!.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /has no data row beside its totals row/u,
    );
  });

  it('refuses hiding it on a table that has no data row under it', async () => {
    // ExcelJS writes one for `rows: []` (4.4.0, measured 2026-12-15);
    // hiding the header row would leave a table with nothing in it, and
    // an upside-down range in the file.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(2, 2).value = 'Q1';
    ws.cell(3, 2).value = 1;
    ws.addTable({ name: 'T', ref: 'B2:B3' });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    pkg.setPart(
      name,
      utf8Encode(utf8Decode(await pkg.read(name)).replaceAll('B2:B3', 'B2:B2')),
    );
    const back = await Workbook.read(await pkg.write());
    expect(back.sheets[0]!.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /has no data row beside its header row/u,
    );
  });

  it('refuses a toggle that is not true or false', async () => {
    const wb = await headed();
    const ws = wb.sheet('S')!;
    const loose = ws as unknown as {
      setTableHeaderRow: (name: string, on: unknown) => boolean;
      whyTableHeaderRowIsStuck: (name: string, on: unknown) => string;
      setTableTotalsRow: (name: string, on: unknown) => boolean;
    };
    // `1` is neither what the table says nor what it is asked to say, so
    // it would write the row and leave the flag the other way.
    expect(() => loose.setTableHeaderRow('T', 1)).toThrow(
      /headerRow must be true or false/u,
    );
    expect(() => loose.whyTableHeaderRowIsStuck('T', 1)).toThrow(
      /headerRow must be true or false/u,
    );
    expect(() => loose.setTableTotalsRow('T', 1)).toThrow(
      /totalsRow must be true or false/u,
    );
    expect(ws.tables[0]!.ref).toBe('B2:C5');
  });

  it('refuses a resize on a workbook written in Strict OOXML', async () => {
    const wb = await headed();
    const pkg = await OpcPackage.open(await wb.write());
    for (const name of [
      '/xl/workbook.xml',
      '/xl/worksheets/sheet1.xml',
      '/xl/tables/table1.xml',
    ])
      pkg.setPart(
        name,
        utf8Encode(
          utf8Decode(await pkg.read(name)).replaceAll(NS_MAIN, NS_MAIN_STRICT),
        ),
      );
    const strict = await Workbook.read(await pkg.write());
    const ws = strict.sheets[0]!;
    // A resize writes the table part again with a new `ref` and the
    // sheet with the cells it moves, so it is turned down here rather
    // than when the file is saved.
    expect(() => ws.resizeTable('T', 'B2:C6')).toThrow(
      /editing Strict OOXML workbooks is not supported/u,
    );
    expect(ws.tables[0]!.ref).toBe('B2:C5');
    expect(ws.resizeTable('Nope', 'B2:C6')).toBe(false);
    expect(await strict.write()).toBeInstanceOf(Uint8Array);
  });

  it('refuses a toggle on a workbook written in Strict OOXML', async () => {
    const wb = await headed();
    const pkg = await OpcPackage.open(await wb.write());
    for (const name of [
      '/xl/workbook.xml',
      '/xl/worksheets/sheet1.xml',
      '/xl/tables/table1.xml',
    ])
      pkg.setPart(
        name,
        utf8Encode(
          utf8Decode(await pkg.read(name)).replaceAll(NS_MAIN, NS_MAIN_STRICT),
        ),
      );
    const strict = await Workbook.read(await pkg.write());
    const ws = strict.sheets[0]!;
    expect(ws.whyTableHeaderRowIsStuck('T', false)).toMatch(
      /editing Strict OOXML workbooks is not supported/u,
    );
    expect(() => ws.setTableHeaderRow('T', false)).toThrow(
      /editing Strict OOXML workbooks is not supported/u,
    );
    expect(ws.tables[0]!.ref).toBe('B2:C5');
    expect(await strict.write()).toBeInstanceOf(Uint8Array);
  });
});

describe('whether a table has a totals row', () => {
  /** A table with a totals row, read back from a file. */
  async function totalled(): Promise<Workbook> {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(2, 2).value = 'Q1';
    ws.cell(2, 3).value = 'Q2';
    for (let r = 3; r <= 4; r++) {
      ws.cell(r, 2).value = r;
      ws.cell(r, 3).value = r * 2;
    }
    ws.addTable({
      name: 'T',
      ref: 'B2:C5',
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsLabel: 'All' },
        { name: 'Q2', totalsFunction: 'sum' },
      ],
    });
    return await Workbook.read(await wb.write());
  }

  it('hides the totals row, emptying its cells and keeping what they say', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    expect(ws.setTableTotalsRow('T', false)).toBe(true);
    expect(ws.tables[0]).toMatchObject({
      ref: 'B2:C4',
      totalsRow: false,
      totals: [{ label: 'All' }, { function: 'sum' }],
    });
    expect(ws.cell(5, 2).value).toEqual({ kind: 'empty' });
    expect(ws.cell(5, 3).value).toEqual({ kind: 'empty' });
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain('ref="B2:C4"');
    expect(text).toContain('totalsRowShown="1"');
    expect(text).not.toContain('totalsRowCount');
    // What the columns total is kept, so showing it again brings it back.
    expect(text).toContain('totalsRowLabel="All"');
    expect(text).toContain('totalsRowFunction="sum"');
  });

  it('shows it again, filling the cells from what the columns say', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.setTableTotalsRow('T', false);
    const again = await Workbook.read(await wb.write());
    const sheet = again.sheet('S')!;
    expect(sheet.setTableTotalsRow('T', true)).toBe(true);
    expect(sheet.tables[0]).toMatchObject({ ref: 'B2:C5', totalsRow: true });
    expect(sheet.cell(5, 2).value).toEqual({ kind: 'string', value: 'All' });
    expect(sheet.cell(5, 3).value).toEqual({
      kind: 'formula',
      formula: 'SUBTOTAL(109,T[Q2])',
    });
    const text = await part(await again.write(), '/xl/tables/table1.xml');
    expect(text).toContain('totalsRowCount="1"');
    expect(text).not.toContain('totalsRowShown');
  });

  it('says nothing is stuck, and no table is no change', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toBeUndefined();
    // A table already the way it is asked for is left alone.
    expect(ws.whyTableTotalsRowIsStuck('T', true)).toBeUndefined();
    const bytes = await wb.write();
    expect(ws.setTableTotalsRow('T', true)).toBe(true);
    expect(await wb.write()).toEqual(bytes);
    expect(ws.setTableTotalsRow('Other', false)).toBe(false);
    expect(ws.whyTableTotalsRowIsStuck('Other', false)).toBeUndefined();
  });

  it('refuses a row that is not empty, changing nothing', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.setTableTotalsRow('T', false);
    ws.cell(5, 3).value = 'mine';
    const bytes = await wb.write();
    expect(ws.whyTableTotalsRowIsStuck('T', true)).toMatch(
      /the totals cell C5 is not empty/u,
    );
    expect(() => ws.setTableTotalsRow('T', true)).toThrow(
      /the totals cell C5 is not empty/u,
    );
    expect(await wb.write()).toEqual(bytes);
  });

  it('refuses a row another table or a merge stands in', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.setTableTotalsRow('T', false);
    ws.merge('B5:C5');
    expect(ws.whyTableTotalsRowIsStuck('T', true)).toMatch(
      /overlaps the merged range B5:C5/u,
    );
  });

  it('refuses hiding it while a structured reference reads it', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    const other = wb.addSheet('U');
    other.cell(1, 1).value = {
      kind: 'formula',
      formula: 'SUM(T[[#Totals],[Q2]])',
    };
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /cell U!A1 reads the totals row of table "T"/u,
    );
    // A reference to the column, or to the cell itself, is left alone:
    // neither is left as `#REF!`.
    other.cell(1, 1).value = { kind: 'formula', formula: 'SUM(T[Q2])' };
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toBeUndefined();
  });

  it('refuses hiding it while a defined name reads it', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    // A name that reads something else is passed over.
    wb.setName('Elsewhere', "'S'!$A$1");
    wb.setName('Footer', 'T[[#Totals],[Q1]]');
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /the name "Footer" reads the totals row of table "T"/u,
    );
  });

  it('shows one on a table made here, whose columns total nothing', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'a';
    ws.cell(2, 1).value = 1;
    ws.addTable({ name: 'T', ref: 'A1:A2' });
    expect(ws.setTableTotalsRow('T', true)).toBe(true);
    expect(ws.tables[0]).toMatchObject({ ref: 'A1:A3', totalsRow: true });
    // Nothing to put there, so the cell is left as it was.
    expect(ws.cell(3, 1).value).toEqual({ kind: 'empty' });
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain('totalsRowCount="1"');
    expect(text).toContain('ref="A1:A3"');
    // The filter stays on the header and data rows, off the totals row.
    expect(text).toContain('<autoFilter ref="A1:A2"/>');
  });

  it('refuses hiding one the core is asked about first', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.cell(1, 6).value = {
      kind: 'formula',
      formula: 'T[[#Totals],[Q1]]',
    };
    const bytes = await wb.write();
    expect(() => ws.setTableTotalsRow('T', false)).toThrow(
      /cell S!F1 reads the totals row of table "T", which hiding it would leave as #REF!/u,
    );
    expect(await wb.write()).toEqual(bytes);
  });

  it('refuses showing one over a cell an array formula fills', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.setTableTotalsRow('T', false);
    // The anchor stands outside the table; its range reaches into the
    // row the totals row would take, whose cells are empty all the same.
    ws.cell(5, 1).value = {
      kind: 'formula',
      formula: 'ROW(A5:C5)',
      array: { ref: 'A5:C5' },
    };
    const bytes = await wb.write();
    expect(ws.whyTableTotalsRowIsStuck('T', true)).toMatch(
      /B5 is inside the array formula A5:C5/u,
    );
    expect(() => ws.setTableTotalsRow('T', true)).toThrow(
      /B5 is inside the array formula A5:C5/u,
    );
    expect(await wb.write()).toEqual(bytes);
  });

  /** The table's part again, with `change` applied to its text. */
  async function edited(change: (xml: string) => string): Promise<Workbook> {
    const wb = await totalled();
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const now = change(xml);
    expect(now).not.toBe(xml);
    pkg.setPart(name, utf8Encode(now));
    return await Workbook.read(await pkg.write());
  }

  it('writes into a part in Strict OOXML without leaving it', async () => {
    // Only the root tag's own attributes change, so there is no element
    // to put under a namespace the part does not bind: the part stays
    // Strict, as it does for a rename.
    const wb = await edited((xml) => xml.replaceAll(NS_MAIN, NS_MAIN_STRICT));
    const ws = wb.sheets[0]!;
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toBeUndefined();
    expect(ws.setTableTotalsRow('T', false)).toBe(true);
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain(NS_MAIN_STRICT);
    expect(text).not.toContain(NS_MAIN);
    expect(text).toContain('ref="B2:C4"');
    expect(text).toContain('totalsRowShown="1"');
  });

  it('writes into a part that binds the namespace to a prefix', async () => {
    const wb = await edited((xml) =>
      xml
        .replaceAll(
          /<(\/?)(table|tableColumns|tableColumn|autoFilter|tableStyleInfo)\b/gu,
          '<$1x:$2',
        )
        .replace(
          `<x:table xmlns="${NS_MAIN}"`,
          `<x:table xmlns:x="${NS_MAIN}"`,
        ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.setTableTotalsRow('T', false)).toBe(true);
    const text = await part(await wb.write(), '/xl/tables/table1.xml');
    expect(text).toContain('<x:table xmlns:x=');
    expect(text).toContain('ref="B2:C4"');
    expect(text).toContain('totalsRowShown="1"');
  });

  it('lets the table be resized once its totals row is hidden', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.setTableTotalsRow('T', false);
    // The model still says what each column totals; the table is just a
    // table with no totals row now, so it can grow again.
    ws.cell(5, 2).value = 5;
    ws.cell(5, 3).value = 6;
    expect(ws.resizeTable('T', 'B2:C5')).toBe(true);
    expect(ws.tables[0]).toMatchObject({ ref: 'B2:C5', totalsRow: false });
    const again = await Workbook.read(await wb.write());
    expect(again.sheet('S')!.tables[0]).toMatchObject({
      ref: 'B2:C5',
      totals: [{ label: 'All' }, { function: 'sum' }],
    });
  });

  it('refuses hiding it while a formula inside the table reads it', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    // Inside the table a structured reference leaves the name out.
    ws.cell(3, 2).value = { kind: 'formula', formula: 'SUM([[#Totals],[Q2]])' };
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /cell S!B3 reads the totals row of table "T"/u,
    );
  });

  it('refuses hiding it while another table calculates a column from it', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    ws.cell(2, 6).value = 'x';
    ws.cell(2, 7).value = 'y';
    ws.cell(3, 6).value = 1;
    ws.cell(3, 7).value = 2;
    ws.addTable({ name: 'U', ref: 'F2:G3', columns: ['x', 'y'] });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table2.xml';
    // A column formula is the part's own: a table whose rows are all
    // its first row has no cell saying it.
    pkg.setPart(
      name,
      utf8Encode(
        utf8Decode(await pkg.read(name))
          // One that reads something else is passed over.
          .replace(
            '<tableColumn id="1" name="x"/>',
            '<tableColumn id="1" name="x"><calculatedColumnFormula>SUM(T[Q2])</calculatedColumnFormula></tableColumn>',
          )
          .replace(
            '<tableColumn id="2" name="y"/>',
            '<tableColumn id="2" name="y"><calculatedColumnFormula>SUM(T[[#Totals],[Q2]])</calculatedColumnFormula></tableColumn>',
          ),
      ),
    );
    const again = await Workbook.read(await pkg.write());
    expect(again.sheets[0]!.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /the column formula of table "U" reads the totals row of table "T"/u,
    );
  });

  it('refuses hiding it while the table itself calculates a column from it', async () => {
    // A calculated column of the table's own goes on filling rows added
    // later, and the part can be the only place it is said: a file may
    // hold the formula with plain numbers in the cells.
    const wb = await edited((xml) =>
      xml.replace(
        '<tableColumn id="1" name="Q1" totalsRowLabel="All"/>',
        '<tableColumn id="1" name="Q1" totalsRowLabel="All"><calculatedColumnFormula>SUM([[#Totals],[Q2]])</calculatedColumnFormula></tableColumn>',
      ),
    );
    expect(wb.sheets[0]!.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /a column formula of the table itself reads the totals row of table "T"/u,
    );
  });

  it('refuses taking in a row an array formula reaches into', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    // Its columns total nothing, so the toggle writes no cell in the
    // row it takes — and B5 is a member cell with nothing in it.
    ws.setTableTotal('T', 0, undefined);
    ws.setTableTotal('T', 1, undefined);
    ws.setTableTotalsRow('T', false);
    ws.cell(5, 1).value = {
      kind: 'formula',
      formula: 'ROW(A5:B5)',
      array: { ref: 'A5:B5' },
    };
    expect(ws.whyTableTotalsRowIsStuck('T', true)).toMatch(
      /B5 is inside the array formula A5:B5/u,
    );
  });

  it('refuses hiding it when a custom total is written in the cell alone', async () => {
    // ExcelJS writes `totalsRowFunction="custom"` and keeps the formula
    // in the cell only (4.4.0, measured 2026-12-15).
    const wb = await edited((xml) =>
      xml.replace(
        /<tableColumn id="2"[^>]*\/>/u,
        '<tableColumn id="2" name="Q2" totalsRowFunction="custom"/>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.tables[0]!.totals![1]).toEqual({ function: 'custom' });
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /the totals cell C5 holds something the table part does not say/u,
    );
  });

  it('refuses hiding it over a totals cell holding a value of its own', async () => {
    // ExcelJS lets a value be put straight into the totals row while
    // the column totals nothing (4.4.0, measured 2026-12-15); the part
    // says nothing about it, so showing the row again could not bring
    // it back.
    const wb = await edited((xml) =>
      xml.replace(
        /<tableColumn id="2"[^>]*\/>/u,
        '<tableColumn id="2" name="Q2"/>',
      ),
    );
    const ws = wb.sheets[0]!;
    expect(ws.tables[0]!.totals![1]).toBeUndefined();
    expect(ws.cell(5, 3).value).toMatchObject({ kind: 'formula' });
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /the totals cell C5 holds something the table part does not say/u,
    );
    // Cleared, it hides.
    ws.cell(5, 3).value = undefined;
    expect(ws.setTableTotalsRow('T', false)).toBe(true);
  });

  it('hides it while a total of the row reads another', async () => {
    const wb = await totalled();
    const ws = wb.sheet('S')!;
    // A ratio total: it goes and comes back with the row, so it is no
    // reason to refuse.
    ws.setTableTotal('T', 0, { totalsFormula: 'T[[#Totals],[Q2]]/2' });
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toBeUndefined();
    expect(ws.setTableTotalsRow('T', false)).toBe(true);
    expect(ws.setTableTotalsRow('T', true)).toBe(true);
    expect(ws.cell(5, 2).value).toEqual({
      kind: 'formula',
      formula: 'T[[#Totals],[Q2]]/2',
    });
  });

  it('writes no totals cell for a custom total the part does not hold', async () => {
    // A part can arrive saying it with no totals row of its own: then
    // showing one has nothing to put there, and the part goes on
    // saying it rather than the file being left with a broken cell.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(2, 2).value = 'Q1';
    ws.cell(2, 3).value = 'Q2';
    for (let r = 3; r <= 4; r++) {
      ws.cell(r, 2).value = r;
      ws.cell(r, 3).value = r * 2;
    }
    ws.addTable({ name: 'T', ref: 'B2:C4', columns: ['Q1', 'Q2'] });
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    pkg.setPart(
      name,
      utf8Encode(
        utf8Decode(await pkg.read(name)).replace(
          '<tableColumn id="2" name="Q2"/>',
          '<tableColumn id="2" name="Q2" totalsRowFunction="custom"/>',
        ),
      ),
    );
    const again = await Workbook.read(await pkg.write());
    const sheet = again.sheet('S')!;
    expect(sheet.tables[0]!.totals![1]).toEqual({ function: 'custom' });
    expect(sheet.setTableTotalsRow('T', true)).toBe(true);
    expect(sheet.cell(5, 3).value).toEqual({ kind: 'empty' });
    const text = await part(await again.write(), '/xl/tables/table1.xml');
    expect(text).toContain('totalsRowFunction="custom"');
    expect(text).toContain('ref="B2:C5"');
  });

  it('refuses a toggle on a workbook written in Strict OOXML', async () => {
    const wb = await totalled();
    const pkg = await OpcPackage.open(await wb.write());
    for (const name of [
      '/xl/workbook.xml',
      '/xl/worksheets/sheet1.xml',
      '/xl/tables/table1.xml',
    ])
      pkg.setPart(
        name,
        utf8Encode(
          utf8Decode(await pkg.read(name)).replaceAll(NS_MAIN, NS_MAIN_STRICT),
        ),
      );
    const strict = await Workbook.read(await pkg.write());
    const ws = strict.sheets[0]!;
    // Turned down before the table or a cell is touched, so the file is
    // still the one it was read as.
    expect(ws.whyTableTotalsRowIsStuck('T', false)).toMatch(
      /editing Strict OOXML workbooks is not supported/u,
    );
    expect(() => ws.setTableTotalsRow('T', false)).toThrow(
      /editing Strict OOXML workbooks is not supported/u,
    );
    expect(ws.tables[0]!.ref).toBe('B2:C5');
    expect(await strict.write()).toBeInstanceOf(Uint8Array);
  });

  it('refuses a table that ends on the last row of the sheet', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell(1_048_575, 1).value = 'a';
    ws.cell(1_048_576, 1).value = 1;
    ws.addTable({ name: 'T', ref: 'A1048575:A1048576' });
    expect(ws.whyTableTotalsRowIsStuck('T', true)).toMatch(
      /ends on the last row of the sheet/u,
    );
  });
});

describe('a table column’s filter button', () => {
  /** A three-column table with a filter, on a sheet with its cells filled. */
  const built = (over: Record<string, unknown> = {}) => {
    const { wb, ws } = filled(['a', 'b', 'c']);
    ws.addTable({
      name: 'T',
      ref: 'A1:C4',
      columns: [
        { name: 'a' },
        { name: 'b', filterButton: false },
        { name: 'c' },
      ],
      ...over,
    });
    return { wb, ws };
  };

  it('writes the buttons each column asked for', async () => {
    const { wb, ws } = built();
    expect(ws.tables[0]!.buttons).toEqual([true, false, true]);
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
  });

  it('draws them all where no column says otherwise', () => {
    const { ws } = built({ columns: ['a', 'b', 'c'] });
    expect(ws.tables[0]!.buttons).toEqual([true, true, true]);
  });

  it('draws none where the table has no filter', () => {
    const { ws } = built({ autoFilter: false });
    expect(ws.tables[0]!.buttons).toEqual([false, false, false]);
  });

  it('refuses a filterButton that is not a flag', () => {
    const { ws } = filled(['a', 'b']);
    expect(() =>
      ws.addTable({
        name: 'T',
        ref: 'A1:B4',
        columns: [{ name: 'a', filterButton: 1 as unknown as boolean }, 'b'],
      }),
    ).toThrow(/columns\[0\]\.filterButton/);
  });

  it('shows and hides one, and says so again when asked twice', async () => {
    const { wb, ws } = built();
    expect(ws.setTableFilterButton('t', 1, true)).toBe(true);
    expect(ws.tables[0]!.buttons).toEqual([true, true, true]);
    // Already the way it is asked for: nothing is written.
    expect(ws.setTableFilterButton('T', 1, true)).toBe(true);
    expect(ws.whyTableFilterButtonIsStuck('T', 1, true)).toBeUndefined();
    // Nothing stands in the way of this one; it is simply not done yet.
    expect(ws.whyTableFilterButtonIsStuck('T', 2, false)).toBeUndefined();
    expect(ws.setTableFilterButton('T', 0, false)).toBe(true);
    expect(await part(await wb.write(), '/xl/tables/table1.xml')).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
  });

  it('answers for a table or a column that is not there', () => {
    const { ws } = built();
    expect(ws.setTableFilterButton('None', 0, true)).toBe(false);
    expect(ws.setTableFilterButton('T', 3, true)).toBe(false);
    expect(ws.setTableFilterButton('T', 1.5, true)).toBe(false);
    expect(ws.whyTableFilterButtonIsStuck('None', 0, true)).toBeUndefined();
    expect(ws.whyTableFilterButtonIsStuck('T', -1, true)).toBeUndefined();
    expect(() =>
      ws.setTableFilterButton('T', 0, 1 as unknown as boolean),
    ).toThrow(/filterButton/);
  });

  it('refuses a button on a table with no header row', () => {
    const { ws } = filled(['a', 'b']);
    ws.addTable({
      name: 'T',
      ref: 'A1:B4',
      headerRow: false,
      columns: ['a', 'b'],
    });
    expect(ws.whyTableFilterButtonIsStuck('T', 0, true)).toMatch(
      /cannot show the filter button of column "a" of table "T": .*no header row/,
    );
    expect(() => ws.setTableFilterButton('T', 0, true)).toThrow(
      /no header row/,
    );
  });

  it('keeps the buttons with their columns when columns move', async () => {
    const { wb } = built();
    const back = await Workbook.read(await wb.write());
    const sheet = back.sheets[0]!;
    sheet.insertColumns(2, 1);
    expect(sheet.tables[0]!.buttons).toEqual([true, true, false, true]);
    expect(await part(await back.write(), '/xl/tables/table1.xml')).toContain(
      '<filterColumn colId="2" hiddenButton="1"/>',
    );
    sheet.deleteColumns(3, 1);
    expect(sheet.tables[0]!.buttons).toEqual([true, true, true]);
  });

  it('writes a filter with no hidden column when the last button goes on', async () => {
    const { wb, ws } = filled(['a']);
    ws.addTable({
      name: 'T',
      ref: 'A1:A4',
      autoFilter: false,
      columns: [{ name: 'a' }],
    });
    // Read back first, so the filter is written into the part the file
    // holds rather than one serialized from the model.
    const back = await Workbook.read(await wb.write());
    expect(back.sheets[0]!.setTableFilterButton('T', 0, true)).toBe(true);
    expect(await part(await back.write(), '/xl/tables/table1.xml')).toContain(
      '<autoFilter ref="A1:A4"/>',
    );
  });

  it.each([
    ['names no column', '<filterColumn hiddenButton="1"/>'],
    ['names a column the table has not', '<filterColumn colId="9"/>'],
  ])('refuses a filter holding an element that %s', async (_what, stray) => {
    // Such an element cannot be put in `colId` order, and a reader going
    // by the order the elements stand in would take it for a column it
    // is not — the whole reason every column spells its button out.
    const { wb } = built();
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const edited = xml.replace(
      '<filterColumn colId="1" hiddenButton="1"/>',
      `${stray}<filterColumn colId="1" hiddenButton="1"/>`,
    );
    expect(edited).not.toBe(xml);
    pkg.setPart(name, utf8Encode(edited));
    const back = await Workbook.read(await pkg.write());
    const sheet = back.sheets[0]!;
    expect(sheet.whyTableFilterIsStuck('T')).toMatch(
      /`<filterColumn>` naming no column of the table/u,
    );
    expect(() => sheet.setTableFilterButton('T', 1, true)).toThrow(
      /`<filterColumn>` naming no column of the table/u,
    );
    expect(
      utf8Decode(await (await OpcPackage.open(await back.write())).read(name)),
    ).toBe(edited);
    expect(sheet.whyTableFilterIsStuck('Nope')).toBeUndefined();
  });

  it('says why hiding one is stuck in a part it cannot write into', async () => {
    const { wb } = built();
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/tables/table1.xml';
    const xml = utf8Decode(await pkg.read(name));
    const edited = xml.replace(
      '<tableColumns',
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"/><tableColumns',
    );
    expect(edited).not.toBe(xml);
    pkg.setPart(name, utf8Encode(edited));
    const sheet = (await Workbook.read(await pkg.write())).sheets[0]!;
    expect(sheet.whyTableFilterButtonIsStuck('T', 0, false)).toMatch(
      /cannot hide the filter button of column "a" of table "T": .*markup xcelljs does not model/,
    );
    expect(() => sheet.setTableFilterButton('T', 0, false)).toThrow(
      /cannot hide the filter button of column "a" of table "T"/,
    );
  });

  it('keeps them when a resize takes columns in and out', async () => {
    const { wb } = built();
    const back = await Workbook.read(await wb.write());
    const sheet = back.sheets[0]!;
    sheet.resizeTable('T', 'A1:D4');
    expect(sheet.tables[0]!.buttons).toEqual([true, false, true, true]);
    sheet.resizeTable('T', 'A1:B4');
    expect(sheet.tables[0]!.buttons).toEqual([true, false]);
  });
});
