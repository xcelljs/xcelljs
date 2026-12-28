import type { CellValue } from '../model/value';

import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';

import {
  Workbook,
  WorkbookReader,
  WorkbookWriter,
  WriteError,
  XcellError,
} from '../index';
import { columnName } from '../model/address';
import { cpuMillis } from '../testing/cpu';
import { hasOpenpyxl } from '../testing/external';
import { collectStream } from '../util/bytes';

const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures');
const fixture = (name: string) => readFileSync(join(FIXTURES, 'xlsx', name));
const tmp = mkdtempSync(join(tmpdir(), 'xcelljs-api-'));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));

function openpyxl(bytes: Uint8Array, script: string): string {
  const path = join(tmp, `${Math.random().toString(36).slice(2)}.xlsx`);
  writeFileSync(path, bytes);
  return execFileSync(
    'python3',
    [
      '-I',
      '-c',
      `import sys, openpyxl\nwb = openpyxl.load_workbook(sys.argv[1])\n${script}`,
      path,
    ],
    { encoding: 'utf8' },
  ).trim();
}

describe('Workbook', () => {
  it('reads, edits and writes a workbook', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheet('data')!; // case-insensitive, like Excel
    ws.cell('A1').value = 'hello';
    ws.cell('B2').style = { font: { bold: true } };
    const out = await wb.write();

    const reread = await Workbook.read(out);
    expect(reread.sheet('Data')!.cell('A1').value).toEqual({
      kind: 'string',
      value: 'hello',
    });
    expect(reread.sheet('Data')!.cell('B2').style.font.bold).toBe(true);
    expect(reread.sheet('Data')!.cell('B3').style.font.bold).toBeUndefined();
  });

  it('reads values, formulas and dates as typed values', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-values.xlsx'));
    const ws = wb.sheets[0]!;
    expect(ws.name).toBe('Values');
    expect(ws.cell('B1').value).toEqual({ kind: 'number', value: 42 });
    expect(ws.cell(1, 3).value).toEqual({ kind: 'boolean', value: true });
    expect(ws.cell('D5').formula).toBe('SUM(B1:B2)');
    expect(ws.cell('D5').text).toBe('41.9');
    expect(ws.cell('E2').value).toEqual({
      kind: 'date',
      value: {
        year: 2024,
        month: 3,
        day: 5,
        hour: 14,
        minute: 30,
        second: 15,
        millisecond: 250,
      },
    });
    expect(ws.cell('A7').text).toBe('normal bold and red italic');
    expect(ws.cell('Z99').value).toEqual({ kind: 'empty' });
    expect(ws.dimension).toBe('A1:F8');
    expect([...ws.cells()].map((c) => c.address).slice(0, 6)).toEqual([
      'A1',
      'B1',
      'C1',
      'D1',
      'E1',
      'F1',
    ]);
  });

  it('writes an unmodified workbook back unchanged', async () => {
    const bytes = fixture('xlsxwriter-features.xlsx');
    const wb = await Workbook.read(bytes);
    for (const sheet of wb.sheets)
      for (const cell of sheet.cells()) void cell.value;
    expect(wb.isModified).toBe(false);
    const out = await wb.write();
    const again = await Workbook.read(out);
    expect(again.isModified).toBe(false);
    expect(Buffer.from(await again.write()).equals(Buffer.from(out))).toBe(
      true,
    );
  });

  it('creates a workbook from scratch', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Sales');
    ws.cell('A1').value = 'Region';
    ws.cell('B1').value = 12.5;
    ws.cell('C1').value = true;
    ws.cell('D1').formula = '=B1*2';
    ws.cell('E1').setDate(new Date(Date.UTC(2026, 10, 5, 9, 30)), 'utc');
    ws.cell('A1').style = {
      font: { bold: true, color: { rgb: '#FFFFFF' } },
      fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: '1F4E78' } },
      alignment: { horizontal: 'center' },
    };
    const out = await wb.write();
    const reread = await Workbook.read(out);
    const sheet = reread.sheet('Sales')!;
    expect(sheet.cell('D1').value).toEqual({
      kind: 'formula',
      formula: 'B1*2',
    });
    expect(sheet.cell('A1').style.font).toMatchObject({
      bold: true,
      color: { rgb: 'FFFFFFFF' },
    });
    expect(sheet.cell('A1').style.fill).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { rgb: 'FF1F4E78' },
    });
    if (hasOpenpyxl) {
      expect(
        openpyxl(
          out,
          [
            'ws = wb["Sales"]',
            'print(ws["A1"].value, ws["B1"].value, ws["C1"].value, ws["D1"].value, ws["E1"].value)',
            'print(ws["A1"].font.b, ws["A1"].font.color.rgb, ws["A1"].fill.fgColor.rgb, ws["A1"].alignment.horizontal)',
          ].join('\n'),
        ),
      ).toBe(
        'Region 12.5 True =B1*2 2026-11-05 09:30:00\nTrue FFFFFFFF FF1F4E78 center',
      );
    }
  });

  it('rejects invalid input before it reaches the file', async () => {
    const ws = new Workbook().addSheet('S');
    expect(() => (ws.cell('A1').value = Number.POSITIVE_INFINITY)).toThrow(
      XcellError,
    );
    expect(() => (ws.cell('A1').value = new Date() as never)).toThrow(
      /setDate/,
    );
    expect(() => (ws.cell('A1').value = 'x'.repeat(32_768))).toThrow(/32767/);
    expect(
      () => (ws.cell('A1').value = { kind: 'error', code: '#WHAT?' }),
    ).toThrow(/unknown error/);
    expect(() => ws.cell('A0')).toThrow(/invalid cell address/);
    expect(
      () => (ws.cell('A1').style = { font: { color: { rgb: 'red' } } }),
    ).toThrow(/invalid color/);
    expect(() => (ws.cell(0, 1).value = 1)).toThrow(WriteError);
    await expect(new Workbook().write()).rejects.toThrow(/at least one sheet/);
  });
});

describe('styles are never shared by accident (exceljs#879, #1705, #2055)', () => {
  it('changing one cell does not change cells that shared its style', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheet('Data')!;
    // B2..B21 all use the same cell format in the file.
    expect(ws.cell('B3').style).toEqual(ws.cell('B4').style);
    const before = ws.cell('B4').style;
    ws.cell('B3').style = {
      fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFF00' } },
    };
    expect(ws.cell('B3').style.fill).toMatchObject({ pattern: 'solid' });
    expect(ws.cell('B4').style).toEqual(before);
    const reread = await Workbook.read(await wb.write());
    expect(reread.sheet('Data')!.cell('B4').style).toEqual(before);
    expect(reread.sheet('Data')!.cell('B3').style.fill).toMatchObject({
      fgColor: { rgb: 'FFFFFF00' },
    });
  });

  it('returns frozen styles so a shared object cannot be mutated', async () => {
    const ws = (await Workbook.read(fixture('openpyxl-basic.xlsx'))).sheet(
      'Data',
    )!;
    const style = ws.cell('A1').style;
    expect(Object.isFrozen(style)).toBe(true);
    expect(Object.isFrozen(style.font)).toBe(true);
    expect(() => {
      (style.font as { bold?: boolean }).bold = false;
    }).toThrow(TypeError);
    expect(ws.cell('A1').style.font.bold).toBe(true);
  });

  it('reuses one record for the same style on many cells', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 100; row++) {
      ws.cell(row, 1).value = row;
      ws.cell(row, 1).style = { font: { italic: true }, numberFormat: '0.00' };
    }
    expect(wb.document.styles.formatCount).toBe(2); // the default plus one
  });

  it('keeps the value when only the style changes, and the style when only the value changes', async () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A1').value = 5;
    ws.cell('A1').style = { numberFormat: '0.00%' };
    ws.cell('A1').value = 0.25;
    expect(ws.cell('A1').value).toEqual({ kind: 'number', value: 0.25 });
    expect(ws.cell('A1').style.numberFormat).toBe('0.00%');
    ws.cell('A1').value = null; // keeps the style, so the cell stays
    expect([...ws.cells()].map((c) => c.address)).toEqual(['A1']);
    ws.cell('A1').clear();
    expect([...ws.cells()]).toEqual([]);
  });

  it('merges partial font changes and removes a field set to undefined', async () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A1').style = { font: { bold: true, size: 14 } };
    ws.cell('A1').style = { font: { italic: true } };
    expect(ws.cell('A1').style.font).toMatchObject({
      bold: true,
      italic: true,
      size: 14,
    });
    ws.cell('A1').style = { font: { bold: undefined } };
    expect(ws.cell('A1').style.font.bold).toBeUndefined();
  });
});

describe('rows, columns and defaults read back by openpyxl', () => {
  it.skipIf(!hasOpenpyxl)(
    'creates a workbook with row/column properties and a default font',
    async () => {
      const wb = new Workbook();
      const ws = wb.addSheet('Layout');
      wb.defaultFont = { name: 'Arial', size: 10 };
      ws.row(3).height = 33;
      ws.row(4).hidden = true;
      ws.row(5).outlineLevel = 1;
      ws.column('B').width = 25;
      ws.column('C').hidden = true;
      ws.column('D').style = { numberFormat: 'yyyy-mm-dd' };
      ws.cell('D2').value = {
        kind: 'date',
        value: {
          year: 2026,
          month: 11,
          day: 5,
          hour: 0,
          minute: 0,
          second: 0,
          millisecond: 0,
        },
      };
      ws.cell('A1').value = 'x';
      const out = await wb.write();
      expect(
        openpyxl(
          out,
          [
            'ws = wb["Layout"]',
            'print(ws.row_dimensions[3].height, ws.row_dimensions[4].hidden, ws.row_dimensions[5].outlineLevel)',
            'print(ws.column_dimensions["B"].width, ws.column_dimensions["C"].hidden, ws["D2"].number_format, ws["D2"].value)',
            'print(ws["A1"].font.name, ws["A1"].font.sz)',
          ].join('\n'),
        ),
      ).toBe(
        '33.0 True 1\n25.0 True yyyy-mm-dd 2026-11-05 00:00:00\nArial 10.0',
      );
    },
  );

  it.skipIf(!hasOpenpyxl)(
    'splits an existing column range of a real file',
    async () => {
      const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
      const ws = wb.sheet('Report')!;
      // set_column("A:A", 18) wrote one <col>; widen B and hide A.
      ws.column('B').width = 30;
      ws.column('A').hidden = true;
      const out = await wb.write();
      expect(
        openpyxl(
          out,
          'ws = wb["Report"]\nprint(ws.column_dimensions["A"].width, ws.column_dimensions["A"].hidden, ws.column_dimensions["B"].width)',
        ),
      ).toBe('18.7109375 True 30.0'); // XlsxWriter stores 18 as 18.7109375 (padding); kept as is
    },
  );
});

describe('style-only edits do not force recalculation', () => {
  it('leaves workbook.xml untouched when only an empty cell is styled', async () => {
    const bytes = fixture('xlsxwriter-features.xlsx'); // has =SUM(B2:B4)
    const wb = await Workbook.read(bytes);
    wb.sheet('Report')!.cell('H30').style = { font: { bold: true } };
    const out = await wb.write();
    const { ZipReader } = await import('../zip');
    const [a, b] = await Promise.all([
      ZipReader.open(bytes),
      ZipReader.open(out),
    ]);
    expect((await b.get('xl/workbook.xml')!.raw()).data).toEqual(
      (await a.get('xl/workbook.xml')!.raw()).data,
    );
  });
});

describe('sheet settings and hyperlinks on real files', () => {
  it('reads frozen panes and summary positions, and changes them in place', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheets[0]!;
    expect(ws.frozen).toEqual({ rows: 1, columns: 0 });
    expect([ws.summaryRowsBelow, ws.summaryColumnsRight]).toEqual([true, true]);
    ws.frozen = { rows: 2, columns: 1 };
    ws.summaryRowsBelow = false;
    const backBook = await Workbook.read(await wb.write());
    const back = backBook.sheets[0]!;
    expect(back.frozen).toEqual({ rows: 2, columns: 1 });
    expect([back.summaryRowsBelow, back.summaryColumnsRight]).toEqual([
      false,
      true,
    ]);
    back.frozen = undefined;
    expect(
      (await Workbook.read(await backBook.write())).sheets[0]!.frozen,
    ).toBeUndefined();
  });

  it('reads the autofilter and hyperlinks, and keeps other relationships', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    const ws = wb.sheets[0]!;
    expect(ws.autoFilter).toBe('A1:D4');
    expect(ws.cell('A12').hyperlink).toEqual({
      url: 'https://github.com/exceljs/exceljs',
    });
    ws.autoFilter = 'a1:b2';
    ws.cell('A12').hyperlink = undefined; // its relationship goes; drawing, table, … stay
    ws.cell('B12').hyperlink = 'https://example.com/새';
    ws.cell('C12').hyperlink = { location: "'Sheet2'!A1", tooltip: 'jump' };
    const bytes = await wb.write();
    const again = await wb.write(); // committing twice adds nothing twice
    expect(again).toEqual(bytes);
    const back = (await Workbook.read(bytes)).sheets[0]!;
    expect(back.autoFilter).toBe('A1:B2');
    expect(back.cell('A12').hyperlink).toBeUndefined();
    expect(back.cell('B12').hyperlink).toEqual({
      url: 'https://example.com/새',
    });
    expect(back.cell('C12').hyperlink).toEqual({
      location: "'Sheet2'!A1",
      tooltip: 'jump',
    });
    const { OpcPackage } = await import('../opc');
    const pkg = await OpcPackage.open(bytes);
    const types = (await pkg.relationships('/xl/worksheets/sheet1.xml')).map(
      (r) => r.type.split('/').pop(),
    );
    expect(types).toEqual([
      'drawing',
      'vmlDrawing',
      'table',
      'comments',
      'hyperlink',
    ]);
    expect(await pkg.check()).toEqual([]);
    // The hidden filter name follows the new range.
    const workbookXml = new TextDecoder().decode(
      await pkg.read('/xl/workbook.xml'),
    );
    expect(workbookXml).toContain(
      'localSheetId="0" hidden="1">Report!$A$1:$B$2</definedName>',
    );
  });
});

// The structural-change issues reported against exceljs. Each one
// is a thing exceljs loses or breaks when rows move; xcelljs keeps it.
describe('structural edits (exceljs#474, #872, #1567, #2234)', () => {
  it('deletes the last rows instead of leaving them behind (exceljs#474)', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 3; row++)
      for (let col = 1; col <= 3; col++)
        ws.cell(row, col).value = `${row}.${col}`;

    ws.deleteRows(3, 1); // the last row, which exceljs keeps
    expect(ws.dimension).toBe('A1:C2');
    expect(ws.cell('A3').value).toEqual({ kind: 'empty' });
    expect([...ws.cells()].map((cell) => cell.address)).toEqual([
      'A1',
      'B1',
      'C1',
      'A2',
      'B2',
      'C2',
    ]);

    // And the last rows together, which no padding row can stand in for.
    ws.deleteRows(1, 2);
    expect(ws.dimension).toBeUndefined();
    expect([...ws.cells()]).toEqual([]);

    const back = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(back.dimension).toBeUndefined();
    expect([...back.cells()]).toEqual([]);
  });

  it('moves the rows below an insert with their styles and heights (exceljs#872)', async () => {
    // The complaint is a template read from a file losing the styles of the
    // rows a splice moves, so this starts from a file: Data!B2:B21 share one
    // cell format.
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheet('Data')!;
    expect(ws.cell('A1').style.font.bold).toBe(true); // the header row
    const shared = ws.cell('B5').style; // B2..B21 share one cell format
    ws.row(5).height = 33;
    ws.column('A').width = 20;

    ws.insertRows(1, 1);
    expect(ws.cell('A1').value).toEqual({ kind: 'empty' });
    expect(ws.cell('A1').style.font.bold).toBeUndefined();
    expect(ws.cell('A2').style.font.bold).toBe(true);
    expect(ws.row(5).height).toBeUndefined();
    for (const row of [6, 22]) expect(ws.cell(row, 2).style).toEqual(shared);
    expect(ws.row(6).height).toBe(33);

    const back = (await Workbook.read(await wb.write())).sheet('Data')!;
    expect(back.cell('A2').style.font.bold).toBe(true);
    expect(back.cell('A1').style.font.bold).toBeUndefined();
    expect(back.cell('B22').style).toEqual(shared);
    expect(back.row(6).height).toBe(33);
    expect(back.row(5).height).toBeUndefined();
    expect(back.column('A').width).toBe(20);
  });

  it('carries merges through a streamed copy of a sheet (exceljs#1567)', async () => {
    // The issue streams a sheet into a writer and the merges come out gone,
    // and merging them again on the writer is refused as "already merged".
    const bytes = fixture('openpyxl-basic.xlsx');
    const reader = await WorkbookReader.open(bytes);
    const source = reader.sheets.find((sheet) => sheet.name === 'Data')!;
    const info = await source.info();
    expect(info.merges).toEqual(['G1:H2']);

    const writer = new WorkbookWriter();
    const [out] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const sheet = writer.addSheet('Data');
        for await (const row of source.rows()) {
          // By column, so an empty column does not pull the cells left.
          const values: ({ value: CellValue } | undefined)[] = [];
          for (const cell of row.cells)
            values[cell.col - 1] = { value: cell.value };
          await sheet.addRow(values, { row: row.number });
        }
        for (const range of info.merges) sheet.merge(range); // not refused
        await sheet.commit();
        await writer.close();
      })(),
    ]);

    const copy = (await Workbook.read(out)).sheet('Data')!;
    expect(copy.merges).toEqual(['G1:H2']);
    // The merged cell still holds its text, in its own column.
    expect(copy.cell('G1').value).toEqual({ kind: 'string', value: 'merged' });
    expect(copy.cell('F1').value).toEqual({ kind: 'empty' });
    expect(copy.cell('A1').value).toEqual({ kind: 'string', value: '이름' });
  });

  it('keeps merges whole through inserts, deletes and copies (exceljs#1567)', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    const ws = wb.sheet('Data')!;
    expect(ws.merges).toEqual(['G1:H2']);

    ws.insertRows(1, 2);
    expect(ws.merges).toEqual(['G3:H4']);

    const back = (await Workbook.read(await wb.write())).sheet('Data')!;
    expect(back.merges).toEqual(['G3:H4']);
    back.deleteRows(3, 2); // the whole merge goes with its rows
    expect(back.merges).toEqual([]);

    // A copy of merged rows is merged too, and the original stays.
    const sheet = new Workbook().addSheet('S');
    sheet.cell('B2').value = 'wide';
    sheet.merge('B2:D2');
    sheet.insertCopiedRows(5, 2, 1);
    expect(sheet.merges).toEqual(['B2:D2', 'B5:D5']);
    // Merging the same cells again is refused, not silently doubled.
    expect(() => sheet.merge('B5:D5')).toThrow(/overlaps/);
  });

  it('opens a file crowded with merges without slowing down (exceljs#2689)', async () => {
    // The issue is a file of many merges taking minutes to load, because the
    // merges are checked against each other pair by pair.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 250; row++)
      for (let col = 1; col < 320; col += 2)
        ws.merge(`${columnName(col)}${row}:${columnName(col + 1)}${row}`);
    expect(ws.merges).toHaveLength(40_000);
    const bytes = await wb.write();

    const start = cpuMillis();
    const back = (await Workbook.read(bytes)).sheets[0]!;
    expect(back.merges).toHaveLength(40_000);
    // CPU milliseconds (`cpuMillis`). Reading 40,000 merges by comparing
    // each against the ones already read is the regression this catches.
    expect(cpuMillis() - start).toBeLessThan(5000);
    expect(back.merges[0]).toBe('A1:B1');
    // Reading leaves the index ready: a merge far inside is found at once.
    expect(back.cell('CU125').value).toEqual({ kind: 'empty' });
    expect(() => back.merge('CU125:CV125')).toThrow(/CU125:CV125/);
  });

  it('refuses a merge over a table instead of writing a file Excel repairs (exceljs#2234)', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'a';
    ws.cell('B1').value = 'b';
    ws.cell('A2').value = 1;
    ws.cell('B2').value = 2;
    ws.addTable({ name: 'Sales', ref: 'A1:B2' });
    expect(() => ws.merge('A2:B2')).toThrow(WriteError);
    expect(() => ws.merge('A2:B2')).toThrow(/overlaps table "Sales"/);

    // And the other way round: a table over a merge.
    const other = wb.addSheet('T');
    other.cell('A1').value = 'a';
    other.cell('B1').value = 'b';
    other.cell('A2').value = 1;
    other.cell('B2').value = 2;
    other.merge('A2:B2');
    expect(() => other.addTable({ name: 'Costs', ref: 'A1:B2' })).toThrow(
      /overlaps the merged range A2:B2/,
    );

    // The refusals changed nothing, so the file is still one Excel reads.
    const { OpcPackage } = await import('../opc');
    const pkg = await OpcPackage.open(await wb.write());
    expect(await pkg.check()).toEqual([]);
    const sheet = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(sheet.merges).toEqual([]);
    expect(sheet.tables.map((table) => table.ref)).toEqual(['A1:B2']);
  });
});
