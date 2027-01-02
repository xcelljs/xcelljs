/**
 * Tables through the compat surface, against what ExcelJS 4.4.0 gave for
 * the same code (measured 2026-11-27).
 */
import type { RuleName } from '@xcelljs/core';

import type { Table, Worksheet } from './index';

import { inflateRawSync } from 'node:zlib';
import { describe, expect, it, vi } from 'vitest';

import { Workbook } from './index';
import { repack, unpack } from './testing/package';

/** A one-pixel PNG, to put a picture on a sheet. */
const PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48,
  0x44, 0x52, 0, 0, 0, 0x64, 0, 0, 0, 0x32, 8, 6, 0, 0, 0, 0x1f, 0x3f, 0x0e,
  0xc5, 0, 0, 0, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x60, 0, 0, 0,
  2, 0, 1, 0xff, 0xff, 0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60,
  0x82,
]);

/** One part out of a written package, by name. */
async function partOf(
  wb: Workbook,
  name: string,
  /**
   * Rules to write past. A test that puts a pattern Excel refuses into
   * a file on purpose, to watch it carried through (P2), has to say so
   * — the core refuses to write one by default.
   */
  skip?: readonly RuleName[],
): Promise<string | undefined> {
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer(
      skip ? { skip } : undefined,
    )) as unknown as ArrayBuffer,
  );
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const text = new TextDecoder();
  for (let i = 0; i + 4 <= bytes.length; i++) {
    if (view.getUint32(i, true) !== 0x04034b50) continue;
    const method = view.getUint16(i + 8, true);
    const compressed = view.getUint32(i + 18, true);
    const nameLength = view.getUint16(i + 26, true);
    const extraLength = view.getUint16(i + 28, true);
    const start = i + 30 + nameLength + extraLength;
    if (text.decode(bytes.subarray(i + 30, i + 30 + nameLength)) !== name)
      continue;
    const data = bytes.subarray(start, start + compressed);
    return text.decode(method === 0 ? data : inflateRawSync(data));
  }
  return undefined;
}

const plain = (over: Record<string, unknown> = {}) =>
  ({
    name: 'T',
    ref: 'A1',
    columns: [{ name: 'a' }, { name: 'b' }],
    rows: [
      [1, 2],
      [3, 4],
    ],
    ...over,
  }) as never;

describe('adding a table', () => {
  it('writes the header, the rows and the totals row to the sheet', async () => {
    // Word for word what ExcelJS put on the sheet for this table:
    // `A1="a" B1="b" A2=1 B2=2 A3=3 B3=4 A4="Total" B4=null`, with
    // `rowCount` 4 (measured 4.4.0, 2026-11-27).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable(plain({ totalsRow: true }));
    expect(ws.getRow(1).values).toEqual([undefined, 'a', 'b']);
    expect(ws.getRow(2).values).toEqual([undefined, 1, 2]);
    expect(ws.getRow(4).values).toEqual([undefined, 'Total']);
    expect(ws.rowCount).toBe(4);
    expect(ws.columnCount).toBe(2);
    // A row added after the table goes below it.
    ws.addRow(['next']);
    expect(ws.rowCount).toBe(5);
  });

  it('overwrites what the table covers, as ExcelJS says it does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'gone';
    ws.getCell('B2').value = 'also gone';
    ws.getCell('C1').value = 'beside it';
    ws.addTable(plain());
    expect(ws.getCell('A1').value).toBe('a');
    expect(ws.getCell('B2').value).toBe(2);
    expect(ws.getCell('C1').value).toBe('beside it');
  });

  it('writes the values through compat, so a date stays a date', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const when = new Date(Date.UTC(2019, 6, 20));
    ws.addTable(plain({ rows: [[when, '=1+1']] }));
    expect(ws.getCell('A2').value).toEqual(when);
    // Going out and coming back keeps it a date.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('A2').value).toEqual(when);
  });

  it('leaves the sheet alone when it is turned down', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'keep';
    ws.getCell('B2').value = 'me';
    ws.addTable(plain({ name: 'First', ref: 'D1' }));
    // The core turns down a name another table already has.
    expect(() => ws.addTable(plain({ name: 'first' }))).toThrow(/is taken/);
    expect(ws.getCell('A1').value).toBe('keep');
    expect(ws.getCell('B2').value).toBe('me');
    expect(ws.getCell('A2').value).toBeNull();
    expect(ws.getTables()).toHaveLength(1);
  });

  it('keeps one empty row in a table with no data, as Excel does', async () => {
    // ExcelJS writes `ref="A1:B1"` — a table of a header row and nothing
    // else — and `ref="A2:B1"` with no header row (measured 4.4.0,
    // 2026-11-27). Excel opens neither; deleting every row of a table
    // there leaves one empty (16.118, measured 2027-01-02).
    for (const [more, ref, empty] of [
      [{}, 'A1:B2', 2],
      [{ totalsRow: true }, 'A1:B3', 2],
      [{ ref: 'A2', headerRow: false }, 'A2:B2', 2],
    ] as const) {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      const table = ws.addTable(plain({ rows: [], ...more }));
      expect(table.height).toBe(0);
      expect(table.tableRef).toBe(ref);
      expect(ws.getCell(empty, 1).value).toBeNull();
      const back = new Workbook();
      await back.xlsx.load(await wb.xlsx.writeBuffer());
      // And read from a file, such a row is no row of data either.
      expect(back.getWorksheet('S')!.getTable('T')!.height).toBe(0);
    }
  });

  it('puts the first row added to an empty table in its empty row', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable(
      plain({
        rows: [],
        totalsRow: true,
        columns: [{ name: 'a' }, { name: 'b', totalsRowFunction: 'sum' }],
      }),
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    for (const book of [wb, back]) {
      const ws = book.getWorksheet('S')!;
      const table = ws.getTable('T')!;
      table.addColumn({ name: 'c' }, []);
      table.commit();
      expect(table.height).toBe(0);
      table.addRow([1, 2, 3]);
      table.addRow([4, 5, 6]);
      expect(table.height).toBe(2);
      table.commit();
      expect(table.tableRef).toBe('A1:C4');
      expect(ws.getCell('B2').value).toBe(2);
      expect(ws.getCell('C3').value).toBe(6);
      expect(ws.getCell('B4').formula).toBe('SUBTOTAL(109,T[b])');
    }
  });

  it('tells an empty row that was given from a table with none', () => {
    const ws = new Workbook().addWorksheet('S');
    const table = ws.addTable(plain({ rows: [[null, null]] }));
    expect(table.height).toBe(1);
    table.addRow([1, 2]);
    table.commit();
    expect(table.tableRef).toBe('A1:B3');
    // A cell written into the empty row makes a row of it.
    const other = ws.addTable(plain({ name: 'U', ref: 'D1', rows: [] }));
    ws.getCell('D2').value = 'x';
    expect(other.height).toBe(1);
  });

  it('puts no empty table where its empty row would take something in', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'keep';
    ws.getCell('B2').value = 'below';
    expect(() => ws.addTable(plain({ rows: [] }))).toThrow(
      /cannot place table "T" with no rows of data: .* B2 is not empty/,
    );
    expect(ws.getCell('A1').value).toBe('keep');
    expect(ws.getTables()).toHaveLength(0);
  });

  it('leaves a short row’s cells as they were, and refuses a long one', () => {
    // ExcelJS walks the values it was given and no further (`store`), so
    // a `B2` holding something kept it (measured 4.4.0, 2026-11-27). A row
    // longer than the table breaks ExcelJS outright.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('B2').value = 'was here';
    ws.addTable(plain({ rows: [[1], [3, 4]] }));
    expect(ws.getCell('B2').value).toBe('was here');
    expect(() =>
      ws.addTable(plain({ name: 'U', ref: 'E1', rows: [[1, 2, 3]] })),
    ).toThrow(/has 3 values, and the table has 2 columns/);
  });

  it('keeps the header and totals cells the table’s own', () => {
    // ExcelJS lets both be written over: `A1 = 'Renamed'` left the column
    // still called `a` in the file, so the sheet and the table said
    // different things (measured 4.4.0, 2026-11-27). The core keeps the
    // header cell the column's name and the totals cell the table's.
    const ws = new Workbook().addWorksheet('S');
    ws.addTable(
      plain({
        totalsRow: true,
        columns: [{ name: 'a' }, { name: 'b', totalsRowFunction: 'sum' }],
        rows: [[1, 2]],
      }),
    );
    expect(() => {
      ws.getCell('A1').value = 'Renamed';
    }).toThrow(/is a table header/);
    expect(() => {
      ws.getCell('B3').value = 'over totals';
    }).toThrow(/is in the totals row/);
    // The data rows are the sheet's as usual.
    ws.getCell('A2').value = 'mine';
    expect(ws.getCell('A2').value).toBe('mine');
  });

  it('is written where Excel reads one', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'MyTable',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      style: { theme: 'TableStyleDark3', showRowStripes: true },
      columns: [
        // These columns are the ExcelJS README's (MIT, see NOTICE).
        { name: 'Date', totalsRowLabel: 'Totals:', filterButton: true },
        { name: 'Amount', totalsRowFunction: 'sum', filterButton: false },
      ],
      rows: [
        [new Date('2019-07-20'), 70.1],
        [new Date('2019-07-21'), 70.6],
        [new Date('2019-07-22'), 70.1],
      ],
    });
    const table = await partOf(wb, 'xl/tables/table1.xml');
    // What ExcelJS wrote for the same table, bar the namespaces it
    // declares (measured 4.4.0, 2026-11-27): `name="MyTable"
    // displayName="MyTable" ref="A1:B5" totalsRowCount="1"`,
    // `<autoFilter ref="A1:B4">` with a `<filterColumn>` for each column,
    // the two columns and `<tableStyleInfo name="TableStyleDark3" …
    // showRowStripes="1" …/>`. Only a column that hides its button needs
    // an element of its own, which is how Excel writes the table
    // (16.115.2); ExcelJS writes one either way.
    expect(table).toContain('name="MyTable" displayName="MyTable" ref="A1:B5"');
    expect(table).toContain('totalsRowCount="1"');
    expect(table).toContain(
      '<autoFilter ref="A1:B4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/></autoFilter>',
    );
    expect(table).toContain(
      '<tableColumn id="1" name="Date" totalsRowLabel="Totals:"/>',
    );
    expect(table).toContain(
      '<tableColumn id="2" name="Amount" totalsRowFunction="sum"/>',
    );
    expect(table).toContain('name="TableStyleDark3"');
    expect(table).toContain('showRowStripes="1"');
    // The totals cell holds the SUBTOTAL Excel writes for `sum`.
    expect(ws.getCell('B5').value).toEqual({
      formula: 'SUBTOTAL(109,MyTable[Amount])',
    });
  });

  it('writes the SUBTOTAL Excel reads back for each function', () => {
    // ExcelJS writes 106 for `stdDev` and 107 for `var`
    // (`table.js getFormula`), which are PRODUCT and STDEV — the file then
    // says something other than the column does. Excel writes 107 and 110
    // (measured 16.115, 2026-11-21), and so does the core.
    const ws = new Workbook().addWorksheet('S');
    ws.addTable(
      plain({
        totalsRow: true,
        columns: [
          { name: 'a', totalsRowFunction: 'stdDev' },
          { name: 'b', totalsRowFunction: 'var' },
        ],
      }),
    );
    expect(ws.getCell('A4').value).toEqual({
      formula: 'SUBTOTAL(107,T[a])',
    });
    expect(ws.getCell('B4').value).toEqual({ formula: 'SUBTOTAL(110,T[b])' });
  });
});

describe('a table on a sheet', () => {
  const made = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      totalsRow: true,
      style: { theme: 'TableStyleDark3', showRowStripes: true },
      columns: [
        { name: 'a', filterButton: true },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    return wb;
  };

  it('reads back the same from the sheet and from the file', async () => {
    const wb = made();
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    for (const book of [wb, read]) {
      const table = book.getWorksheet('S')!.getTable('T')!;
      expect(table.name).toBe('T');
      expect(table.displayName).toBe('T');
      // ExcelJS leaves `ref` undefined on a table it read from a file
      // (4.4.0, 2026-11-27); compat answers the same wherever it came from.
      expect(table.ref).toBe('B2');
      expect(table.tableRef).toBe('B2:C5');
      expect(table.headerRow).toBe(true);
      expect(table.totalsRow).toBe(true);
      // ExcelJS's own getter reads `style.name` where its writer put
      // `style.theme`, so it answers `undefined` for every table.
      expect(table.theme).toBe('TableStyleDark3');
      expect(table.showRowStripes).toBe(true);
      expect(table.showFirstColumn).toBe(false);
      expect(table.showLastColumn).toBe(false);
      expect(table.showColumnStripes).toBe(false);
      expect([
        table.width,
        table.height,
        table.filterHeight,
        table.tableHeight,
      ]).toEqual([2, 2, 3, 4]);
      expect(table.model.autoFilterRef).toBe('B2:C4');
    }
  });

  it('counts its rows with and without the rows that are not data', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addTable(plain({ headerRow: false }));
    const table = ws.getTable('T')!;
    expect([
      table.width,
      table.height,
      table.filterHeight,
      table.tableHeight,
    ]).toEqual([2, 2, 2, 2]);
    expect(table.tableRef).toBe('A1:B2');
    expect(table.headerRow).toBe(false);
    expect(table.totalsRow).toBe(false);
  });

  it('goes out to ExcelJS and comes back as it was', async () => {
    // ExcelJS reads `headerRowCount` as "no header row" when the
    // attribute is missing, against ECMA-376's default of 1, so the core
    // now writes it either way — without that, a table of ours came back
    // from ExcelJS with `headerRow: false` (measured 4.4.0, 2026-11-27).
    const wb = made();
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const table = back.getWorksheet('S')!.getTable('T')!;
    expect(table.headerRow).toBe(true);
    expect(table.tableRef).toBe('B2:C5');
    expect(table.theme).toBe('TableStyleDark3');
    expect(table.getColumn(1).totalsRowFunction).toBe('sum');
  });

  it('gives a copy of its model, frozen all the way down', () => {
    // ExcelJS writes the file from the model it hands back, so
    // `model.style.showRowStripes = true` reaches the file there. Here it
    // would change a copy nobody reads.
    const model = made().getWorksheet('S')!.getTable('T')!.model;
    const loose = model as unknown as {
      style: { showRowStripes: boolean };
      columns: { name: string }[];
    };
    expect(() => {
      loose.style.showRowStripes = false;
    }).toThrow(TypeError);
    expect(() => {
      loose.columns[0]!.name = 'other';
    }).toThrow(TypeError);
  });

  it('gives a column wrapper that reads the column', () => {
    const table = made().getWorksheet('S')!.getTable('T')!;
    expect(table.getColumn(0).name).toBe('a');
    expect(table.getColumn(0).index).toBe(0);
    // Each column says for itself, and only `a` asked for a button.
    expect(table.getColumn(0).filterButton).toBe(true);
    expect(table.getColumn(1).filterButton).toBe(false);
    expect(table.getColumn(0).totalsRowLabel).toBe('Total');
    expect(table.getColumn(1).totalsRowLabel).toBeUndefined();
    expect(table.getColumn(1).totalsRowFunction).toBe('sum');
    expect(table.getColumn(1).totalsRowFormula).toBeUndefined();
    expect(() => table.getColumn(2).name).toThrow(/has no column 2/);
  });

  it('is found by name, whatever the case, and listed in file order', () => {
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    ws.addTable(plain({ name: 'Second', ref: 'F1' }));
    expect(ws.getTable('t')!.name).toBe('T');
    expect(ws.getTable('nope')).toBeUndefined();
    expect(ws.getTables().map((table) => table.name)).toEqual(['T', 'Second']);
  });

  it('says so when the table it stands for is gone', () => {
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    ws.getCell('C5').value = null; // the totals formula refers to the table
    ws.removeTable('T');
    expect(ws.getTables()).toHaveLength(0);
    // Its cells stay, as they do in ExcelJS.
    expect(ws.getCell('B2').value).toBe('a');
    expect(() => table.name).toThrow(/no longer holds a table/);
  });

  it('leaves the totals adding up the same cells when the table goes', () => {
    // ExcelJS just drops the table and leaves `SUBTOTAL(109,T[b])`
    // pointing nowhere, which Excel reads as `#REF!`. This is what
    // Excel's own Convert to Range writes (16.118, 2027-01-02).
    const ws = made().getWorksheet('S')!;
    ws.removeTable('T');
    expect(ws.getTables()).toHaveLength(0);
    expect(ws.getCell('C5').formula).toBe('SUBTOTAL(109,S!$C$3:$C$4)');
  });

  /** A table with nothing to the right of it, which columns need. */
  const threeWide = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }, { name: 'Q3' }],
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
    });
    return wb;
  };
  /** The table's own cells, `width` columns from B. */
  const rowsOf = (ws: Worksheet, width = 3) =>
    [2, 3, 4].map((row) =>
      Array.from(
        { length: width },
        (_, at) => (ws.getCell(row, 2 + at).value as unknown) ?? null,
      ),
    );

  it('puts a column in the middle and moves the cells beside it', () => {
    const ws = threeWide().getWorksheet('S')!;
    // A structured reference goes on reading the column it names, which
    // is what Excel does (16.115.2 measured, 2026-12-14).
    ws.getCell('F3').value = { formula: 'SUM(T[Q2])' } as never;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    // Nothing is written until the commit, as in ExcelJS.
    expect(rowsOf(ws)).toEqual([
      ['Q1', 'Q2', 'Q3'],
      [1, 2, 3],
      [4, 5, 6],
    ]);
    table.commit();
    expect(rowsOf(ws, 4)).toEqual([
      ['Q1', 'Mid', 'Q2', 'Q3'],
      [1, 9, 2, 3],
      [4, 8, 5, 6],
    ]);
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:E4');
    // The cell itself moved along, as Excel moves what is beside a table
    // in its own rows.
    expect(ws.getCell('G3').formula).toBe('SUM(T[Q2])');
  });

  it('refuses a change a formula of its own cells would be rewritten by', () => {
    for (const [at, formula] of [
      ['F3', 'C3'],
      ['A6', 'SUM(C1:C10)'],
    ] as const) {
      const ws = threeWide().getWorksheet('S')!;
      ws.getCell(at).value = { formula } as never;
      const table = ws.getTable('T')!;
      table.addColumn({ name: 'Mid' }, [9, 8], 1);
      // The core moves a whole sheet column and rewrites every reference
      // that follows it; Excel moves the table's rows, so a reference
      // reaching outside them stays as it is — `=C3` became `=D3` there
      // while `SUM(C1:C10)` did not move (16.115.2 measured,
      // 2026-12-14). Which it would be needs the references themselves,
      // so compat turns both down.
      expect(() => table.commit()).toThrow(
        new RegExp(`a formula reads the cells it would move \\(S!${at}`),
      );
      expect(ws.getTable('T')!.model.tableRef).toBe('B2:D4');
      expect(ws.getCell(at).formula).toBe(formula);
    }
  });

  it('puts a column at the end and takes one out of the middle', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Q4' }, [7, null as never]);
    table.commit();
    // A removal goes in a commit of its own.
    const again = ws.getTable('T')!;
    again.removeColumns(1, 1);
    again.commit();
    expect(rowsOf(ws)).toEqual([
      ['Q1', 'Q3', 'Q4'],
      [1, 3, 7],
      [4, 6, null],
    ]);
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:D4');
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Q3',
      'Q4',
    ]);
  });

  it('turns a structured reference to a column taken out into #REF!', () => {
    const ws = threeWide().getWorksheet('S')!;
    ws.getCell('F3').value = { formula: 'SUM(T[Q2])' } as never;
    const table = ws.getTable('T')!;
    table.removeColumns(1, 1);
    table.commit();
    // Excel writes `SUM(#REF!)` there (16.115.2 measured, 2026-12-14).
    expect(ws.getCell('E3').formula).toBe('SUM(#REF!)');
  });

  it('refuses a change whose columns hold more than cells, and keeps it', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('H7').value = 'far away';
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    // The core moves a whole sheet column; Excel moves only the table's
    // own rows (16.115.2 measured, 2026-12-14), so a cell outside them
    // is a refusal rather than a cell quietly moved.
    expect(() => table.commit()).toThrow(
      /the sheet holds H7, outside the table's rows/,
    );
    expect(rowsOf(ws)).toEqual([
      ['Q1', 'Q2', 'Q3'],
      [1, 2, 3],
      [4, 5, 6],
    ]);
    // The change still waits, as a refused row commit does.
    ws.getCell('H7').value = null;
    table.commit();
    expect(rowsOf(ws, 4)[0]).toEqual(['Q1', 'Mid', 'Q2', 'Q3']);
  });

  it('refuses the columns a merge, a note or a filter stands in', () => {
    const cases: [(ws: Worksheet) => void, RegExp][] = [
      [(ws) => ws.mergeCells('F3:G3'), /a merge \(F3:G3\) reaches column C/],
      [
        (ws) => (ws.getCell('F3').note = 'hi'),
        /a note \(F3\) reaches column C/,
      ],
      [
        (ws) => (ws.autoFilter = 'F8:G9'),
        /the sheet filter \(F8:G9\) reaches column C/,
      ],
      [
        (ws) => (ws.getColumn(6).width = 20),
        /column F says how wide or how hidden it is/,
      ],
      [
        (ws) => {
          for (const col of [2, 3, 4, 5, 6]) ws.getColumn(col).width = 20;
        },
        /column C says how wide or how hidden it is/,
      ],
      [
        (ws) => (ws.getCell('F3').value = { text: 'go', hyperlink: 'h' }),
        /a link \(F3\) reaches column C/,
      ],
    ];
    for (const [set, message] of cases) {
      const ws = threeWide().getWorksheet('S')!;
      set(ws);
      const table = ws.getTable('T')!;
      table.addColumn({ name: 'Mid' }, [9, 8], 1);
      expect(() => table.commit()).toThrow(message);
    }
  });

  it('puts a refused change back, columns and cells both', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    // A reference spanning sheets cannot follow a move, and the core
    // says so — after the first change has already gone in.
    wb.addWorksheet('T').getCell('A1').value = {
      formula: 'SUM(S:T!C3)',
    } as never;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Q4' }, [7, 7]);
    table.addColumn({ name: 'Mid' }, [9, 9], 1);
    // The first change is already in when the second is turned down, and
    // both are put back.
    expect(() => table.commit()).toThrow(/cannot move a reference across/);
    expect(rowsOf(ws, 5)).toEqual([
      ['Q1', 'Q2', 'Q3', null, null],
      [1, 2, 3, null, null],
      [4, 5, 6, null, null],
    ]);
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:D4');
  });

  it('puts back the columns and the formulas of a refused change', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    // The change would rewrite this one, which the trial workbook says
    // before anything on the sheet is touched.
    ws.getCell('A6').value = { formula: 'SUM(C1:C10)' } as never;
    // And this one the table's own name carries, so it is no reason.
    ws.getCell('A7').value = { formula: 'SUM(T[Q1])' } as never;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(/a formula reads the cells it would/);
    expect(rowsOf(ws, 4)).toEqual([
      ['Q1', 'Q2', 'Q3', null],
      [1, 2, 3, null],
      [4, 5, 6, null],
    ]);
    const back = ws.getTable('T')!.model;
    expect(back.tableRef).toBe('B2:D4');
    expect(back.columns.map((column) => column.name)).toEqual([
      'Q1',
      'Q2',
      'Q3',
    ]);
    expect(ws.getCell('A6').formula).toBe('SUM(C1:C10)');
    expect(ws.getCell('A7').formula).toBe('SUM(T[Q1])');
  });

  it('refuses a change a defined name would be rewritten by', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    wb.definedNames.add('S!C1:C10', 'Totals');
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(name Totals/,
    );
    expect(wb.definedNames.getRanges('Totals').ranges).toEqual([
      'S!$C$1:$C$10',
    ]);
    // A name of the column itself is gone altogether once the core takes
    // the column out, which is a change as well.
    const other = threeWide();
    other.definedNames.add('S!C3', 'Gone');
    const out = other.getWorksheet('S')!.getTable('T')!;
    out.removeColumns(1, 1);
    expect(() => out.commit()).toThrow(
      /a formula reads the cells it would move \(name Gone/,
    );
    // A name left of the change is left alone, and the change goes in.
    const fine = threeWide();
    fine.definedNames.add('S!A1', 'Corner');
    const going = fine.getWorksheet('S')!.getTable('T')!;
    going.addColumn({ name: 'Mid' }, [9, 8], 1);
    going.commit();
    expect(fine.getWorksheet('S')!.getTable('T')!.model.tableRef).toBe('B2:E4');
  });

  it('puts back a column it took out of the middle', () => {
    const ws = threeWide().getWorksheet('S')!;
    ws.getCell('A6').value = { formula: 'SUM(C1:C10)' } as never;
    const table = ws.getTable('T')!;
    table.removeColumns(1, 1);
    expect(() => table.commit()).toThrow(/a formula reads the cells it would/);
    expect(rowsOf(ws)).toEqual([
      ['Q1', 'Q2', 'Q3'],
      [1, 2, 3],
      [4, 5, 6],
    ]);
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Q2',
      'Q3',
    ]);
  });

  it('leaves the rows a new column has no value for empty', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addRow([7, 8, 9]);
    table.addColumn({ name: 'Mid' }, [9], 1);
    table.commit();
    expect(rowsOf(ws, 4)[2]).toEqual([4, null, 5, 6]);
    expect(ws.getCell('C5').value).toBe(null);
  });

  it('refuses the sheets whose rules the change would be written into', () => {
    const cases: [(wb: Workbook) => void, RegExp][] = [
      [
        (wb) =>
          wb.getWorksheet('S')!.addConditionalFormatting({
            ref: 'A3:A4',
            rules: [{ type: 'expression', formulae: ['$C3>0'], style: {} }],
          }),
        /a conditional format of "S" is written as formulas/,
      ],
      [
        (wb) =>
          (wb.getWorksheet('S')!.getCell('A6').dataValidation = {
            type: 'list',
            allowBlank: true,
            formulae: ['$C$1:$C$10'],
          }),
        /a data validation of "S" is written as formulas/,
      ],
      [
        (wb) => (wb.getWorksheet('S')!.pageSetup.printArea = 'A1:D10'),
        /a print area or print titles of "S" is written as formulas/,
      ],
      [
        (wb) =>
          wb.addWorksheet('U').addConditionalFormatting({
            ref: 'A1',
            rules: [{ type: 'expression', formulae: ['S!$C$3>0'], style: {} }],
          }),
        /a conditional format of "U" is written as formulas/,
      ],
    ];
    for (const [set, message] of cases) {
      const wb = threeWide();
      set(wb);
      const table = wb.getWorksheet('S')!.getTable('T')!;
      table.addColumn({ name: 'Mid' }, [9, 8], 1);
      // A rule is not a cell, so one the core would rewrite is turned
      // down before anything is changed.
      expect(() => table.commit()).toThrow(message);
    }
    // A rule on another sheet that says nothing of this one is no reason.
    const wb = threeWide();
    wb.addWorksheet('U').addConditionalFormatting({
      ref: 'A1',
      rules: [{ type: 'expression', formulae: ['$A$3>0'], style: {} }],
    });
    const going = wb.getWorksheet('S')!.getTable('T')!;
    going.addColumn({ name: 'Mid' }, [9, 8], 1);
    going.commit();
    expect(wb.getWorksheet('S')!.getTable('T')!.model.tableRef).toBe('B2:E4');
  });

  it('puts a column it added back when the rows are turned down', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    // A formula and a name to put back as they were: the name reads the
    // table, which the new column leaves as it is.
    wb.addWorksheet('U').getCell('A1').value = { formula: 'U!A2+1' } as never;
    wb.xcelljs.setName('Reads', 'T[Q2]');
    // One of the sheet's own as well, which the core keeps apart.
    wb.xcelljs.setName('Mine', 'T[Q2]', { sheet: 'S' });
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Last' }, [7, 7]);
    table.addRow([1, 2, 3, 4, 5]);
    expect(() => table.commit()).toThrow(/5 values/);
    expect(await wholeOf(wb)).toBe(was);
  });

  it('carries what a read file holds through the trial workbook', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    // A file written elsewhere holds formulas and names compat does not
    // write itself; the trial workbook takes every one of them, so an
    // ordinary file is not turned down for what it already carries.
    ws.getCell('A9').value = { formula: '_xlfn.IFS(A1>0,1,TRUE,2)' } as never;
    ws.getCell('A10').value = { formula: '[1]Sheet1!A1+1' } as never;
    wb.xcelljs.setName('Broken', 'S!#REF!');
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Last' }, [7, 7]);
    table.commit();
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:E4');
    expect(wb.xcelljs.names.map((name) => name.formula)).toEqual(['S!#REF!']);
  });

  it('takes a column out on its own, since it cannot be put back', async () => {
    const taken = [
      (table: Table) => table.addColumn({ name: 'Mid' }, [9, 8], 1),
      (table: Table) => table.addRow([1, 2, 3]),
      (table: Table) => table.removeColumns(1, 1),
      (table: Table) => {
        table.name = 'Sales';
      },
    ];
    for (const also of taken) {
      const wb = threeWide();
      const ws = wb.getWorksheet('S')!;
      const was = await wholeOf(wb);
      const table = ws.getTable('T')!;
      table.removeColumns(0, 1);
      also(table);
      // The core gives a column coming back a number of its own and
      // carries none of its format, so nothing that could be turned
      // down may follow a removal — it goes in a commit of its own.
      expect(() => table.commit()).toThrow(
        /taking a column out is committed on its own/,
      );
      expect(await wholeOf(wb)).toBe(was);
    }
    // On its own it goes in, rows read before it and all.
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.removeColumns(0, 1);
    table.commit();
    expect(rowsOf(ws, 2)).toEqual([
      ['Q2', 'Q3'],
      [2, 3],
      [5, 6],
    ]);
  });

  it('leaves the columns alone when the rows are turned down', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.addRow([1, 2, 3, 4, 5]);
    // Said after the columns have gone in, so they come back.
    expect(() => table.commit()).toThrow(/5 values/);
    expect(await wholeOf(wb)).toBe(was);
    // The change still waits: taking the row back lets both go in.
    table.removeRows(0, 3);
    table.addRow([1, 9, 2, 3]);
    table.commit();
    expect(rowsOf(ws, 4)[1]).toEqual([1, 9, 2, 3]);
  });

  it('writes nothing at all when a change is turned down', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('A6').value = { formula: 'SUM(T[Q1])' } as never;
    ws.getCell('A7').value = { formula: 'SUM(C1:C10)' } as never;
    wb.definedNames.add('S!C3', 'Gone');
    // One of the sheet's own, which only the core puts there.
    wb.xcelljs.setName('Mine', 'S!$C$3', { sheet: 'S' });
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    expect(() => table.commit()).toThrow(/a formula reads the cells/);
    // Byte for byte, the names and the table's own part included.
    expect(await wholeOf(wb)).toBe(was);
  });

  it('takes a column change made before a row change', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.addRow([7, 7, 7, 7], 0);
    table.commit();
    expect(rowsOf(ws, 4)).toEqual([
      ['Q1', 'Mid', 'Q2', 'Q3'],
      [7, 7, 7, 7],
      [1, 9, 2, 3],
    ]);
  });

  it('takes a row change and a column change together', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // The rows are read first, so they are as wide as the table is now;
    // a column change keeps them in step, and a row nobody touched is
    // still left alone.
    table.addRow([7, 8, 9]);
    table.removeRows(0, 1);
    table.addRow([1, 2, 3], 0);
    // A value for a row the table does not have is left where ExcelJS
    // leaves it: out (4.4.0 measured, 2026-12-14 — a fourth value for
    // three rows was dropped).
    table.addColumn({ name: 'Mid' }, [9, 8, 7, 6], 1);
    table.commit();
    expect(ws.getCell('B5').value).toBe(7);
    expect(rowsOf(ws, 4)).toEqual([
      ['Q1', 'Mid', 'Q2', 'Q3'],
      [1, 9, 2, 3],
      [4, 8, 5, 6],
    ]);
  });

  it('leaves what stands left of the columns alone', () => {
    const ws = threeWide().getWorksheet('S')!;
    ws.mergeCells('A3:A4');
    const table = ws.getTable('T')!;
    // The merge is left of the column going in, so nothing about it has
    // to move and the change goes through.
    table.addColumn({ name: 'Mid' }, [9, 8], 2);
    table.commit();
    expect(rowsOf(ws, 4)[0]).toEqual(['Q1', 'Q2', 'Mid', 'Q3']);
  });

  it('says what a column going in cannot be given', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const loose = (column: unknown) => table.addColumn(column as never, [], 1);
    expect(() => loose('Mid')).toThrow(/needs an object with a name/);
    expect(() => loose(null)).toThrow(/needs an object with a name/);
    for (const name of [undefined, '', '   ', 'x'.repeat(256)])
      expect(() => loose({ name })).toThrow(
        /a table column name must have 1–255 characters/,
      );
    expect(() => table.addColumn({ name: 'First' }, [], 0)).toThrow(
      /cannot put a column before the first one of table "T"/,
    );
    // What a column says is checked as `addTable` checks it.
    expect(() => loose({ name: 'Mid', width: 3 })).toThrow(
      /`width` in a table column/,
    );
    expect(() => loose({ name: 'Mid', style: { colour: 1 } })).toThrow(
      /`colour` in a table column's style/,
    );
    expect(() => table.addColumn({ name: 'q2' }, [], 1)).toThrow(
      /already has a column called "q2"/,
    );
    expect(() => table.addColumn({ name: 'Mid' }, 'ab' as never, 1)).toThrow(
      /a table column needs an array of values/,
    );
    expect(() => table.addColumn({ name: 'Mid' }, [], -1)).toThrow(
      /index must be a whole number from 0 to 3, not -1/,
    );
  });

  it('gives a column going in all that `addTable` gives one', async () => {
    const bold = { font: { bold: true } } as const;
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable(plain({ totalsRow: true }));
    const table = ws.getTable('T')!;
    table.addColumn(
      {
        name: 'c',
        totalsRowFunction: 'custom',
        totalsRowFormula: 'ROW()',
        totalsRowResult: 4,
        filterButton: true,
        style: bold,
      },
      [5],
      // Past the last column is at the end, as in ExcelJS.
      9,
    );
    table.addColumn({ name: 'd', totalsRowFunction: 'max' }, [7, 8]);
    table.commit();
    expect(table.tableRef).toBe('A1:D4');
    expect(ws.getCell('C4').value).toEqual({ formula: 'ROW()', result: 4 });
    expect(ws.getCell('D4').formula).toBe('SUBTOTAL(104,T[d])');
    // The cells the values reach, the header and the total, as `addTable`.
    expect(
      ['C1', 'C2', 'C3', 'C4', 'D1'].map(
        (cell) => ws.getCell(cell).font?.bold ?? false,
      ),
    ).toEqual([true, true, false, true, false]);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!.getTable('T')!.model.columns;
    expect(read.map((column) => column.filterButton)).toEqual([
      false,
      false,
      true,
      false,
    ]);
    expect(read[2]).toMatchObject({
      totalsRowFunction: 'custom',
      totalsRowFormula: 'ROW()',
    });
  });

  it('keeps what a column going in totals for a row not shown yet', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addTable(plain({ headerRow: false }));
    const table = ws.getTable('T')!;
    table.addColumn(
      {
        name: 'c',
        totalsRowFunction: 'sum',
        totalsRowResult: 11,
        // There is no header row to draw it in.
        filterButton: true,
      },
      [5, 6],
    );
    table.commit();
    expect(ws.getCell('C3').value).toBeNull();
    table.totalsRow = true;
    table.commit();
    expect(ws.getCell('C3').formula).toBe('SUBTOTAL(109,T[c])');
  });

  it('says what a column coming out cannot be', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    expect(() => table.removeColumns(3)).toThrow(
      /index must be a whole number from 0 to 2, not 3/,
    );
    expect(() => table.removeColumns(0, 0)).toThrow(
      /count must be a whole number from 1, not 0/,
    );
    expect(() => table.removeColumns(2, 2)).toThrow(
      /has 3 columns, so 2 of them cannot be taken out at 2/,
    );
    expect(() => table.removeColumns(0, 3)).toThrow(
      /cannot leave table "T" with no columns/,
    );
  });

  it('gives a table with a totals row a column, with an empty totals cell', async () => {
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // A column coming in totals nothing, so its totals cell is empty,
    // and what the columns beside it total stays theirs — the same as
    // ExcelJS (4.4.0, 2026-12-15 measured) and as Excel.
    table.addColumn({ name: 'c' }, [5, 6]);
    table.commit();
    expect(table.tableRef).toBe('B2:D5');
    expect(ws.getCell('D2').value).toBe('c');
    expect(ws.getCell('D3').value).toBe(5);
    expect(ws.getCell('D4').value).toBe(6);
    expect(ws.getCell('D5').value).toBeNull();
    expect(ws.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(109,T[b])',
      result: undefined,
    });
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    const got = read.getWorksheet('S')!.getTable('T')!;
    expect(got.tableRef).toBe('B2:D5');
    expect(read.getWorksheet('S')!.getCell('D2').value).toBe('c');
  });

  it('takes a column out of a table with a totals row', async () => {
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // The column going out takes its totals cell with it.
    table.removeColumns(1, 1);
    table.commit();
    expect(table.tableRef).toBe('B2:B5');
    expect(ws.getCell('C5').value).toBeNull();
    expect(ws.getCell('B5').value).toBe('Total');
    expect(await wb.xlsx.writeBuffer()).toBeTruthy();
  });

  it('refuses a column change a totals formula of a file would follow', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        {
          name: 'Q2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(C3:C4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The core moves a column and rewrites what reads the cells it
    // passes, the totals cell's own formula among them; ExcelJS leaves
    // it. The stand-in workbook carries what the totals cell holds, so
    // this is said before anything is written.
    const wb = new Workbook();
    await wb.xlsx.load(
      (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(S!C5: SUM\(C3:C4\)\)/u,
    );
    expect(table.tableRef).toBe('B2:C5');
  });

  it('refuses a column change ExcelJS would write the totals row around', () => {
    // ExcelJS writes the totals row by position: the first column's
    // cell takes its label, every other column's its function's
    // formula or nothing (4.4.0, 2026-12-15 measured). Excel opens
    // both its files and ours without repairing either, so where the
    // two would say different things the commit is turned down — read
    // off the **cells**, so a file spelling a label the cell does not
    // hold is not turned down for it.
    const build = (columns: { name: string; [key: string]: unknown }[]) => {
      const wb = new Workbook();
      wb.addWorksheet('S').addTable({
        name: 'T',
        ref: 'B2',
        headerRow: true,
        totalsRow: true,
        columns,
        rows: [
          [1, 2, 3],
          [4, 5, 6],
        ],
      });
      return wb.getWorksheet('S')!.getTable('T')!;
    };
    const label = { name: 'Q1', totalsRowLabel: 'All' };
    const sum = { name: 'Q2', totalsRowFunction: 'sum' };
    const count = { name: 'Q3', totalsRowFunction: 'count' };
    const front = build([label, sum, count]);
    front.removeColumns(0, 1);
    expect(() => front.commit()).toThrow(
      /the totals row would begin with "Q2", which leaves the formula SUBTOTAL\(109,T\[Q2\]\) in that cell, and ExcelJS writes "Total" there/u,
    );
    const headless = build([
      { name: 'Q1', totalsRowFunction: 'sum' },
      sum,
      count,
    ]);
    headless.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => headless.commit()).toThrow(
      /the totals row would begin with "Q1", which leaves the formula SUBTOTAL\(109,T\[Q1\]\) in that cell/u,
    );
    const middle = build([label, { name: 'Q2', totalsRowLabel: 'Mid' }, count]);
    middle.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => middle.commit()).toThrow(
      /column "Q2" leaves "Mid" in the totals row/u,
    );
  });

  it('refuses a column change a row write under a range link would stop', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
        { name: 'Q3', totalsRowFunction: 'count' },
      ],
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
    });
    // A link over a range is no cell, so the stand-in workbook carries
    // none — and the core turns down a write that would give one of
    // its cells a link of its own. The columns move before the rows
    // are written and cannot be put back, so the trial write's links
    // are read against this sheet's ranges before anything is touched.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</sheetData>',
                '</sheetData><hyperlinks><hyperlink ref="A1" location="S!A1" display="g"/><hyperlink ref="D3:D4" location="S!A1" display="x"/></hyperlinks>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    const link = { text: 'y', hyperlink: 'https://e.test' };
    table.addColumn({ name: 'Qx' }, [9, 9]);
    table.removeRows(0, 1);
    // A link of its own on `B3`, which no range covers, and one on
    // `D3`, which the range does: only the second is in the way.
    table.addRow([link, 2, link, 4], 0);
    expect(() => table.commit()).toThrow(
      /D3 is in the hyperlink over D3:D4; it can only be changed as a whole/u,
    );
    expect(table.tableRef).toBe('B2:D5');
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    expect(read.getWorksheet('S')!.getTable('T')!.tableRef).toBe('B2:D5');
  });

  it('refuses a column change a totals formula of the part alone would follow', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        {
          name: 'Q2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(C3:C4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The cell is empty and the formula lives in the table part alone.
    // ExcelJS writes the part's formula into the cell as soon as a
    // column moves (4.4.0, 2026-12-16 measured), so the two would part
    // ways over the cell before anything else.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<c r="C5"[\s\S]*?<\/c>/u, ''),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /column "Q2" leaves nothing in the totals row, and ExcelJS writes the column's total there/u,
    );
  });

  it('gives a column to a table whose label lives in the part alone', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowLabel: 'Mid' },
        { name: 'Q3', totalsRowFunction: 'count' },
      ],
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
    });
    // ExcelJS writes such a file: a label in the part with the cell
    // left empty. What a reader sees is the cell, and ExcelJS leaves
    // it empty through a column change too — so this is not a commit
    // the two would say different things about.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<c r="C5"[\s\S]*?<\/c>/u, ''),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    table.commit();
    expect(table.tableRef).toBe('B2:E5');
    expect(ws.getCell('C5').value).toBeNull();
    expect(ws.getCell('D5').value).toBeNull();
  });

  it('refuses a column change when the first totals cell says its own thing', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The cell says one thing and the part another; ExcelJS writes the
    // part's label over the cell as soon as a column moves, so the two
    // would part ways here.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/sharedStrings.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('>All<', '>Other<'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9]);
    expect(() => table.commit()).toThrow(
      /the totals row would begin with "Q1", which leaves "Other" in that cell, and ExcelJS writes "All" there/u,
    );
  });

  it("refuses a column change another table's part formula would follow", async () => {
    const built = new Workbook();
    const sheet = built.addWorksheet('S');
    sheet.addTable({
      name: 'U',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'R1', totalsRowLabel: 'All' },
        {
          name: 'R2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(G3:G4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    sheet.addTable({
      name: 'T',
      ref: 'F2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // `U` keeps its total in the part alone, with the cell left empty,
    // and it reads the cells a column going into `T` would move. The
    // core rewrites such a formula with the columns, so the stand-in
    // carries the part's as well as the cell's.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<c r="C5"[\s\S]*?<\/c>/u, ''),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(S!C5: SUM\(G3:G4\)\)/u,
    );
  });

  it("refuses a column change another table's part formula alone would follow", async () => {
    const built = new Workbook();
    const sheet = built.addWorksheet('S');
    sheet.addTable({
      name: 'U',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'R1', totalsRowLabel: 'All' },
        {
          name: 'R2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(G3:G4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    sheet.addTable({
      name: 'T',
      ref: 'F2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // `U` says one total in its cell and another in the part, and the
    // part's reads the cells a column going into `T` would move. A
    // totals cell carries one formula on the stand-in, so the two are
    // said apart here instead.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<c r="C5"[\s\S]*?<\/c>/u, '<c r="C5"><f>ROW()</f></c>'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /S!C5 says ROW\(\) and table "U" says SUM\(G3:G4\) of the same column/u,
    );
  });

  it('refuses a column change that would leave a built-in total out', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The part totals the column and the cell is empty: ExcelJS writes
    // its `SUBTOTAL` into that cell as the columns move (4.4.0,
    // 2026-12-16 measured), and the core leaves it empty.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<c r="C5"[\s\S]*?<\/c>/u, ''),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /column "Q2" leaves nothing in the totals row, and ExcelJS writes the column's total there/u,
    );
  });

  it('refuses a column change a totals formula the cell does not hold would follow', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        {
          name: 'Q2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(C3:C4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The cell says one formula and the part another. ExcelJS writes
    // the part's into the cell, word for word and unmoved, as soon as
    // a column moves — the core keeps the cell and rewrites the part
    // (4.4.0, 2026-12-16 measured), so the two part ways twice over.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace('<f>SUM(C3:C4)</f>', '<f>ROW()</f>'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /column "Q2" leaves "ROW\(\)" in the totals row, and ExcelJS writes "SUM\(C3:C4\)" there/u,
    );
  });

  it('refuses a column change that would leave a number in the totals row', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        {
          name: 'Q2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(C3:C4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // A column totalling nothing with a number in its totals cell:
    // ExcelJS empties that cell as the columns move (4.4.0, 2026-12-16
    // measured), and the core carries the number along.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<c r="C5"><f>SUM(C3:C4)</f></c>',
                '<c r="C5"><v>42</v></c>',
              ),
          ),
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<tableColumn id="2" name="Q2" totalsRowFunction="custom"><totalsRowFormula>SUM(C3:C4)</totalsRowFormula></tableColumn>',
                '<tableColumn id="2" name="Q2"/>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /column "Q2" leaves a value of its own in the totals row, and ExcelJS writes nothing there/u,
    );
  });

  it('refuses a column change that would leave a total ExcelJS drops', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The cell totals the column and the part says the column totals
    // nothing: ExcelJS writes the part's word, which is to empty the
    // cell.
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(' totalsRowFunction="sum"', ''),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Qx' }, [9, 9], 1);
    expect(() => table.commit()).toThrow(
      /column "Q2" leaves the formula SUBTOTAL\(109,T\[Q2\]\) in the totals row, and ExcelJS writes nothing there/u,
    );
  });

  it('refuses a row change that would leave a number in the totals row', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        {
          name: 'Q2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(C3:C4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // ExcelJS writes the totals row from the part on every commit, so
    // the row moving **down** drops the same cells a column moving
    // sideways does: the `42` is gone from the row an `addRow` puts
    // the totals in (4.4.0, 2026-12-16 measured).
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<c r="C5"><f>SUM(C3:C4)</f></c>',
                '<c r="C5"><v>42</v></c>',
              ),
          ),
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<tableColumn id="2" name="Q2" totalsRowFunction="custom"><totalsRowFormula>SUM(C3:C4)</totalsRowFormula></tableColumn>',
                '<tableColumn id="2" name="Q2"/>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addRow([5, 6]);
    expect(() => table.commit()).toThrow(
      /cannot change the rows of table "T": column "Q2" leaves a value of its own in the totals row, and ExcelJS writes nothing there/u,
    );
    expect(table.tableRef).toBe('B2:C5');
    expect(ws.getCell('C5').value).toBe(42);
  });

  it('refuses a row write that leaves the table as tall as it was', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        {
          name: 'Q2',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(C3:C4)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // The totals row stays where it is, but ExcelJS writes it from the
    // part on any commit that touched the table — a row taken away and
    // another put in empties the `42` all the same (4.4.0, 2026-12-16
    // measured).
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<c r="C5"><f>SUM(C3:C4)</f></c>',
                '<c r="C5"><v>42</v></c>',
              ),
          ),
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<tableColumn id="2" name="Q2" totalsRowFunction="custom"><totalsRowFormula>SUM(C3:C4)</totalsRowFormula></tableColumn>',
                '<tableColumn id="2" name="Q2"/>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.removeRows(0, 1);
    table.addRow([7, 8], 0);
    expect(() => table.commit()).toThrow(
      /cannot change the rows of table "T": column "Q2" leaves a value of its own in the totals row/u,
    );
    expect(ws.getCell('C5').value).toBe(42);
    expect(ws.getCell('B3').value).toBe(1);
  });

  it('refuses a row change when the first totals cell says its own thing', async () => {
    const built = new Workbook();
    built.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // A row taken away moves the totals row up, and ExcelJS writes the
    // part's label into its new first cell — the cell's own word is
    // dropped (4.4.0, 2026-12-16 measured).
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/sharedStrings.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('>All<', '>Other<'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.removeRows(0, 1);
    expect(() => table.commit()).toThrow(
      /cannot change the rows of table "T": the totals row would begin with "Q1", which leaves "Other" in that cell, and ExcelJS writes "All" there/u,
    );
    expect(table.tableRef).toBe('B2:C5');
  });

  it('refuses a column change that would move the totals row both ways', () => {
    const wb = made();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'c' }, [5, 6]);
    table.addRow([1, 2, 3]);
    expect(() => table.commit()).toThrow(
      /its totals row would have to move both ways at once/u,
    );
    expect(table.tableRef).toBe('B2:C5');
  });

  it('leaves a value past the last data row of a new column alone', () => {
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // The totals row is no data row, so the third value has nowhere to
    // go — ExcelJS leaves it too.
    table.addColumn({ name: 'c' }, [5, 6, 7]);
    table.commit();
    expect(ws.getCell('D4').value).toBe(6);
    expect(ws.getCell('D5').value).toBeNull();
  });

  it('refuses columns the sheet it was read from no longer holds', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    // The core can be gone through without compat seeing it.
    ws.core.renameTable('T', 'Other');
    ws.core.renameTable('Other', 'T');
    ws.core.resizeTable('T', 'B2:D5');
    expect(() => table.commit()).toThrow(
      /the table "T" these changes were read from is not the one on the sheet now/,
    );
  });

  it('refuses the columns a rule or another table stands in', () => {
    const cases: [(ws: Worksheet) => void, RegExp][] = [
      [
        (ws) =>
          (ws.getCell('F3').dataValidation = {
            type: 'whole',
            operator: 'greaterThan',
            formulae: [1],
          }),
        /a data validation \(F3\) reaches column C/,
      ],
      [
        (ws) =>
          ws.addConditionalFormatting({
            ref: 'F3:F4',
            rules: [{ type: 'expression', formulae: ['TRUE()'], style: {} }],
          }),
        /a conditional format \(F3:F4\) reaches column C/,
      ],
      [
        (ws) =>
          ws.addTable({
            name: 'Other',
            ref: 'F3',
            headerRow: true,
            columns: [{ name: 'x' }],
            rows: [[1]],
          }),
        /another table \(F3:F4\) reaches column C/,
      ],
      [
        (ws) => (ws.getColumn(3).hidden = true),
        /column C says how wide or how hidden it is/,
      ],
      [
        (ws) =>
          ws.addImage(
            ws.workbook.addImage({ buffer: PNG as never, extension: 'png' }),
            'A1:A2',
          ),
        /the sheet holds a picture/,
      ],
      [
        (ws) => (ws.core.columnPageBreaks = [{ after: 4 }]),
        /a page break stands at column C or after it/,
      ],
      [
        (ws) => (ws.getCell('E1').value = 'above the table'),
        /the sheet holds E1, outside the table's rows/,
      ],
    ];
    for (const [set, message] of cases) {
      const ws = threeWide().getWorksheet('S')!;
      set(ws);
      const table = ws.getTable('T')!;
      table.addColumn({ name: 'Mid' }, [9, 8], 1);
      expect(() => table.commit()).toThrow(message);
    }
  });

  /** The same table with no header row, which counts from the top. */
  const headerless = (): Worksheet => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'B2',
      headerRow: false,
      columns: [{ name: 'Q1' }, { name: 'Q2' }, { name: 'Q3' }],
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
    });
    return ws;
  };

  it('counts a row taken away as something a removal cannot share with', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.removeColumns(1, 1);
    table.removeRows(0, 2);
    // A removal is committed on its own, and a row taken away is a
    // change like any other: only the rows that were written used to
    // count, so `removeRows` rode along and the column went for good.
    expect(() => table.commit()).toThrow(
      /taking a column out is committed on its own/,
    );
    expect(await wholeOf(wb)).toBe(was);
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:D4');
  });

  it('keeps a shorter row list out of a commit that takes a column out', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }],
      rows: [
        [1, 2],
        [3, 4],
        [5, 6],
      ],
    });
    const table = ws.getTable('T')!;
    table.removeColumns(1, 1);
    // Taken off the end, where every row left is the array it was read
    // as: the rows used to count as untouched and ride along, and the
    // table came back a row shorter with its column gone for good.
    table.removeRows(2, 1);
    expect(() => table.commit()).toThrow(
      /taking a column out is committed on its own/,
    );
  });

  it('pushes what stands beside the table along when a column goes on the end', () => {
    const ws = threeWide().getWorksheet('S')!;
    ws.getCell('E2').value = 'keep';
    ws.getCell('E3').value = 'also';
    ws.getCell('E3').font = { bold: true };
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Q4' }, [7, 8]);
    table.commit();
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:E4');
    expect(rowsOf(ws, 4)).toEqual([
      ['Q1', 'Q2', 'Q3', 'Q4'],
      [1, 2, 3, 7],
      [4, 5, 6, 8],
    ]);
    // The table used to be taken over the cells standing there, which
    // lost both values and left the bold on the new one. Excel moves
    // what stands in the table's own rows along.
    expect(ws.getCell('F2').value).toBe('keep');
    expect(ws.getCell('F3').value).toBe('also');
    expect(ws.getCell('F3').font?.bold).toBe(true);
    expect(ws.getCell('E3').font?.bold).toBeUndefined();
  });

  it('writes a new column from the top where the table has no header', async () => {
    const cells = (ws: Worksheet, width: number) =>
      [2, 3].map((row) =>
        Array.from(
          { length: width },
          (_, at) => (ws.getCell(row, 2 + at).value as unknown) ?? null,
        ),
      );
    let ws = headerless();
    let table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Mid',
      'Q2',
      'Q3',
    ]);
    // The first row is data here, so the values start there: they used
    // to be written a row down, as if the top row were a header.
    expect(cells(ws, 4)).toEqual([
      [1, 9, 2, 3],
      [4, 8, 5, 6],
    ]);
    ws = headerless();
    table = ws.getTable('T')!;
    table.addColumn({ name: 'Last' }, [7, 6]);
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Q2',
      'Q3',
      'Last',
    ]);
    expect(cells(ws, 4)).toEqual([
      [1, 2, 3, 7],
      [4, 5, 6, 6],
    ]);
    // The name goes in the file as well: a column the core named itself
    // was written as "Column1" before.
    const back = new Workbook();
    await back.xlsx.load(await ws.workbook.xlsx.writeBuffer());
    expect(
      back
        .getWorksheet('S')!
        .getTable('T')!
        .model.columns.map((c) => c.name),
    ).toEqual(['Q1', 'Q2', 'Q3', 'Last']);
  });

  it('reads the table’s name in a string as the text it is', () => {
    const ws = threeWide().getWorksheet('S')!;
    const formula = '"T["&SUM(C1:C10)&"]"';
    ws.getCell('A6').value = { formula } as never;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    // `T[` inside a string is text, not a structured reference: reading
    // it as one took the range between the quotes out of the comparison
    // and let `SUM(C1:C10)` be rewritten without a word.
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(S!A6/,
    );
    expect(ws.getCell('A6').formula).toBe(formula);
  });

  it('tells the cells apart by where they are, not by how many say it', () => {
    const ws = threeWide().getWorksheet('S')!;
    ws.getCell('A6').value = { formula: 'C3' } as never;
    const table = ws.getTable('T')!;
    // The new column says what A6 said, so counting the workbook's
    // formulas made the two cancel out and the change went in.
    table.addColumn({ name: 'Mid' }, [{ formula: 'C3' } as never, 8], 1);
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(S!A6/,
    );
    expect(ws.getCell('A6').formula).toBe('C3');
  });

  it('leaves a shared formula gathered when the rows are turned down', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('A7').value = { formula: 'A6+1' } as never;
    ws.getCell('A8').value = { sharedFormula: 'A7', result: 1 } as never;
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [7, 7], 1);
    table.addRow([1, 2, 3, 4, 5]);
    expect(() => table.commit()).toThrow(/5 values/);
    // The core spreads a shared group as it moves a column, and taking
    // the column back out does not gather it again — so nothing moves
    // until the rows have been settled as well.
    expect(await wholeOf(wb)).toBe(was);
  });

  it('reads the cells the sheet holds, not every column it reaches', () => {
    const ws = threeWide().getWorksheet('S')!;
    ws.getCell('XFC3').value = 5;
    const took = vi.spyOn(ws, 'snapshotCells');
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.commit();
    // A cell far out used to make every coordinate between the table
    // and it — 49,000 here, and millions on a table of 500 rows.
    expect(
      Math.max(...took.mock.calls.map(([cells]) => [...cells].length)),
    ).toBeLessThan(100);
    expect(ws.getCell('XFD3').value).toBe(5);
    took.mockRestore();
  });

  it('turns down a row that would be written into an array formula', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    // An array formula over two of the table's own cells, left of the
    // column going in: the stand-in workbook carries the array, so the
    // cell the row cannot be written into is said before anything moves.
    ws.getCell('B3').value = {
      formula: 'ROW(A1:A2)',
      shareType: 'array',
      ref: 'B3:B4',
    } as never;
    // A shared group as well: the core spreads one as it moves a
    // column, and putting the column back would not gather it again.
    ws.getCell('A7').value = { formula: 'A6+1' } as never;
    ws.getCell('A8').value = { sharedFormula: 'A7', result: 1 } as never;
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 2);
    table.addColumn({ name: 'Last' }, [7, 7]);
    table.addRow([99, 0, 0, 0, 0], 1);
    expect(() => table.commit()).toThrow(/inside the array formula B3:B4/);
    expect(await wholeOf(wb)).toBe(was);
  });

  it('refuses a column going in where the sheet reaches the last one', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('XFD3').value = 1;
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    // The core moves a whole sheet column, and there is nowhere past the
    // last one for the cell standing there to go.
    expect(() => table.commit()).toThrow(
      /the sheet reaches column XFD, and a column going in would push it past XFD/,
    );
    expect(await wholeOf(wb)).toBe(was);
  });

  it('reads a doubled quote inside a string as one quote', () => {
    const ws = threeWide().getWorksheet('S')!;
    // Nothing here is a reference: the quotes carry the lot, doubled
    // ones and all, so the change goes in.
    const formula = '"he said ""T[Q2]"" about C3"';
    ws.getCell('A6').value = { formula } as never;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.commit();
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:E4');
    expect(ws.getCell('A6').formula).toBe(formula);
  });

  it('lets the formulas of a column taken out go with it', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('C3').value = { formula: 'B3+1' } as never;
    // A formula on another sheet, which no column of this one moves.
    wb.addWorksheet('U').getCell('A1').value = { formula: 'A2+1' } as never;
    const table = ws.getTable('T')!;
    table.removeColumns(1, 1);
    table.commit();
    expect(ws.getTable('T')!.model.tableRef).toBe('B2:C4');
    expect(ws.getCell('C3').value).toBe(3);
    expect(wb.getWorksheet('U')!.getCell('A1').formula).toBe('A2+1');
  });

  it('renames a table and its column, and what reads them follows', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('A6').value = { formula: 'SUM(T[Q2])' } as never;
    wb.addWorksheet('U').getCell('A1').value = {
      formula: 'SUM(T[Q2])',
    } as never;
    wb.xcelljs.setName('Reads', 'T[Q2]');
    const table = ws.getTable('T')!;
    table.name = 'Sales';
    table.getColumn(1).name = 'Mid';
    // Nothing is written until the commit, and both read back as they
    // will be, as in ExcelJS.
    expect(table.name).toBe('Sales');
    expect(table.getColumn(1).name).toBe('Mid');
    expect(ws.getCell('A6').formula).toBe('SUM(T[Q2])');
    table.commit();
    expect(ws.getTable('T')).toBeUndefined();
    expect(ws.getTable('Sales')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Mid',
      'Q3',
    ]);
    expect(ws.getCell('C2').value).toBe('Mid');
    // The core rewrites every structured reference of the workbook, on
    // this sheet and the others, and the defined names with them — which
    // is what Excel does. ExcelJS writes the name and leaves them
    // reading a table that is gone (4.4.0 measured, 2026-12-14).
    expect(ws.getCell('A6').formula).toBe('SUM(Sales[Mid])');
    expect(wb.getWorksheet('U')!.getCell('A1').formula).toBe('SUM(Sales[Mid])');
    expect(wb.xcelljs.names.map((name) => name.formula)).toEqual([
      'Sales[Mid]',
    ]);
  });

  it('hands back the renamed table as the same object', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.name = 'Sales';
    table.addRow([7, 8, 9]);
    table.commit();
    expect(ws.getTable('Sales')).toBe(table);
    expect(ws.getTable('T')).toBeUndefined();
    // A table made under the old name afterwards is a table of its own
    // and leaves the renamed one where it is.
    ws.addTable({
      name: 'T',
      ref: 'B8',
      headerRow: true,
      columns: [{ name: 'X' }],
      rows: [[1]],
    });
    table.addRow([1, 2, 3]);
    table.commit();
    expect(ws.getTable('Sales')!.height).toBe(4);
  });

  it('renames a column of a table that carries a totals row', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2', totalsRowFunction: 'sum' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    const table = ws.getTable('T')!;
    // A rename moves no cell, so the totals row is no reason to say no.
    table.getColumn(1).name = 'Mid';
    table.commit();
    expect(ws.getCell('C2').value).toBe('Mid');
    expect(ws.getCell('C5').value).toEqual({ formula: 'SUBTOTAL(109,T[Mid])' });
  });

  it('renames a column of a table with no header row, writing no cell', () => {
    const ws = headerless();
    const table = ws.getTable('T')!;
    table.getColumn(1).name = 'Mid';
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Mid',
      'Q3',
    ]);
    // The first row is data, and the name lives in the table alone.
    expect(ws.getCell('C2').value).toBe(2);
  });

  it('writes nothing at all when a rename is turned down', async () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    wb.addWorksheet('U').addTable({
      name: 'Other',
      ref: 'A1',
      headerRow: true,
      columns: [{ name: 'X' }],
      rows: [[1]],
    });
    const was = await wholeOf(wb);
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.name = 'Other';
    // A table's name is the whole workbook's, so the stand-in carries
    // every sheet's tables and says this before the column moves.
    expect(() => table.commit()).toThrow(
      /another table or defined name is called that/,
    );
    expect(await wholeOf(wb)).toBe(was);
  });

  it('says what a table name cannot be', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.name = 'A1';
    // The core keeps Excel's rule; ExcelJS writes a file Excel repairs
    // (4.4.0 measured, 2026-12-14 — a table called `A1` went through).
    expect(() => table.commit()).toThrow(/reads as a cell reference/);
    // The change is still waiting, so a name that will do goes in.
    table.name = 'Sales';
    table.commit();
    expect(ws.getTable('Sales')).toBe(table);
    for (const bad of ['', '   ', 5, 'x'.repeat(256)])
      expect(() => {
        table.name = bad as never;
      }).toThrow(/a table name must have 1–255 characters/);
  });

  it('says what a column name cannot be', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // A name is read against the names the commit is left with, not
    // the ones it passes through, so this is said as it is committed.
    table.getColumn(1).name = 'q3';
    expect(() => table.commit()).toThrow(/would have two columns called "q3"/);
    table.getColumn(1).name = 'Q2';
    expect(() => {
      table.getColumn(3).name = 'x';
    }).toThrow(/index must be a whole number from 0 to 2, not 3/);
    expect(() => {
      table.getColumn(1).name = '  ';
    }).toThrow(/1–255 characters/);
    // The name it already has is no change at all.
    table.getColumn(1).name = 'Q2';
    table.commit();
    expect(table.getColumn(1).name).toBe('Q2');
  });

  it('keeps a waiting rename on its own column', () => {
    let ws = threeWide().getWorksheet('S')!;
    let table = ws.getTable('T')!;
    table.getColumn(2).name = 'Last';
    // The column going in moves the rename along with its column.
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    expect([0, 1, 2, 3].map((i) => table.getColumn(i).name)).toEqual([
      'Q1',
      'Mid',
      'Q2',
      'Last',
    ]);
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Mid',
      'Q2',
      'Last',
    ]);
    ws = threeWide().getWorksheet('S')!;
    table = ws.getTable('T')!;
    table.getColumn(1).name = 'Mid';
    table.getColumn(2).name = 'Last';
    table.removeColumns(1, 1);
    // The rename of the column taken out goes with it, and the one after
    // it moves down. A removal still goes in a commit of its own.
    expect([0, 1].map((i) => table.getColumn(i).name)).toEqual(['Q1', 'Last']);
    expect(() => table.commit()).toThrow(
      /taking a column out is committed on its own/,
    );
    // A column this commit put in can be taken out again as well.
    ws = threeWide().getWorksheet('S')!;
    table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.removeColumns(1, 1);
    expect([0, 1, 2].map((i) => table.getColumn(i).name)).toEqual([
      'Q1',
      'Q2',
      'Q3',
    ]);
    expect(() => table.commit()).toThrow(
      /taking a column out is committed on its own/,
    );
  });

  it('refuses to rename a table the file spells two ways', async () => {
    const given = repack(
      new Uint8Array(
        (await threeWide().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                'name="T" displayName="T"',
                'name="Internal" displayName="T"',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const ws = read.getWorksheet('S')!;
    // compat looks a table up by the file's `name`, as ExcelJS does, and
    // the core renames the one the formulas use.
    const table = ws.getTable('Internal')!;
    table.name = 'Sales';
    expect(() => table.commit()).toThrow(
      /the file calls it "Internal" and its formulas "T", and only the second can be renamed/,
    );
    expect(ws.getTable('Internal')).toBe(table);
  });

  /**
   * Two tables on a sheet, the second carrying a totals row, so a file
   * can be made that says something about the second which the core
   * keeps as it found it.
   */
  const twoTables = () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'Sales',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2', totalsRowFunction: 'sum' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    ws.addTable({
      name: 'Other',
      ref: 'F2',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'X' }, { name: 'Y', totalsRowFunction: 'sum' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    return wb;
  };

  const spelled = async (part: string, edit: (text: string) => string) => {
    const given = repack(
      new Uint8Array(
        (await twoTables().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        [part]: (bytes) =>
          new TextEncoder().encode(edit(new TextDecoder().decode(bytes))),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    return read;
  };

  const bytes = async (wb: Workbook) =>
    Buffer.from((await wb.xlsx.writeBuffer()) as never).toString('hex');

  it('writes nothing at all when a name the stand-in cannot try is turned down', async () => {
    for (const [edit, to, said] of [
      [
        // A formula the file spells in a way the core keeps as it found
        // it: renaming would lose what it holds, so the core says no —
        // and the stand-in workbook, which is built from what the core
        // models, cannot know it beforehand.
        (text: string) =>
          text.replace(
            '<tableColumn id="2" name="Y" totalsRowFunction="sum"/>',
            '<tableColumn id="2" name="Y"><totalsRowFormula>SUM(Sales[Q1])<!--c--></totalsRowFormula></tableColumn>',
          ),
        'Renamed',
        /holds elements xcelljs does not model/,
      ],
      [
        // A table the file spells two ways: the name formulas use is the
        // one a new name must not clash with.
        (text: string) =>
          text.replace(
            'name="Other" displayName="Other"',
            'name="Internal" displayName="Visible"',
          ),
        'Visible',
        /another table or defined name is called that/,
      ],
    ] as const) {
      const wb = await spelled('xl/tables/table2.xml', edit);
      const ws = wb.getWorksheet('S')!;
      const before = await bytes(wb);
      const table = ws.getTable('Sales')!;
      table.addRow([9, 9]);
      table.getColumn(1).name = 'Mid';
      table.name = to;
      expect(() => table.commit()).toThrow(said);
      // The rows the same commit carried are not on the sheet either.
      expect(await bytes(wb)).toBe(before);
    }
  });

  it('asks the core about every name before the first one goes in', async () => {
    for (const [part, edit, run] of [
      [
        // The table's own totals formula, which only a column rename
        // rewrites: the table's name is nowhere in it.
        'xl/tables/table1.xml',
        (text: string) =>
          text.replace(
            '<tableColumn id="2" name="Q2" totalsRowFunction="sum"/>',
            '<tableColumn id="2" name="Q2"><totalsRowFormula>SUBTOTAL(109,[Q2])<!--c--></totalsRowFormula></tableColumn>',
          ),
        (table: Table) => {
          table.name = 'Renamed';
          table.getColumn(1).name = 'Mid';
        },
      ],
      [
        // Another table's formula, which names one column of this one:
        // renaming the other column would go through on its own.
        'xl/tables/table2.xml',
        (text: string) =>
          text.replace(
            '<tableColumn id="2" name="Y" totalsRowFunction="sum"/>',
            '<tableColumn id="2" name="Y"><totalsRowFormula>SUM(Sales[Q2])<!--c--></totalsRowFormula></tableColumn>',
          ),
        (table: Table) => {
          table.getColumn(0).name = 'First';
          table.getColumn(1).name = 'Mid';
        },
      ],
      [
        // The second half of a trade: the first half would stand.
        'xl/tables/table2.xml',
        (text: string) =>
          text.replace(
            '<tableColumn id="2" name="Y" totalsRowFunction="sum"/>',
            '<tableColumn id="2" name="Y"><totalsRowFormula>SUM(Sales[Q2])<!--c--></totalsRowFormula></tableColumn>',
          ),
        (table: Table) => {
          table.getColumn(0).name = 'Q2';
          table.getColumn(1).name = 'Q1';
        },
      ],
    ] as const) {
      const wb = await spelled(part, edit);
      const ws = wb.getWorksheet('S')!;
      const before = await bytes(wb);
      const table = ws.getTable('Sales')!;
      run(table);
      expect(() => table.commit()).toThrow(
        /holds elements xcelljs does not model/,
      );
      // Not one of the names went in, and no spare name was left behind.
      expect(await bytes(wb)).toBe(before);
      expect(ws.getTable('Sales')!.model.columns.map((c) => c.name)).toEqual([
        'Q1',
        'Q2',
      ]);
    }
  });

  it('says a column was read from a table that has moved on', () => {
    const wb = threeWide();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1);
    // The core is gone through behind compat's back, so the columns the
    // object was read from are not the table's any more.
    wb.xcelljs.sheet('S')!.renameTableColumn('T', 'Q2', 'Middle');
    expect(() => {
      column.name = 'Mid';
    }).toThrow(
      /column 1 of table "T" was read from a table this sheet no longer holds/,
    );
  });

  it('reads a table afresh when nothing is waiting for it', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // Reading a column says nothing about the table a change will be
    // read against: the sheet may still be moved under it.
    expect(table.getColumn(0).name).toBe('Q1');
    ws.spliceRows(1, 0, []);
    table.name = 'Sales';
    table.commit();
    expect(ws.getTable('Sales')!.model.tableRef).toBe('B3:D5');
  });

  it('says a page break across the rows stands in the way', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'Sales',
      ref: 'B2',
      headerRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    ws.getCell('A8').value = { formula: 'SUM(Sales[Q2])' };
    // A break reaching only part of the sheet is one the core will not
    // move a column past, wherever the column stands.
    wb.xcelljs.sheet('S')!.rowPageBreaks = [
      { after: 5, from: 0, to: 4, manual: true },
    ];
    const before = Buffer.from((await wb.xlsx.writeBuffer()) as never).toString(
      'hex',
    );
    const table = ws.getTable('Sales')!;
    table.name = 'Revenue';
    table.getColumn(1).name = 'Mid';
    table.addColumn({ name: 'Extra' }, [7, 8]);
    expect(() => table.commit()).toThrow(
      /a page break across the rows reaches only part of the sheet/,
    );
    // The names of the same commit did not go in either.
    expect(
      Buffer.from((await wb.xlsx.writeBuffer()) as never).toString('hex'),
    ).toBe(before);
    expect(ws.getTable('Sales')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Q2',
    ]);
    expect(ws.getCell('A8').formula).toBe('SUM(Sales[Q2])');
  });

  it('moves a row beside a column going in and keeps the names right', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'Sales',
      ref: 'B2',
      headerRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    ws.getCell('B3').value = { formula: 'SUM(Sales[Q2])' };
    const table = ws.getTable('Sales')!;
    table.addRow([9, 9], 0);
    table.getColumn(1).name = 'Mid';
    table.addColumn({ name: 'Extra' }, [7, 7, 7]);
    table.commit();
    // The names go in after every cell, so the row that moved down is
    // rewritten where it ends up.
    expect(ws.getCell('B4').formula).toBe('SUM(Sales[Mid])');
    expect(ws.getTable('Sales')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Mid',
      'Extra',
    ]);
    expect(ws.getRow(4).values.slice(3)).toEqual([2, 7]);
  });

  it('carries a row that only moved as the commit leaves it', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'Sales',
      ref: 'B2',
      headerRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    ws.getCell('B3').value = { formula: 'SUM(Sales[Q2])' };
    const table = ws.getTable('Sales')!;
    table.addRow([9, 9], 0);
    table.getColumn(1).name = 'Mid';
    table.commit();
    // The row was read before the rename and written after it, so it is
    // read off the sheet again on the way: the formula follows the name
    // rather than being put back as it was.
    expect(ws.getCell('B4').formula).toBe('SUM(Sales[Mid])');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('B4').formula).toBe(
      'SUM(Sales[Mid])',
    );
  });

  it('keeps a column object on its own column', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1);
    table.addColumn({ name: 'Added' }, [7, 8], 1);
    column.name = 'Renamed';
    // ExcelJS hands back its own column and behaves the same (4.4.0
    // measured, 2026-12-14): the name goes to the column asked for, not
    // to whatever stands at that place now.
    expect(column.index).toBe(1);
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Added',
      'Renamed',
      'Q3',
    ]);
    // And it still names its column once the commit has run.
    column.name = 'Later';
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Added',
      'Later',
      'Q3',
    ]);
    expect(column.name).toBe('Later');
  });

  it('says what became of a column a waiting change takes out', () => {
    const table = threeWide().getWorksheet('S')!.getTable('T')!;
    const column = table.getColumn(1);
    table.removeColumns(1, 1);
    // ExcelJS drops the new name without a word (4.4.0 measured,
    // 2026-12-14), which leaves the caller none the wiser.
    expect(() => {
      column.name = 'Gone';
    }).toThrow(/column 1 of table "T" is waiting to be taken out of it/);
    expect(() => column.filterButton).toThrow(/waiting to be taken out of it/);
  });

  it('says what a column going in has not got yet', () => {
    const table = threeWide().getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'Added' }, [7, 8], 1);
    const column = table.getColumn(1);
    expect(column.name).toBe('Added');
    expect(() => column.filterButton).toThrow(
      /column 1 of table "T" is not on the sheet until commit\(\) has run/,
    );
  });

  it('reads no row to rename a table or a column', () => {
    const ws = threeWide().getWorksheet('S')!;
    const read = vi.spyOn(ws, 'tableDataRows');
    const table = ws.getTable('T')!;
    table.name = 'Sales';
    table.getColumn(1).name = 'Mid';
    table.commit();
    // A name writes no cell, so a table of ten thousand rows costs no
    // more than one of two.
    expect(read).not.toHaveBeenCalled();
    expect(ws.getTable('Sales')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Mid',
      'Q3',
    ]);
  });

  it('lets a column going in take the name another gives up', () => {
    for (const [index, after] of [
      [undefined, ['Q1', 'New', 'Q3', 'Q2']],
      [1, ['Q1', 'Q2', 'New', 'Q3']],
    ] as const) {
      const ws = threeWide().getWorksheet('S')!;
      const table = ws.getTable('T')!;
      table.getColumn(1).name = 'New';
      // The renames go in first, read against the table they were read
      // from, so "Q2" is free by the time the new column takes it.
      table.addColumn({ name: 'Q2' }, [7, 8], index);
      table.commit();
      expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual(after);
    }
  });

  it('renames a column this same commit puts in', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addColumn({ name: 'Mid' }, [9, 8], 1);
    table.getColumn(1).name = 'Middle';
    expect(table.getColumn(1).name).toBe('Middle');
    table.commit();
    // The column simply goes in under the name it was last given.
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Middle',
      'Q2',
      'Q3',
    ]);
    expect(ws.getCell('C2').value).toBe('Middle');
  });

  it('forgets a name put back the way the table has it', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(1).name = 'Mid';
    table.getColumn(1).name = 'Q2';
    // Nothing is waiting but the removal, so it goes in on its own.
    table.removeColumns(0, 1);
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q2',
      'Q3',
    ]);
  });

  it('lets two columns trade names', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(0).name = 'Q2';
    table.getColumn(1).name = 'Q1';
    table.commit();
    // Excel has no step where a table names a column twice, so one of
    // the two is given a name no column has on the way round.
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q2',
      'Q1',
      'Q3',
    ]);
    expect(ws.getRow(2).values).toEqual([
      undefined,
      undefined,
      'Q2',
      'Q1',
      'Q3',
    ]);
  });

  it('renames a column through another it was asked for first', () => {
    const ws = threeWide().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // A chain of names, each step of it free: ExcelJS reads the names
    // it is left with too (4.4.0 measured, 2026-12-14).
    table.getColumn(0).name = 'Temporary';
    table.getColumn(2).name = 'Final';
    table.getColumn(0).name = 'Q3';
    table.commit();
    expect(ws.getTable('T')!.model.columns.map((c) => c.name)).toEqual([
      'Q3',
      'Q2',
      'Final',
    ]);
  });

  it('says what a change would need instead of changing a copy', () => {
    const table = made().getWorksheet('S')!.getTable('T')!;
    // ExcelJS writes each of these to the sheet on `commit()`. Here the
    // type says no as well, so `tsc` and the run both stop it.
    const loose = table as unknown as Record<string, unknown>;
    for (const name of ['displayName', 'ref'])
      expect(() => {
        loose[name] = false;
      }).toThrow(
        /`commit\(\)` carries rows, columns added or taken away, names, what a column puts in the totals row, whether there is one, whether there is a header row, which columns draw a filter button and how the table is drawn/,
      );
    // These four throw on any table ExcelJS read from a file, so there
    // is nothing of theirs to carry; `getFormula` is answered.
    for (const name of ['cacheState', 'store', 'load', 'validate'])
      expect(() => loose[name]).toThrow(
        new RegExp(`does not support \`${name}\``),
      );
    expect(typeof table.getFormula).toBe('function');
  });
});

describe('a totals row that goes as a column does', () => {
  it('says to commit the one before the other, and that works', () => {
    const ws = new Workbook().addWorksheet('S');
    const table = ws.addTable({
      name: 'T',
      ref: 'A1',
      totalsRow: true,
      columns: [{ name: 'a' }, { name: 'b', totalsRowFunction: 'sum' }],
      rows: [[1, 2]],
    });
    table.totalsRow = false;
    table.removeColumns(0, 1);
    // Not that the sum would come to stand first: no row is left for it.
    expect(() => table.commit()).toThrow(
      /cannot hide the totals row of table "T" while .* commit it on its own, then the rest/u,
    );
    expect(ws.getCell('B3').value).toMatchObject({
      formula: 'SUBTOTAL(109,T[b])',
    });

    const again = new Workbook().addWorksheet('S');
    const other = again.addTable({
      name: 'T',
      ref: 'A1',
      totalsRow: true,
      columns: [{ name: 'a' }, { name: 'b', totalsRowFunction: 'sum' }],
      rows: [[1, 2]],
    });
    other.totalsRow = false;
    other.commit();
    other.removeColumns(0, 1);
    other.commit();
    expect(other.model.tableRef).toBe('A1:A2');
    expect(again.getCell('A1').value).toBe('b');
  });
});

describe('what the types of ExcelJS declare on a table', () => {
  it('reads as `undefined`, and turns an assignment down', () => {
    const ws = new Workbook().addWorksheet('S');
    const table = ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }],
      rows: [[1]],
    });
    for (const [name, instead] of [
      ['rows', /cannot change `rows` on a table.*`addRow`/u],
      ['columns', /cannot change `columns` on a table.*`addColumn`/u],
      ['style', /cannot change `style` on a table.*`theme`/u],
    ] as const) {
      expect(Reflect.get(table, name)).toBeUndefined();
      expect(() => Reflect.set(table, name, [])).toThrow(instead);
    }
    // And what changes them goes on working.
    table.theme = 'TableStyleLight1';
    table.addRow([2]);
    table.commit();
    expect(table.model.style.theme).toBe('TableStyleLight1');
    expect(ws.getCell('A3').value).toBe(2);
  });
});

describe("a table column's totals row", () => {
  /** A table with a totals row, labelled as ExcelJS labels its first column. */
  const totalled = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }, { name: 'Q3' }],
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
    });
    return wb;
  };
  /** The totals row of a three-wide table at B2. */
  const totalsOf = (ws: Worksheet) =>
    [2, 3, 4].map((col) => (ws.getCell(5, col).value as unknown) ?? null);

  it('writes a label, a function and a custom formula', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(0).totalsRowLabel = 'Sum of all';
    table.getColumn(1).totalsRowFunction = 'sum';
    const third = table.getColumn(2);
    third.totalsRowFunction = 'custom';
    third.totalsRowFormula = 'ROW()';
    // Nothing is on the sheet until the commit, and the column says what
    // it will say then.
    expect(totalsOf(ws)[0]).toBe('Total');
    expect(third.totalsRowFunction).toBe('custom');
    expect(third.totalsRowFormula).toBe('ROW()');
    table.commit();
    expect(totalsOf(ws)).toEqual([
      'Sum of all',
      { formula: 'SUBTOTAL(109,T[Q2])', result: undefined },
      { formula: 'ROW()', result: undefined },
    ]);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!.getTable('T')!;
    expect(read.getColumn(0).totalsRowLabel).toBe('Sum of all');
    expect(read.getColumn(1).totalsRowFunction).toBe('sum');
    expect(read.getColumn(2).totalsRowFormula).toBe('ROW()');
    // A column that already totals something starts from what it has.
    read.getColumn(1).totalsRowLabel = 'Mid';
    read.getColumn(2).totalsRowFunction = 'custom';
    expect(read.getColumn(2).totalsRowFormula).toBe('ROW()');
    read.commit();
    expect(back.getWorksheet('S')!.getCell('C5').value as unknown).toBe('Mid');
  });

  it('leaves a column totalling nothing and empties its cell', () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const first = table.getColumn(0);
    // Either way of saying it: `'none'`, as ExcelJS says it, or nothing.
    first.totalsRowFunction = 'none';
    first.totalsRowLabel = undefined;
    expect(first.totalsRowLabel).toBeUndefined();
    expect(first.totalsRowFunction).toBeUndefined();
    table.commit();
    expect(totalsOf(ws)[0]).toBeNull();
    expect(ws.getTable('T')!.getColumn(0).totalsRowLabel).toBeUndefined();
  });

  it('keeps a formula a function set after it belongs to', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1);
    // Either way round: the formula and the function are one total.
    column.totalsRowFormula = 'ROW()';
    column.totalsRowFunction = 'custom';
    expect(column.totalsRowFormula).toBe('ROW()');
    table.commit();
    expect(totalsOf(ws)[1]).toEqual({ formula: 'ROW()', result: undefined });
  });

  it('drops a custom total when its formula goes', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1);
    column.totalsRowFormula = 'ROW()';
    column.totalsRowFormula = undefined;
    expect(column.totalsRowFunction).toBeUndefined();
    // A function with nothing custom about it is left where it is.
    const other = table.getColumn(2);
    other.totalsRowFunction = 'sum';
    other.totalsRowFormula = undefined;
    expect(other.totalsRowFunction).toBe('sum');
    table.commit();
    expect(totalsOf(ws)).toEqual([
      'Total',
      null,
      { formula: 'SUBTOTAL(109,T[Q3])', result: undefined },
    ]);
  });

  it('writes a label over a function, as the cell holds one', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1);
    column.totalsRowFunction = 'sum';
    column.totalsRowLabel = 'Mid';
    expect(column.totalsRowFunction).toBeUndefined();
    table.commit();
    expect(totalsOf(ws)[1]).toBe('Mid');
  });

  it('carries a totals formula through a rename of the same commit', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(1).totalsRowFunction = 'sum';
    table.getColumn(1).name = 'Mid';
    table.name = 'Sales';
    table.commit();
    expect(totalsOf(ws)[1]).toEqual({
      formula: 'SUBTOTAL(109,Sales[Mid])',
      result: undefined,
    });
  });

  it('keeps what a column totals for a row not shown yet', async () => {
    // Both ways round, and all in one commit, as in ExcelJS.
    for (const apart of [true, false]) {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      ws.addTable(
        plain({
          columns: [
            { name: 'a', totalsRowLabel: 'All' },
            { name: 'b', totalsRowFunction: 'max' },
          ],
        }),
      );
      const table = ws.getTable('T')!;
      expect(ws.getCell('B4').value).toBeNull();
      table.getColumn(1).totalsRowFunction = 'sum';
      if (apart) table.commit();
      table.totalsRow = true;
      table.commit();
      expect(ws.getCell('A4').value).toBe('All');
      expect(ws.getCell('B4').formula).toBe('SUBTOTAL(109,T[b])');
      table.getColumn(1).totalsRowFunction = 'min';
      table.totalsRow = false;
      table.commit();
      expect(ws.getCell('B4').value).toBeNull();
      expect(table.getColumn(1).totalsRowFunction).toBe('min');
    }
  });

  it('turns down a label and a formula a commit cannot hold together', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1) as unknown as Record<string, unknown>;
    // Only this way round: the setters themselves keep one of the two.
    column['totals'] = undefined;
    table.getColumn(1).totalsRowFunction = 'custom';
    expect(() => table.commit()).toThrow(/needs a totalsFormula/);
  });

  it('turns down a total beside a column going in or out', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(1).totalsRowFunction = 'sum';
    table.addColumn({ name: 'Extra' }, [7, 7]);
    expect(() => table.commit()).toThrow(
      /while a column goes in or out: a total is said of the column at a place/,
    );
  });

  it('says a column a waiting change takes out totals nothing', () => {
    const ws = totalled().getWorksheet('S')!;
    const table = ws.getTable('T')!;
    const column = table.getColumn(1);
    table.removeColumns(1, 1);
    expect(() => {
      column.totalsRowFunction = 'sum';
    }).toThrow(/is waiting to be taken out of it/);
  });

  it('says a column was read from a table that has moved on', () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const column = ws.getTable('T')!.getColumn(1);
    wb.xcelljs.sheet('S')!.renameTableColumn('T', 'Q2', 'Middle');
    expect(() => {
      column.totalsRowFunction = 'sum';
    }).toThrow(
      /column 1 of table "T" was read from a table this sheet no longer holds/,
    );
  });

  it('writes a total on a table the file spells two ways', async () => {
    const given = repack(
      new Uint8Array(
        (await totalled().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                'name="T" displayName="T"',
                'name="Internal" displayName="T"',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const ws = read.getWorksheet('S')!;
    // compat looks the table up by the file's `name` and the core knows
    // it by the one the formulas use: a total goes in under the second.
    const table = ws.getTable('Internal')!;
    table.getColumn(1).totalsRowFunction = 'sum';
    table.commit();
    expect(ws.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(109,T[Q2])',
      result: undefined,
    });
  });

  /** The table part of a workbook, as the file would hold it. */
  const tablePart = async (wb: Workbook): Promise<string> =>
    new TextDecoder().decode(
      unpack(
        new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      ).find((entry) => entry.name === 'xl/tables/table1.xml')!.bytes,
    );

  it('writes a total into a column the file spelled with a prefix', async () => {
    // The same namespace, spelled another way: a file is free to, and
    // the column must be closed by the name it was opened with.
    const given = repack(
      new Uint8Array(
        (await totalled().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<tableColumn /gu, '<alt:tableColumn ')
              .replace(
                '<table xmlns=',
                '<table xmlns:alt="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns=',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const table = read.getWorksheet('S')!.getTable('T')!;
    table.getColumn(0).totalsRowLabel = 'All';
    const second = table.getColumn(1);
    second.totalsRowFunction = 'custom';
    second.totalsRowFormula = 'ROW()';
    table.commit();
    const part = await tablePart(read);
    expect(part).toContain(
      '<alt:totalsRowFormula>ROW()</alt:totalsRowFormula></alt:tableColumn>',
    );
    // The part is still a part: the table is found in the file again.
    const back = new Workbook();
    await back.xlsx.load(await read.xlsx.writeBuffer());
    const again = back.getWorksheet('S')!.getTable('T')!;
    expect(again.getColumn(0).totalsRowLabel).toBe('All');
    expect(back.getWorksheet('S')!.getCell('C5').value).toEqual({
      formula: 'ROW()',
      result: undefined,
    });
  });

  it('refuses a function name every object inherits, before anything is written', async () => {
    const wb = totalled();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    const before = await tablePart(wb);
    for (const named of ['toString', 'constructor', 'valueOf']) {
      const loose = table.getColumn(2) as unknown as {
        totalsRowFunction: string;
      };
      loose.totalsRowFunction = named;
      // A label on another column of the same commit: a refusal that
      // came after the first write would leave that one standing.
      table.getColumn(0).totalsRowLabel = 'All';
      expect(() => table.commit()).toThrow(/unknown totals function/u);
      expect(await tablePart(wb)).toBe(before);
      loose.totalsRowFunction = 'none';
      table.getColumn(0).totalsRowLabel = 'Total';
    }
  });

  it('refuses a custom formula of nothing, before anything is written', async () => {
    for (const blank of ['', '=', '   ', ' = ']) {
      const wb = totalled();
      const table = wb.getWorksheet('S')!.getTable('T')!;
      const before = await tablePart(wb);
      table.getColumn(2).totalsRowFormula = blank;
      table.getColumn(0).totalsRowLabel = 'All';
      expect(() => table.commit()).toThrow(/a totalsFormula of nothing/u);
      expect(await tablePart(wb)).toBe(before);
    }
  });

  it('leaves a cell alone when a setter asks for what the table already says', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    ws.getTable('T')!.getColumn(1).totalsRowFunction = 'sum';
    ws.getTable('T')!.commit();
    // A result Excel filled in, which nothing here asked to change.
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<f>SUBTOTAL(109,T[Q2])</f>',
                '<f>SUBTOTAL(109,T[Q2])</f><v>9</v>',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const sheet = read.getWorksheet('S')!;
    expect(sheet.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(109,T[Q2])',
      result: 9,
    });
    const table = sheet.getTable('T')!;
    // Only a custom total hangs on its formula, so this says nothing
    // about a `sum` column — and saying nothing writes nothing.
    table.getColumn(1).totalsRowFormula = undefined;
    // The label and the function of a column are each their own: taking
    // one off leaves the other where it stands.
    table.getColumn(1).totalsRowLabel = undefined;
    table.getColumn(0).totalsRowFunction = 'none';
    table.commit();
    expect(sheet.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(109,T[Q2])',
      result: 9,
    });
    expect(sheet.getCell('B5').value).toBe('Total');
  });

  it('lets a column go in beside a total that asks for nothing', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'Plain',
      ref: 'B2',
      headerRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2' }],
      rows: [[1, 2]],
    });
    const table = ws.getTable('Plain')!;
    // A table with no totals row: a setter that changes nothing must
    // not make this look like a commit that totals something.
    table.getColumn(1).totalsRowFunction = 'none';
    table.addColumn({ name: 'Q3' }, [3]);
    table.commit();
    expect(ws.getTable('Plain')!.model.columns.map((c) => c.name)).toEqual([
      'Q1',
      'Q2',
      'Q3',
    ]);
  });

  it('keeps a custom formula the file left to the cell alone', async () => {
    const wb = totalled();
    const first = wb.getWorksheet('S')!.getTable('T')!;
    first.getColumn(2).totalsRowFunction = 'custom';
    first.getColumn(2).totalsRowFormula = 'ROW()';
    first.commit();
    // As ExcelJS 4.4.0 writes one (measured 2026-12-14): the column says
    // `custom` and only the cell holds the formula.
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                /><totalsRowFormula>.*?<\/totalsRowFormula><\/tableColumn>/gu,
                '/>',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const ws = read.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // ExcelJS reads its own file back the same way: the column says
    // `custom` and nothing else (4.4.0 measured, 2026-12-14).
    expect(table.getColumn(2).totalsRowFunction).toBe('custom');
    expect(table.getColumn(2).totalsRowFormula).toBeUndefined();
    // Asking for `custom` again is asking for the total the cell shows.
    table.getColumn(2).totalsRowFunction = 'custom';
    table.getColumn(0).totalsRowLabel = 'All';
    table.commit();
    expect(ws.getCell('D5').value).toEqual({
      formula: 'ROW()',
      result: undefined,
    });
    expect(ws.getCell('B5').value).toBe('All');
  });

  it('changes nothing when the file says `custom` and nothing says what', async () => {
    const wb = totalled();
    const first = wb.getWorksheet('S')!.getTable('T')!;
    first.getColumn(2).totalsRowFunction = 'custom';
    first.getColumn(2).totalsRowFormula = 'ROW()';
    first.commit();
    // ExcelJS writes this for a custom total with no formula to write
    // (`totalsRowFormula: ''`, 4.4.0 measured 2026-12-14): the column
    // says `custom` and neither it nor the cell says what.
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                /><totalsRowFormula>.*?<\/totalsRowFormula><\/tableColumn>/gu,
                '/>',
              ),
          ),
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace('<c r="D5"><f>ROW()</f></c>', ''),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const table = read.getWorksheet('S')!.getTable('T')!;
    const before = await tablePart(read);
    // There is no formula to keep, so this asks for what the column
    // already says — which is no change, not a total with nothing in it.
    table.getColumn(2).totalsRowFunction = 'custom';
    table.commit();
    expect(await tablePart(read)).toBe(before);
    expect(read.getWorksheet('S')!.getCell('D5').value).toBeNull();
  });

  it('says the table has no such column', () => {
    const table = totalled().getWorksheet('S')!.getTable('T')!;
    const loose = table as unknown as {
      setTotals: (
        own: undefined,
        index: number,
        change: () => undefined,
      ) => void;
    };
    expect(() => loose.setTotals(undefined, 9, () => undefined)).toThrow(
      /index must be a whole number from 0 to 2, not 9/,
    );
  });
});

/** Everything the workbook writes, to compare one write with another. */
async function wholeOf(wb: Workbook): Promise<string> {
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
  return [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('');
}

/** A sheet with a table, a link beside it and a cell further out. */
function sheetWithTable(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.addTable({
    name: 'Sales',
    ref: 'A1',
    totalsRow: true,
    columns: [{ name: 'a' }, { name: 'b', totalsRowFunction: 'sum' }],
    rows: [
      [1, 2],
      [3, 4],
    ],
  });
  // Two links, so that one put back in the wrong place would show: the
  // order of `<hyperlinks>` and of the sheet's relationships is the
  // file's own.
  ws.getCell('D1').value = { text: 'go', hyperlink: 'https://example.com/d' };
  ws.getCell('F1').value = { text: 'two', hyperlink: 'https://example.com/f' };
  ws.getCell('D2').value = 'plain';
  ws.mergeCells('F3:G3');
  ws.getCell('F3').value = 'merged';
  ws.autoFilter = 'A6:B7';
  ws.getCell('A6').value = 'head';
  ws.getCell('A7').value = 'body';
  return wb;
}

describe('a table the sheet turns down', () => {
  // Every reason the core can refuse a table for, each with a cell of the
  // new table's own over something the sheet already holds.
  const refusals: [string, Record<string, unknown>, RegExp][] = [
    [
      'it lands on another table’s totals row',
      { name: 'N', ref: 'A4', columns: [{ name: 'x' }], rows: [[9]] },
      /overlaps table "Sales"/,
    ],
    [
      'it lands on another table’s header row',
      { name: 'N', ref: 'A1', columns: [{ name: 'x' }], rows: [[9]] },
      /overlaps table "Sales"/,
    ],
    [
      'its name is taken',
      { name: 'Sales', ref: 'D1', columns: [{ name: 'x' }], rows: [[9]] },
      /the name "Sales" is taken/,
    ],
    [
      'its name is no name',
      { name: 'has space', ref: 'D1', columns: [{ name: 'x' }], rows: [[9]] },
      /must start with a letter/,
    ],
    [
      'two of its columns are called the same',
      {
        name: 'N',
        ref: 'D1',
        columns: [{ name: 'x' }, { name: 'x' }],
        rows: [[9, 9]],
      },
      /is used twice/,
    ],
    [
      'it lands on a merged range',
      { name: 'N', ref: 'F3', columns: [{ name: 'x' }], rows: [[9]] },
      /overlaps the merged range F3:G3/,
    ],
    [
      'it lands on the sheet’s autofilter',
      { name: 'N', ref: 'A6', columns: [{ name: 'x' }], rows: [[9]] },
      /overlaps the sheet's autofilter/,
    ],
    [
      'a column has both a label and a function',
      {
        name: 'N',
        ref: 'D1',
        totalsRow: true,
        columns: [{ name: 'x', totalsRowLabel: 'L', totalsRowFunction: 'sum' }],
        rows: [[9]],
      },
      /both a totals label and a totals function/,
    ],
  ];

  it.each(refusals)(
    'leaves the file as it was when %s',
    async (_, model, message) => {
      // Not only the cells: the whole package, because the damage a refused
      // table did was in the other parts — a cleared totals cell took the
      // column's total out of the table part, and a link written again came
      // back under a new relationship id with its markup gone.
      const wb = sheetWithTable();
      const before = await wholeOf(wb);
      expect(() => wb.getWorksheet('S')!.addTable(model as never)).toThrow(
        message,
      );
      expect(await wholeOf(wb)).toBe(before);
    },
  );

  it('keeps the totals of the table it would have covered', async () => {
    const wb = sheetWithTable();
    const ws = wb.getWorksheet('S')!;
    expect(() =>
      ws.addTable({
        name: 'Other',
        ref: 'A4',
        columns: [{ name: 'x' }],
        rows: [[9]],
      }),
    ).toThrow(/overlaps table "Sales" \(A1:B4\)/);
    // The cells come back on their own; the table part is what a cleared
    // totals cell changes, and nothing puts that back.
    expect(ws.getCell('A4').value).toBe('Total');
    const xml = (await partOf(wb, 'xl/tables/table1.xml'))!;
    expect(xml).toContain('totalsRowLabel="Total"');
    expect(xml).toContain('totalsRowFunction="sum"');
  });

  it('gives a cell its link back as the file spelled it', async () => {
    const wb = sheetWithTable();
    const ws = wb.getWorksheet('S')!;
    const link = /<hyperlinks>.*<\/hyperlinks>/;
    const before = link.exec(
      (await partOf(wb, 'xl/worksheets/sheet1.xml'))!,
    )![0];
    expect(() =>
      ws.addTable({
        name: 'Sales',
        ref: 'D1',
        columns: [{ name: 'x' }],
        rows: [[9]],
      }),
    ).toThrow(/the name "Sales" is taken/);
    // A link written again from its url alone would be a new link: new
    // markup under a relationship id never handed out before.
    expect(link.exec((await partOf(wb, 'xl/worksheets/sheet1.xml'))!)![0]).toBe(
      before,
    );
    expect(ws.getCell('D1').value).toEqual({
      text: 'go',
      hyperlink: 'https://example.com/d',
    });
  });
});

describe('removing a table that is not there', () => {
  it('says so, as the core does', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addTable(plain());
    // ExcelJS deletes from a map, so a name it has not got costs nothing
    // (4.4.0); the core does nothing either, and there is no name to map
    // a name it cannot find to.
    expect(() => ws.removeTable('Nope')).not.toThrow();
    expect(ws.getTables()).toHaveLength(1);
    expect(ws.getTable('T')).toBeDefined();
  });
});

describe('the rows a table makes', () => {
  it('counts the table’s last row even when it holds nothing', () => {
    // ExcelJS reaches every cell of the table as it stores it, so the
    // sheet has those rows: `rowCount` was 2 for a header row and one
    // empty data row, and `addRow` wrote below the table (4.4.0,
    // 2026-11-27). A row holding no value is in no index of cells, so it
    // is said on its own.
    const ws = new Workbook().addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[]],
    });
    expect(ws.rowCount).toBe(2);
    ws.addRow(['new']);
    expect(ws.getCell('A2').value).toBeNull();
    expect(ws.getCell('A3').value).toBe('new');
  });

  it('counts a table that starts further down', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'C3',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[]],
    });
    // ExcelJS: rowCount 4, columnCount 4 (4.4.0, 2026-11-27).
    expect(ws.rowCount).toBe(4);
    expect(ws.columnCount).toBe(4);
  });

  it('leaves a reloaded sheet counting its cells, as ExcelJS does', async () => {
    // The table's rows are not the sheet's once the file is written: the
    // row holding nothing is in no file either. ExcelJS read its own file
    // back as `rowCount` 1 and wrote `addRow` into the table (4.4.0,
    // 2026-11-27), and so does compat.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[]],
    });
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const sheet = back.getWorksheet('S')!;
    expect(sheet.rowCount).toBe(1);
    sheet.addRow(['new']);
    expect(sheet.getCell('A2').value).toBe('new');
  });
});

describe('changing a table', () => {
  const sheet = (over: Record<string, unknown> = {}) => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
      ...over,
    });
    return { wb, ws, table: ws.getTable('T')! };
  };

  it('hands back the same table each time, so a change survives the lookup', () => {
    const { ws, table } = sheet();
    expect(ws.getTable('t')).toBe(table);
    expect(ws.getTables()[0]).toBe(table);
    ws.getTable('T')!.addRow([5, 6]);
    // ExcelJS holds one `Table` per sheet and hands back that one
    // (4.4.0, 2026-12-03); the README's snippets look it up again
    // between the change and the commit.
    expect(table.height).toBe(3);
    ws.getTable('T')!.commit();
    expect(ws.getCell('A4').value).toBe(5);
    expect(table.tableRef).toBe('A1:B4');
  });

  it('appends a row, and writes nothing before the commit', () => {
    const { ws, table } = sheet();
    ws.getCell('A4').value = 'below';
    table.addRow([5, 6]);
    expect(ws.getCell('A4').value).toBe('below');
    expect(table.tableRef).toBe('A1:B3');
    table.commit();
    // ExcelJS writes over whatever is under the table too (4.4.0,
    // 2026-12-03).
    expect(ws.getCell('A4').value).toBe(5);
    expect(ws.getCell('B4').value).toBe(6);
    expect(table.tableRef).toBe('A1:B4');
    // Committing again does nothing: there is nothing left pending.
    ws.getCell('A4').value = 'mine';
    table.commit();
    expect(ws.getCell('A4').value).toBe('mine');
  });

  it('inserts a row where it is asked to, counting from 0', () => {
    const { ws, table } = sheet();
    table.addRow([9, 9], 1);
    table.commit();
    expect([
      ws.getCell('A2').value,
      ws.getCell('A3').value,
      ws.getCell('A4').value,
    ]).toEqual([1, 9, 3]);
  });

  it('takes rows out and empties the cells they leave', () => {
    const { ws, table } = sheet({
      rows: [
        [1, 2],
        [3, 4],
        [5, 6],
      ],
    });
    table.removeRows(0, 2);
    table.commit();
    expect(ws.getCell('A2').value).toBe(5);
    expect(ws.getCell('A3').value).toBe(null);
    expect(ws.getCell('A4').value).toBe(null);
    expect(table.tableRef).toBe('A1:B2');
  });

  it('takes one row out where no count is given', () => {
    const { ws, table } = sheet();
    table.removeRows(0);
    table.commit();
    expect(ws.getCell('A2').value).toBe(3);
    expect(table.tableRef).toBe('A1:B2');
  });

  it('refuses a height change a formula reading the moved cells would follow', async () => {
    const { wb, ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    const other = wb.addWorksheet('Other');
    other.getCell('A1').value = { formula: 'S!A5' };
    table.addRow([5, 6]);
    // Growing it moves the totals row, and the core carries what reads
    // the cells it passes along, as Excel's Resize does. ExcelJS leaves
    // such a formula where it is, so compat says so rather than quietly
    // doing one of the two.
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(Other!A1: S!A5\)/u,
    );
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('A4').value).toBe('Tot');
    expect(other.getCell('A1').value).toEqual({ formula: 'S!A5' });
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    const got = read.getWorksheet('S')!;
    expect(got.getTable('T')!.tableRef).toBe('A1:B4');
    expect(got.getCell('A4').value).toBe('Tot');
  });

  it('gives a table with a totals row a row, moving the row down', async () => {
    const { wb, ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    ws.getCell('A6').value = 'below';
    table.addRow([5, 6]);
    table.commit();
    expect(table.tableRef).toBe('A1:B5');
    expect(ws.getCell('A4').value).toBe(5);
    // The totals row moved with the table's last row, carrying what it
    // held; what stood below the table did not move, as in ExcelJS
    // (4.4.0, measured 2026-12-15).
    expect(ws.getCell('A5').value).toBe('Tot');
    expect(ws.getCell('B5').value).toEqual({
      formula: 'SUBTOTAL(109,T[b])',
      result: undefined,
    });
    expect(ws.getCell('A6').value).toBe('below');
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    const got = read.getWorksheet('S')!;
    expect(got.getTable('T')!.tableRef).toBe('A1:B5');
    expect(got.getCell('A5').value).toBe('Tot');
  });

  it('takes a row away from a table with a totals row', async () => {
    const { wb, ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    table.addRow([5, 6]);
    table.commit();
    table.removeRows(0, 1);
    table.commit();
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('A4').value).toBe('Tot');
    // What the shrunken table left behind goes empty, as in ExcelJS.
    expect(ws.getCell('A5').value).toBeNull();
    expect(ws.getCell('B5').value).toBeNull();
    expect(await wb.xlsx.writeBuffer()).toBeTruthy();
  });

  it('puts the table back when the resize its totals row needs is refused', () => {
    const { ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    // A merge is not a cell, so the stand-in workbook does not carry
    // one: the core turns the resize down on the real sheet, after the
    // commit has begun, and the table is left exactly as it was.
    ws.mergeCells('A5:B5');
    table.addRow([5, 6]);
    expect(() => table.commit()).toThrow(/overlaps the merged range A5:B5/u);
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('A4').value).toBe('Tot');
    expect(ws.getCell('A3').value).toBe(3);
  });

  it('refuses a height change a kept row or a name would follow', () => {
    for (const set of [
      (ws: ReturnType<Workbook['addWorksheet']>, wb: Workbook) => {
        void wb;
        // A row the commit leaves alone is not written over, so a
        // formula in it is one the move would rewrite.
        ws.getCell('A2').value = { formula: 'B4' };
      },
      (ws: ReturnType<Workbook['addWorksheet']>, wb: Workbook) => {
        void ws;
        // One the move leaves alone, and one it would follow.
        wb.definedNames.add('S!$Z$1', 'M');
        wb.definedNames.add('S!$B$4', 'N');
      },
    ]) {
      const { wb, ws, table } = sheet({
        totalsRow: true,
        columns: [
          { name: 'a', totalsRowLabel: 'Tot' },
          { name: 'b', totalsRowFunction: 'sum' },
        ],
      });
      set(ws, wb);
      table.addRow([5, 6]);
      expect(() => table.commit()).toThrow(
        /a formula reads the cells it would move/u,
      );
      expect(table.tableRef).toBe('A1:B4');
    }
  });

  it('refuses a short row landing where the totals row stood', () => {
    const { ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    // ExcelJS writes only the columns the row names, leaving the old
    // `SUBTOTAL` standing in a data cell (4.4.0, 2026-12-15 measured);
    // the core carries that cell away with the row.
    table.addRow([5]);
    expect(() => table.commit()).toThrow(
      /row 2 of table "T" has 1 of its 2 values, and it lands where the totals row stood/u,
    );
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('A4').value).toBe('Tot');
  });

  it('reads a table a file left with no data row beside one that grows', async () => {
    const made = new Workbook();
    const sheetOf = made.addWorksheet('S');
    sheetOf.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'a', totalsRowLabel: 'Tot' }],
      rows: [[1]],
    });
    sheetOf.addTable({
      name: 'U',
      ref: 'D1',
      headerRow: true,
      columns: [{ name: 'z' }],
      rows: [[1], [2]],
    });
    // A part saying its table has a header row, a totals row and no
    // data row at all is one the core turns down — ExcelJS writes one
    // for `addTable({ rows: [], totalsRow: true })`. The stand-in
    // workbook builds it without the totals row rather than letting it
    // stop another table's commit.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('A1:A3', 'A1:A2'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const other = wb.getWorksheet('S')!.getTable('U')!;
    other.addRow([3]);
    // A rename brings the stand-in workbook in, which is where the
    // part the core turns down would otherwise stop this commit.
    other.name = 'Totals';
    other.commit();
    expect(other.tableRef).toBe('D1:D4');
    expect(other.name).toBe('Totals');
  });

  it('writes over a formula in a row it moves, without calling it a rewrite', () => {
    const { ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    // Taking a row away writes the one below it over this cell, which
    // is the write the commit asked for, not a formula it rewrote.
    ws.getCell('A2').value = { formula: 'D9' };
    table.removeRows(0, 1);
    table.commit();
    expect(table.tableRef).toBe('A1:B3');
    expect(ws.getCell('A2').value).toBe(3);
    expect(ws.getCell('A3').value).toBe('Tot');
  });

  it('moves the totals row of a table with no header row', () => {
    const { ws, table } = sheet({
      headerRow: false,
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    expect(table.tableRef).toBe('A1:B3');
    table.addRow([5, 6]);
    table.commit();
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('A3').value).toBe(5);
    expect(ws.getCell('A4').value).toBe('Tot');
  });

  it('refuses a height change over a print area or print titles', () => {
    for (const set of ['printArea', 'printTitlesRow'] as const) {
      const { ws, table } = sheet({
        totalsRow: true,
        columns: [
          { name: 'a', totalsRowLabel: 'Tot' },
          { name: 'b', totalsRowFunction: 'sum' },
        ],
      });
      ws.pageSetup[set] = set === 'printArea' ? '$B$4' : '$4:$4';
      table.addRow([5, 6]);
      expect(() => table.commit()).toThrow(
        /is written as a range the core would move with the totals row/u,
      );
      expect(table.tableRef).toBe('A1:B4');
    }
  });

  it('refuses a height change the totals formula of a file would follow', async () => {
    const made = new Workbook();
    const sheetOf = made.addWorksheet('S');
    sheetOf.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        {
          name: 'b',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(B2:B3)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    // ExcelJS writes a `custom` total into the cell alone, and keeps
    // `SUM(B2)` through a height change; the core would move the cell
    // and rewrite it to follow. The stand-in workbook carries what the
    // cell holds, which is how this is seen before anything is
    // written.
    const bytes = await made.xlsx.writeBuffer();
    const wb = new Workbook();
    await wb.xlsx.load(bytes as unknown as ArrayBuffer);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.removeRows(0, 1);
    expect(() => table.commit()).toThrow(/reads the cells it would move/u);
    expect(table.tableRef).toBe('A1:B4');
  });

  it('refuses to change the height of a table a file left with no data row', async () => {
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'a', totalsRowLabel: 'Tot' }],
      rows: [[1]],
    });
    // The core keeps no such table, so the stand-in workbook cannot
    // build this one with its totals row — and without the row it
    // would move nothing and see nothing. Said rather than guessed.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('A1:A3', 'A1:A2'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addRow([5]);
    expect(() => table.commit()).toThrow(/needs a row above its totals row/u);
    expect(table.tableRef).toBe('A1:A2');
  });

  it('refuses a height change the totals cell of another table would follow', async () => {
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'Sales',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    made.addWorksheet('U').addTable({
      name: 'U',
      ref: 'B1',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'Y', totalsRowLabel: 'L' }, { name: 'Z' }],
      rows: [[1, 2]],
    });
    // A table a file left with no data row stands in the stand-in
    // workbook **without** its totals row, so that row is data there —
    // and its cells have to be copied like any other, or a formula in
    // one would go unread. ExcelJS writes such a table for
    // `addTable({ rows: [], totalsRow: true })`.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table2.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('B1:C3', 'B1:C2'),
          ),
        // Its totals cell reads the cell the other table's totals row
        // would move, which only a file can say: the table owns that
        // cell, so nothing may write it from here.
        'xl/worksheets/sheet2.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace('<c r="C2"><v>2</v></c>', '<c r="C2"><f>S!C5</f></c>'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('Sales')!;
    table.addRow([5, 6]);
    expect(() => table.commit()).toThrow(
      /a formula reads the cells it would move \(U!C2: S!C5\)/u,
    );
    expect(table.tableRef).toBe('B2:C5');
    expect(wb.getWorksheet('U')!.getCell('C2').value).toEqual({
      formula: 'S!C5',
      result: undefined,
    });
  });

  it('puts the table and a shared formula back when a row write is turned down', async () => {
    const made = new Workbook();
    const sheetOf = made.addWorksheet('S');
    sheetOf.addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'custom', totalsRowFormula: 'ROW()' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    sheetOf.getCell('D5').value = { formula: 'ROW()' };
    // A link over a range and a shared formula straddling the table's
    // edge: neither is a cell, so the stand-in workbook carries
    // neither, and the row write is turned down after the resize has
    // gone through.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                /(<c r="C5"[^>]*>)<f>ROW\(\)<\/f>/u,
                '$1<f t="shared" ref="C5:D5" si="7">ROW()</f>',
              )
              .replace(
                /(<c r="D5"[^>]*>)<f>ROW\(\)<\/f>/u,
                '$1<f t="shared" si="7"/>',
              )
              .replace(
                '</sheetData>',
                '</sheetData><hyperlinks><hyperlink ref="B3:B4" location="S!A1" display="x"/></hyperlinks>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addRow([5, 6], 0);
    expect(() => table.commit()).toThrow(/is in the hyperlink over B3:B4/u);
    expect(table.tableRef).toBe('B2:C5');
    const back = (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
    const spelled = new TextDecoder().decode(
      unpack(new Uint8Array(back)).find(
        (entry) => entry.name === 'xl/worksheets/sheet1.xml',
      )!.bytes,
    );
    expect(spelled).toContain('<f t="shared" ref="C5:D5" si="7">ROW()</f>');
    expect(spelled).toContain('<f t="shared" si="7"/>');
  });

  it('refuses a link on a cell the totals row moves past', () => {
    const { ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    ws.getCell('A3').value = { text: '3', hyperlink: '#S!A1' };
    // The move passes over the totals row itself and the rows between
    // it and its new place. A3 is above that band when the table
    // grows, so growing goes through; shrinking brings the band up
    // over it, which the core turns down (2026-12-15 measured).
    table.addRow([5, 6]);
    table.commit();
    expect(table.tableRef).toBe('A1:B5');
    table.removeRows(0, 2);
    expect(() => table.commit()).toThrow(/the link over A3 meets the cells/u);
    expect(table.tableRef).toBe('A1:B5');
    expect(ws.getCell('A3').value).toEqual({ text: '3', hyperlink: '#S!A1' });
  });

  it('refuses a height change on a workbook written in Strict OOXML', async () => {
    for (const totalsRow of [true, false]) {
      const made = new Workbook();
      made.addWorksheet('S').addTable({
        name: 'T',
        ref: 'A1',
        headerRow: true,
        totalsRow,
        columns: totalsRow
          ? [
              { name: 'a', totalsRowLabel: 'Tot' },
              { name: 'b', totalsRowFunction: 'sum' },
            ]
          : [{ name: 'a' }, { name: 'b' }],
        rows: [
          [1, 2],
          [3, 4],
        ],
      });
      const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
      const strict = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
      const swap = (bytes: Uint8Array) =>
        new TextEncoder().encode(
          new TextDecoder().decode(bytes).replaceAll(main, strict),
        );
      // The commit rewrites the table part's `ref` and the sheet, so it
      // is turned down before anything changes rather than standing
      // until the file is saved.
      const given = repack(
        new Uint8Array(
          (await made.xlsx.writeBuffer()) as unknown as ArrayBuffer,
        ),
        {
          'xl/workbook.xml': swap,
          'xl/worksheets/sheet1.xml': swap,
          'xl/tables/table1.xml': swap,
        },
      );
      const wb = new Workbook();
      await wb.xlsx.load(given);
      const ws = wb.getWorksheet('S')!;
      const table = ws.getTable('T')!;
      table.addRow([5, 6]);
      expect(() => table.commit()).toThrow(
        /editing Strict OOXML workbooks is not supported/u,
      );
      expect(table.tableRef).toBe(totalsRow ? 'A1:B4' : 'A1:B3');
      expect(ws.getCell('A3').value).toBe(3);
      // A moving totals row is moved before any cell is written, so
      // the refusal leaves the workbook untouched and it still saves.
      // Without one the rows go in first and are put back, which is an
      // edit of its own — and a Strict workbook cannot save one.
      if (totalsRow) expect(await wb.xlsx.writeBuffer()).toBeTruthy();
      else
        await expect(wb.xlsx.writeBuffer()).rejects.toThrow(
          /editing Strict OOXML workbooks is not supported/u,
        );
    }
  });

  it('refuses to grow a table whose totals row carries a link', async () => {
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
      rows: [[1, 2]],
    });
    // The totals row is the first cell the move passes, so a link on
    // it is refused in **both** directions — only a file can put one
    // there, since the table owns that cell.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</sheetData>',
                '</sheetData><hyperlinks><hyperlink ref="A3" location="S!A1" display="x"/></hyperlinks>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addRow([3, 4]);
    expect(() => table.commit()).toThrow(/the link over A3 meets the cells/u);
    expect(table.tableRef).toBe('A1:B3');
  });

  it('refuses to grow over a row its totals row would carry in', async () => {
    const { ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    // The core pulls what stands in the row the table grows into up
    // beside the data; ExcelJS writes over it. Neither is quietly done.
    ws.getCell('A5').value = 'mine';
    table.addRow([5, 6]);
    expect(() => table.commit()).toThrow(
      /A5 is not empty, and its totals row would carry what stands there into the table/u,
    );
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('A5').value).toBe('mine');
    expect(ws.getCell('A4').value).toBe('Tot');
  });

  it('writes a totals table’s rows where the height stays the same', () => {
    const { ws, table } = sheet({
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Tot' },
        { name: 'b', totalsRowFunction: 'sum' },
      ],
    });
    table.addRow([5, 6]);
    table.removeRows(0, 1);
    table.commit();
    expect(ws.getCell('A2').value).toBe(3);
    expect(ws.getCell('A3').value).toBe(5);
    expect(ws.getCell('A4').value).toBe('Tot');
  });

  it('changes a table read from a file, which ExcelJS cannot', async () => {
    const { wb } = sheet();
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const ws = back.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    // ExcelJS keeps the rows beside the sheet and has none for a table
    // it read, so `addRow` throws a TypeError there (4.4.0, 2026-12-03).
    table.addRow([5, 6]);
    table.commit();
    expect(ws.getCell('A4').value).toBe(5);
    expect(table.tableRef).toBe('A1:B4');
  });

  it('leaves the cells of a row that did not move exactly as they are', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    ws.getCell('B2').value = { formula: 'A2*2', result: 2 };
    ws.getCell('A3').value = {
      text: 'here',
      hyperlink: 'https://example.com/',
    };
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const sheet = back.getWorksheet('S')!;
    const table = sheet.getTable('T')!;
    table.addRow([5, 6]);
    table.commit();
    // Read and written back, a formula would come out as its cached
    // value and a link as plain text; the rows that did not move are
    // never written, so they keep what the file says.
    expect(sheet.getCell('B2').value).toEqual({ formula: 'A2*2', result: 2 });
    expect(sheet.getCell('A3').value).toEqual({
      text: 'here',
      hyperlink: 'https://example.com/',
    });
    expect(sheet.getCell('A4').value).toBe(5);
  });

  it('moves a row that shares a formula, keeping it in the group', () => {
    const { ws, table } = sheet({
      rows: [
        [1, 0],
        [2, 0],
      ],
    });
    // A fill-down: one cell holds the text and the rest share it.
    ws.getCell('B2').value = { formula: 'A2*2' };
    ws.getCell('B3').value = { sharedFormula: 'B2', result: 4 };
    table.addRow(['mid', 9], 1);
    table.commit();
    // The row below moves down, and the cell that only shares a formula
    // moves with it: it still reads B2's text, which from a row further
    // down is a row further down (`A2*2` → `A4*2`).
    expect(table.tableRef).toBe('A1:B4');
    expect(ws.getCell('B2').value).toEqual({
      formula: 'A2*2',
      shareType: 'shared',
      ref: 'B2:B4',
    });
    expect(ws.getCell('B3').value).toBe(9);
    expect(ws.getCell('B4').value).toEqual({
      sharedFormula: 'B2',
      result: 4,
    });
    expect(ws.getCell('B4').formula).toBe('A4*2');
  });

  it('leaves one empty row when every row is taken out', () => {
    const { ws, table } = sheet();
    table.removeRows(0, 2);
    table.commit();
    expect(table.height).toBe(0);
    expect(table.tableRef).toBe('A1:B2');
    expect(ws.getCell('A2').value).toBeNull();
    expect(ws.getCell('A3').value).toBeNull();
    // A column goes out of a table with no rows as out of any other.
    table.removeColumns(1);
    table.commit();
    table.addRow([7]);
    table.commit();
    expect(ws.getCell('A2').value).toBe(7);
    expect(table.tableRef).toBe('A1:A2');
  });

  it('refuses a row with more values than the table has columns', () => {
    const { table } = sheet();
    table.addRow([1, 2, 3]);
    expect(() => table.commit()).toThrow(/3 values, and the table has 2/);
  });

  it('leaves the columns a short row does not name', () => {
    const { ws, table } = sheet();
    ws.getCell('B4').value = 'x';
    ws.getCell('B5').value = 'y';
    table.addRow([5]);
    // A gap the row does name is written: ExcelJS writes `undefined`
    // into that cell too, and compat empties it.
    table.addRow([6, undefined as never]);
    table.commit();
    expect(ws.getCell('A4').value).toBe(5);
    expect(ws.getCell('B5').value).toBe(null);
    // ExcelJS writes a row cell by cell and never reaches the rest, so
    // `B4` keeps what it held (4.4.0, 2026-12-03).
    expect(ws.getCell('B4').value).toBe('x');
  });

  it('lets a calculated column fill the cell a short row leaves out', async () => {
    const { wb } = sheet();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<tableColumn id="2" name="b"/>',
                '<tableColumn id="2" name="b"><calculatedColumnFormula>' +
                  'T[[#This Row],[a]]*2</calculatedColumnFormula></tableColumn>',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const ws = read.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.addRow([5]);
    table.commit();
    // The core fills a calculated column into the rows a resize takes
    // in; the row named only `a`, so nothing writes over that.
    expect(ws.getCell('A4').value).toEqual(5);
    expect(ws.getCell('B4').value).toEqual({
      formula: 'T[[#This Row],[a]]*2',
      result: undefined,
    });
  });

  it('says where a place out of the table is', () => {
    const { table } = sheet();
    expect(() => table.addRow([1], -1)).toThrow(/from 0 to 2, not -1/);
    expect(() => table.addRow([1], 1.5)).toThrow(/from 0 to 2, not 1.5/);
    expect(() => table.removeRows(2)).toThrow(/from 0 to 1, not 2/);
    expect(() => table.removeRows(0, 0)).toThrow(/from 1, not 0/);
    expect(() =>
      (table as unknown as { addRow(v: unknown): void }).addRow(1),
    ).toThrow(/array of values/);
    // Past the last row is at the end, as in ExcelJS.
    table.addRow([8, 9], 7);
    table.commit();
    expect(table.tableRef).toBe('A1:B4');
  });

  it('refuses to grow a table into another one, writing nothing', () => {
    const { ws, table } = sheet();
    // Out of the way on every side, so only the one below is in reach.
    ws.addTable({
      name: 'Right',
      ref: 'D1',
      columns: [{ name: 'p' }],
      rows: [[1]],
    });
    ws.addTable({
      name: 'Below',
      ref: 'A4',
      columns: [{ name: 'q' }, { name: 'r' }],
      rows: [[1, 2]],
    });
    table.addRow([5, 6]);
    expect(() => table.commit()).toThrow(/would reach table "Below"/);
    expect(table.tableRef).toBe('A1:B3');
    expect(ws.getCell('A4').value).toBe('q');
  });

  it('does not land a pending row on a table the core made behind it', async () => {
    const { wb, ws, table } = sheet();
    table.addRow([99, 100]);
    // Both steps through the core, which compat does not see: the
    // object is not detached, and the name is a table's again.
    ws.core.removeTable('T');
    ws.getCell('E1').value = 'a';
    ws.getCell('F1').value = 'b';
    ws.getCell('E2').value = 7;
    ws.getCell('F2').value = 8;
    ws.core.addTable({ name: 'T', ref: 'E1:F2' });
    expect(() => table.commit()).toThrow(/is not the one on the sheet now/);
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    const got = read.getWorksheet('S')!;
    expect(got.getTable('T')!.tableRef).toBe('E1:F2');
    expect(got.getCell('E3').value).toBe(null);
  });

  it('says so when the core took the table out behind it', () => {
    const { ws, table } = sheet();
    ws.core.removeTable('T');
    expect(() => table.addRow([1, 2])).toThrow(/no longer holds a table/);
  });

  it('says so when the table is gone', () => {
    const { ws, table } = sheet();
    ws.removeTable('T');
    expect(() => table.addRow([1, 2])).toThrow(
      /has been removed from the sheet/,
    );
  });

  it('does not land a pending row on the table that takes the name next', () => {
    const { ws, table } = sheet();
    table.addRow([99, 100]);
    ws.removeTable('T');
    ws.addTable({
      name: 'T',
      ref: 'E1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[1, 2]],
    });
    expect(() => table.commit()).toThrow(/has been removed from the sheet/);
    expect(ws.getTable('T')!.tableRef).toBe('E1:F2');
    expect(ws.getCell('E3').value).toBe(null);
  });

  it('lets go of the object a second table of the name replaces', () => {
    const { ws } = sheet();
    const first = ws.getTable('T')!;
    ws.removeTable('T');
    const second = ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[7, 8]],
    });
    expect(second).not.toBe(first);
    expect(() => first.commit()).toThrow(/has been removed from the sheet/);
    second.addRow([9, 10]);
    second.commit();
    expect(ws.getCell('A3').value).toBe(9);
  });

  it('keeps a table whose commit the core turns down', () => {
    const { ws, table } = sheet();
    // A merge under the table stops it growing over the cells.
    ws.mergeCells('A4:B4');
    table.addRow([5, 6]);
    expect(() => table.commit()).toThrow(/merge/);
    expect(table.tableRef).toBe('A1:B3');
    expect(ws.getCell('A3').value).toBe(3);
  });

  it('counts from the top where the table has no header row', () => {
    const { ws, table } = sheet({ headerRow: false });
    expect(table.tableRef).toBe('A1:B2');
    table.addRow([5, 6]);
    table.commit();
    expect(ws.getCell('A1').value).toBe(1);
    expect(ws.getCell('A3').value).toBe(5);
    expect(table.tableRef).toBe('A1:B3');
  });

  it('puts the cells back where the table never moved', () => {
    const { ws, table } = sheet();
    table.addRow([5, { formula: '' } as never]);
    table.removeRows(0, 1);
    // Two rows before and two after, so the table keeps its height and
    // only the cells are written — and one of them is refused.
    expect(() => table.commit()).toThrow();
    expect(table.tableRef).toBe('A1:B3');
    expect([ws.getCell('A2').value, ws.getCell('A3').value]).toEqual([1, 3]);
  });

  it('puts the table back when a value of the new row is refused', () => {
    const { ws, table } = sheet();
    table.addRow([5, { formula: '' } as never]);
    expect(() => table.commit()).toThrow();
    // The table grew before the cells were written, so it is taken back
    // to where it was and the cells it took in are as they were.
    expect(table.tableRef).toBe('A1:B3');
    expect(ws.getCell('A4').value).toBe(null);
    expect(ws.getCell('A3').value).toBe(3);
  });

  it('writes the last commit where a change is still pending', async () => {
    const { wb, table } = sheet();
    table.addRow([5, 6]);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    // ExcelJS writes the last committed table as well (4.4.0,
    // 2026-12-03): a `ref` that did not match the rows would be a file
    // Excel has to repair.
    expect(back.getWorksheet('S')!.getTable('T')!.tableRef).toBe('A1:B3');
  });

  it('starts a new table of a name used before clean', () => {
    const { ws, table } = sheet();
    table.addRow([5, 6]);
    ws.removeTable('T');
    const again = ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[7, 8]],
    });
    expect(again).not.toBe(table);
    expect(ws.getTable('T')).toBe(again);
    expect(again.height).toBe(1);
  });

  it('writes the file Excel reads, with the rows it was left', async () => {
    const { wb, ws, table } = sheet();
    table.addRow([5, 6]);
    table.commit();
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!;
    expect(read.getTable('T')!.tableRef).toBe('A1:B4');
    expect(read.getCell('A4').value).toBe(5);
    expect(ws.rowCount).toBe(4);
  });
});

describe('how a table is drawn', () => {
  const plain = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: [{ name: 'Q1' }, { name: 'Q2' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    return wb;
  };

  const tablePart = async (wb: Workbook): Promise<string> =>
    new TextDecoder().decode(
      unpack(
        new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      ).find((entry) => entry.name === 'xl/tables/table1.xml')!.bytes,
    );

  it('carries the five on commit()', async () => {
    const wb = plain();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.theme = 'TableStyleDark3';
    table.showFirstColumn = true;
    table.showLastColumn = true;
    table.showColumnStripes = true;
    table.showRowStripes = false;
    // Nothing is on the sheet yet, and the table says what it will say.
    expect(table.theme).toBe('TableStyleDark3');
    expect(table.showFirstColumn).toBe(true);
    expect(table.showRowStripes).toBe(false);
    expect(await tablePart(wb)).toContain('name="TableStyleMedium2"');
    table.commit();
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!.getTable('T')!;
    expect(read.theme).toBe('TableStyleDark3');
    expect(read.showFirstColumn).toBe(true);
    expect(read.showLastColumn).toBe(true);
    expect(read.showColumnStripes).toBe(true);
    expect(read.showRowStripes).toBe(false);
  });

  it('takes the style off the table', async () => {
    const wb = plain();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.theme = null;
    expect(table.theme).toBeUndefined();
    table.commit();
    expect(await tablePart(wb)).not.toContain('name="TableStyle');
  });

  it('writes nothing when the table already says it', async () => {
    const wb = plain();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    const before = await tablePart(wb);
    table.theme = 'TableStyleMedium2';
    table.showRowStripes = true;
    table.showFirstColumn = false;
    table.commit();
    expect(await tablePart(wb)).toBe(before);
  });

  it('refuses a style Excel does not know, before anything is written', async () => {
    const wb = plain();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    const before = await tablePart(wb);
    table.theme = 'Fancy';
    // A row in the same commit, which goes in *before* the style: a
    // refusal heard only when the style is written would leave it
    // standing. So the core is asked before the first write.
    table.addRow([9, 9]);
    expect(() => table.commit()).toThrow(/must be a built-in one/u);
    expect(await tablePart(wb)).toBe(before);
    expect(wb.getWorksheet('S')!.getCell('B5').value).toBeNull();
    expect(wb.getWorksheet('S')!.getTable('T')!.height).toBe(3);
  });

  it('refuses what is neither a style name nor null, and a flag that is not said outright', () => {
    const table = plain().getWorksheet('S')!.getTable('T')!;
    const loose = table as unknown as {
      theme: unknown;
      showRowStripes: unknown;
    };
    expect(() => (loose.theme = 7)).toThrow(/built-in style or null/u);
    expect(() => (loose.theme = undefined)).toThrow(/built-in style or null/u);
    for (const value of [1, 'yes', null, undefined])
      expect(() => (loose.showRowStripes = value)).toThrow(
        /`showRowStripes` must be true or false/u,
      );
  });

  it('gives a table the file left undrawn a style, under the prefix the part binds', async () => {
    const given = repack(
      new Uint8Array(
        (await plain().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<tableStyleInfo[^>]*\/>/u, '')
              .replace(/<tableColumn /gu, '<alt:tableColumn ')
              .replace(
                '<table xmlns=',
                '<table xmlns:alt="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns=',
              ),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const table = read.getWorksheet('S')!.getTable('T')!;
    expect(table.theme).toBeUndefined();
    // Banded rows, which is how Excel draws a table whose part says
    // nothing — see "keeps the banding when the element goes in".
    expect(table.showRowStripes).toBe(true);
    table.theme = 'TableStyleLight9';
    table.commit();
    const part = await tablePart(read);
    expect(part).toContain(
      '<tableStyleInfo name="TableStyleLight9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>',
    );
    expect(part).toContain('<alt:tableColumn ');
    const back = new Workbook();
    await back.xlsx.load(await read.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getTable('T')!.theme).toBe(
      'TableStyleLight9',
    );
  });

  it('keeps the banding when the element goes in', async () => {
    // Excel draws a table whose part says nothing with banded rows, so
    // that is what the table reads as — and the element that goes in
    // has to spell the flag out, or the banding would stop.
    const given = repack(
      new Uint8Array(
        (await plain().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<tableStyleInfo[^>]*\/>/u, ''),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const table = read.getWorksheet('S')!.getTable('T')!;
    expect(table.showRowStripes).toBe(true);
    expect(table.model.style.showRowStripes).toBe(true);
    table.showFirstColumn = true;
    table.commit();
    expect(await tablePart(read)).toContain(
      '<tableStyleInfo showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>',
    );
    // And asking for the banding it already has writes no element.
    const again = new Workbook();
    await again.xlsx.load(given);
    const untouched = await tablePart(again);
    again.getWorksheet('S')!.getTable('T')!.showRowStripes = true;
    again.getWorksheet('S')!.getTable('T')!.commit();
    expect(await tablePart(again)).toBe(untouched);
  });

  it('reads no other sheet to change how the table is drawn', async () => {
    const wb = plain();
    const other = wb.addWorksheet('U');
    other.getCell('A1').value = { formula: 'ROW()' };
    const ws = wb.getWorksheet('S')!;
    // The stand-in workbook a column change is tried on carries every
    // formula of every sheet; a change that writes no cell has nothing
    // for it to find, so it is not built at all.
    const read = vi.spyOn(other.core, 'cells');
    const table = ws.getTable('T')!;
    table.showColumnStripes = true;
    table.commit();
    expect(read).not.toHaveBeenCalled();
    expect(await tablePart(wb)).toContain('showColumnStripes="1"');
  });

  it('keeps a style name the file gives that xcelljs does not know', async () => {
    const given = repack(
      new Uint8Array(
        (await plain().xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/tables/table1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace('name="TableStyleMedium2"', 'name="MyOwnStyle"'),
          ),
      },
    );
    const read = new Workbook();
    await read.xlsx.load(given);
    const table = read.getWorksheet('S')!.getTable('T')!;
    expect(table.theme).toBe('MyOwnStyle');
    table.showLastColumn = true;
    table.commit();
    const part = await tablePart(read);
    expect(part).toContain('name="MyOwnStyle"');
    expect(part).toContain('showLastColumn="1"');
  });
});

describe('whether a table has a header row', () => {
  /** A table with a header row and a totals row. */
  const headed = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    return wb;
  };

  const headedPart = async (wb: Workbook): Promise<string> =>
    new TextDecoder().decode(
      unpack(
        new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      ).find((entry) => entry.name === 'xl/tables/table1.xml')!.bytes,
    );

  it('hides it on commit(), emptying the header cells and keeping the names', async () => {
    const wb = headed();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    expect(table.headerRow).toBe(true);
    table.headerRow = false;
    // Nothing is touched before the commit.
    expect(ws.getCell('B2').value).toBe('Q1');
    expect(table.headerRow).toBe(false);
    table.commit();
    expect(table.tableRef).toBe('B3:C5');
    expect(ws.getCell('B2').value).toBeNull();
    expect(ws.getCell('C2').value).toBeNull();
    // ExcelJS moves every data row up over the header (4.4.0, measured
    // 2026-12-15); compat leaves them where they stand.
    expect(ws.getCell('B3').value).toBe(1);
    expect(ws.getCell('B5').value).toBe('All');
    const text = await headedPart(wb);
    expect(text).toContain('headerRowCount="0"');
    expect(text).toContain('ref="B3:C5"');
    // Excel repairs a headerless table that keeps its filter (16.115.2).
    expect(text).not.toContain('<autoFilter');
    expect(text).toContain('name="Q1"');
  });

  it('shows it again, writing the names back', async () => {
    const wb = headed();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.headerRow = false;
    table.commit();
    table.headerRow = true;
    table.commit();
    expect(table.tableRef).toBe('B2:C5');
    expect(ws.getCell('B2').value).toBe('Q1');
    expect(ws.getCell('C2').value).toBe('Q2');
    expect(ws.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(109,T[Q2])',
      result: undefined,
    });
    const text = await headedPart(wb);
    expect(text).toContain('ref="B2:C5"');
    // ExcelJS reads a part with no `headerRowCount` as having no header
    // row (4.4.0, measured 2026-12-15), so it is written out both ways.
    expect(text).toContain('headerRowCount="1"');
  });

  it('refuses the toggle beside any other change to the table', () => {
    for (const [change, said] of [
      [(t: Table) => t.addRow([9, 9]), /while its rows/u],
      [(t: Table) => t.removeColumns(1, 1), /while its rows/u],
      [
        (t: Table) => {
          t.getColumn(1)!.totalsRowFunction = 'count';
        },
        /while its rows/u,
      ],
      [
        (t: Table) => {
          t.totalsRow = false;
        },
        /while its rows/u,
      ],
      [
        (t: Table) => {
          t.getColumn(0)!.name = 'Other';
        },
        /while its rows/u,
      ],
    ] as const) {
      const wb = headed();
      const table = wb.getWorksheet('S')!.getTable('T')!;
      table.headerRow = false;
      change(table);
      expect(() => {
        table.commit();
      }).toThrow(said);
    }
  });

  it('refuses showing it beside another change too', () => {
    const wb = headed();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    table.headerRow = false;
    table.commit();
    table.headerRow = true;
    table.addRow([9, 9]);
    expect(() => {
      table.commit();
    }).toThrow(/cannot show the header row of table "T" while its rows/u);
  });

  it('takes the toggle beside a column only read, not changed', () => {
    // Reading a column lays the table's columns out, which the commit
    // hands over whole; that is no change to their names.
    const wb = headed();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    expect(table.getColumn(0)!.name).toBe('Q1');
    table.totalsRow = false;
    table.commit();
    table.headerRow = false;
    table.commit();
    expect(table.tableRef).toBe('B3:C4');
  });

  it('lets rows and columns move once the toggle has landed', () => {
    const wb = headed();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    table.headerRow = false;
    table.commit();
    expect(table.tableRef).toBe('B3:C4');
    table.addRow([5, 6]);
    table.commit();
    expect(table.tableRef).toBe('B3:C5');
    expect(ws.getCell('B5').value).toBe(5);
    table.removeRows(0, 1);
    table.commit();
    expect(table.tableRef).toBe('B3:C4');
  });

  it('renames a column of a headerless table, which has no cell to write', async () => {
    const wb = headed();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    table.headerRow = false;
    table.commit();
    table.getColumn(0)!.name = 'First';
    table.commit();
    expect(await headedPart(wb)).toContain('name="First"');
    expect(wb.getWorksheet('S')!.getCell('B2').value).toBeNull();
  });

  it('sheds the pending toggle when it is what the table already says', () => {
    const wb = headed();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.headerRow = true;
    table.commit();
    ws.core.setTableHeaderRow('T', false);
    expect(table.headerRow).toBe(false);
    expect(table.model.headerRow).toBe(false);
  });

  it('refuses a value that is not a boolean', () => {
    const table = headed().getWorksheet('S')!.getTable('T')!;
    expect(() => {
      (table as unknown as { headerRow: unknown }).headerRow = 'no';
    }).toThrow(/a table's `headerRow` must be true or false/u);
  });

  it('refuses hiding it over a row the file does not spell as the names', async () => {
    const wb = headed();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder().decode(held).replace('name="Q2"', 'name="Zed"'),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const sheet = back.getWorksheet('S')!;
    const table = sheet.getTable('T')!;
    table.headerRow = false;
    expect(() => {
      table.commit();
    }).toThrow(/the header cell C2 does not hold column "Zed"/u);
    // Nothing was written: the table still stands as it was read.
    expect(table.model.tableRef).toBe('B2:C5');
    expect(sheet.getCell('C2').value).toBe('Q2');
  });

  it('refuses hiding it on a part holding markup compat does not model', async () => {
    // A filter can stand inside a compatibility wrapper, which nothing
    // reads — and a headerless table that keeps one is the file Excel
    // repairs.
    const wb = headed();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              .replace(
                '<tableColumns',
                '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><autoFilter ref="B2:C4"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter></mc:Choice></mc:AlternateContent><tableColumns',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const table = back.getWorksheet('S')!.getTable('T')!;
    table.headerRow = false;
    expect(() => {
      table.commit();
    }).toThrow(/holds markup xcelljs does not model/u);
    // Nothing was written: the filter is still in the file.
    const text = new TextDecoder().decode(
      unpack(
        new Uint8Array(
          (await back.xlsx.writeBuffer()) as unknown as ArrayBuffer,
        ),
      ).find((entry) => entry.name === 'xl/tables/table1.xml')!.bytes,
    );
    expect(text).toContain('<filter val="3"/>');
    expect(text).not.toContain('headerRowCount="0"');
  });

  it('reads a headerless part however it spells the count', async () => {
    const wb = headed();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              .replace('headerRowCount="1"', 'headerRowCount="00"'),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const sheet = back.getWorksheet('S')!;
    const table = sheet.getTable('T')!;
    // `"00"` is zero, so the table has no header row and B2 is a data
    // row: hiding one must not take it.
    expect(table.headerRow).toBe(false);
    table.headerRow = false;
    table.commit();
    expect(table.tableRef).toBe('B2:C5');
    expect(sheet.getCell('B2').value).toBe('Q1');
  });

  it('refuses hiding it while the table is filtered', async () => {
    const wb = headed();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              // compat's own tables carry no filter, so one is put in.
              .replace(
                '<tableColumns',
                '<autoFilter ref="B2:C4"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter><tableColumns',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const table = back.getWorksheet('S')!.getTable('T')!;
    table.headerRow = false;
    expect(() => {
      table.commit();
    }).toThrow(/table "T" is filtered/u);
  });
});

describe('whether a table has a totals row', () => {
  /** A table with a totals row, and a column that totals something. */
  const totalled = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'Q1', totalsRowLabel: 'All' },
        { name: 'Q2', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    return wb;
  };

  const tablePart = async (wb: Workbook): Promise<string> =>
    new TextDecoder().decode(
      unpack(
        new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      ).find((entry) => entry.name === 'xl/tables/table1.xml')!.bytes,
    );

  it('hides it on commit(), emptying the cells and keeping the totals', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    expect(table.totalsRow).toBe(true);
    table.totalsRow = false;
    // The assignment is read back before it is written, as in ExcelJS.
    expect(table.totalsRow).toBe(false);
    expect(table.tableRef).toBe('B2:C5');
    table.commit();
    expect(table.tableRef).toBe('B2:C4');
    expect(ws.getCell('B5').value).toBeNull();
    expect(ws.getCell('C5').value).toBeNull();
    const text = await tablePart(wb);
    expect(text).toContain('ref="B2:C4"');
    expect(text).not.toContain('totalsRowCount');
    // What the columns total is kept, as ExcelJS and Excel keep it.
    expect(text).toContain('totalsRowLabel="All"');
    expect(text).toContain('totalsRowFunction="sum"');
  });

  it('shows it again, bringing the totals back', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    table.totalsRow = true;
    table.commit();
    expect(table.tableRef).toBe('B2:C5');
    expect(ws.getCell('B5').value).toBe('All');
    expect(ws.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(109,T[Q2])',
    });
    expect(await tablePart(wb)).toContain('totalsRowCount="1"');
  });

  it('writes nothing when the table already says it', async () => {
    const wb = totalled();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    const before = await tablePart(wb);
    table.totalsRow = true;
    table.commit();
    expect(await tablePart(wb)).toBe(before);
  });

  it('refuses anything but a boolean', () => {
    const table = totalled().getWorksheet('S')!.getTable('T')!;
    const loose = table as unknown as Record<string, unknown>;
    expect(() => {
      loose['totalsRow'] = 'yes';
    }).toThrow(/a table's `totalsRow` must be true or false/u);
  });

  it('refuses a row that is not empty, before anything is written', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    ws.getCell('C5').value = 'mine';
    const before = await tablePart(wb);
    table.totalsRow = true;
    expect(() => {
      table.commit();
    }).toThrow(/the totals cell C5 is not empty/u);
    expect(await tablePart(wb)).toBe(before);
    expect(ws.getCell('C5').value).toBe('mine');
  });

  it('refuses hiding it while a formula reads the totals row', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    wb.addWorksheet('U').getCell('A1').value = {
      formula: 'SUM(T[[#Totals],[Q2]])',
    };
    const table = ws.getTable('T')!;
    const before = await tablePart(wb);
    table.totalsRow = false;
    expect(() => {
      table.commit();
    }).toThrow(/cell U!A1 reads the totals row of table "T"/u);
    expect(await tablePart(wb)).toBe(before);
  });

  it('refuses the toggle beside rows or columns', () => {
    const one = totalled().getWorksheet('S')!.getTable('T')!;
    one.totalsRow = false;
    one.addRow([9, 9]);
    expect(() => {
      one.commit();
    }).toThrow(/cannot hide the totals row of table "T" while its rows/u);

    const two = totalled().getWorksheet('S')!.getTable('T')!;
    two.totalsRow = false;
    two.commit();
    two.totalsRow = true;
    two.addColumn({ name: 'Q9' }, [1, 2]);
    expect(() => {
      two.commit();
    }).toThrow(/cannot show the totals row of table "T" while its rows/u);
    // A refused commit leaves both waiting, so the pair stays refused;
    // committed one at a time, each lands.
    const three = totalled().getWorksheet('S')!;
    const table = three.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    table.totalsRow = true;
    table.commit();
    table.getColumn(1)!.totalsRowFunction = 'average';
    table.commit();
    expect(table.totalsRow).toBe(true);
    expect(three.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(101,T[Q2])',
    });
  });

  it('carries one on a headerless table whose rows were only read', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'B2',
      headerRow: false,
      totalsRow: true,
      columns: [{ name: 'Q1' }, { name: 'Q2', totalsRowFunction: 'sum' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    const table = ws.getTable('T')!;
    // A row added and taken away again leaves the rows seeded but every
    // one of them as it was read, so the toggle still stands on its own.
    table.addRow([9, 9]);
    table.removeRows(2, 1);
    table.totalsRow = false;
    table.commit();
    expect(table.tableRef).toBe('B2:C3');
    expect(ws.getCell('C4').value).toBeNull();
  });

  it('refuses the toggle beside a row taken out', () => {
    const table = totalled().getWorksheet('S')!.getTable('T')!;
    table.totalsRow = false;
    table.removeRows(0, 1);
    expect(() => {
      table.commit();
    }).toThrow(/cannot hide the totals row of table "T" while its rows/u);
  });

  it('lets rows and columns go in again once it is hidden', async () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    // A table with no totals row takes rows and columns again, even
    // though its part still says what each column totals.
    table.addRow([5, 6]);
    table.commit();
    expect(table.tableRef).toBe('B2:C5');
    table.addColumn({ name: 'Q3' }, [7, 8, 9]);
    table.commit();
    expect(table.tableRef).toBe('B2:D5');
    // And the same after the file has been written and read again.
    const back = new Workbook();
    await back.xlsx.load(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const read = back.getWorksheet('S')!.getTable('T')!;
    read.addRow([1, 1, 1]);
    read.commit();
    expect(read.tableRef).toBe('B2:D6');
    read.totalsRow = true;
    read.commit();
    expect(back.getWorksheet('S')!.getCell('B7').value).toBe('All');
  });

  it('refuses hiding it when a custom total is written in the cell alone', async () => {
    // ExcelJS writes `totalsRowFunction="custom"` and leaves the formula
    // in the cell only (4.4.0, measured 2026-12-15), so emptying the
    // cell would be the end of it.
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(1)!.totalsRowFunction = 'custom';
    table.getColumn(1)!.totalsRowFormula = 'ROW()';
    table.commit();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        // The part says `custom` and holds no formula, as ExcelJS writes it.
        'xl/tables/table1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              .replace(
                /<tableColumn id="2"[^>]*>.*?<\/tableColumn>/su,
                '<tableColumn id="2" name="Q2" totalsRowFunction="custom"/>',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const sheet = back.getWorksheet('S')!;
    const read = sheet.getTable('T')!;
    read.totalsRow = false;
    expect(() => {
      read.commit();
    }).toThrow(
      /the totals cell C5 holds something the table part does not say/u,
    );
    // The cell still holds it, and the file still saves.
    expect(sheet.getCell('C5').value).toEqual({ formula: 'ROW()' });
    expect(await back.xlsx.writeBuffer()).toBeTruthy();
  });

  it('refuses hiding it over a totals cell ExcelJS filled itself', async () => {
    // ExcelJS lets a value go straight into the totals row while the
    // column totals nothing (4.4.0, measured 2026-12-15), and the part
    // says nothing about it.
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.getColumn(1)!.totalsRowFunction = 'none';
    table.commit();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              .replace('<c r="C5"/>', '<c r="C5"><v>99</v></c>'),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const sheet = back.getWorksheet('S')!;
    expect(sheet.getCell('C5').value).toBe(99);
    const read = sheet.getTable('T')!;
    read.totalsRow = false;
    expect(() => {
      read.commit();
    }).toThrow(
      /the totals cell C5 holds something the table part does not say/u,
    );
    expect(sheet.getCell('C5').value).toBe(99);
  });

  it('refuses hiding it while the table itself calculates a column from it', async () => {
    // A file can hold a calculated column formula with plain numbers in
    // its cells, so the part is the only place it is said — and it goes
    // on filling rows added later.
    const wb = totalled();
    const given = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              .replace(
                /<tableColumn id="1"([^/]*)\/>/u,
                '<tableColumn id="1"$1><calculatedColumnFormula>SUM([[#Totals],[Q2]])</calculatedColumnFormula></tableColumn>',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(given);
    const table = back.getWorksheet('S')!.getTable('T')!;
    table.totalsRow = false;
    expect(() => {
      table.commit();
    }).toThrow(/a column formula of the table itself reads the totals row/u);
  });

  it('sheds the pending toggle when it is what the table already says', () => {
    const wb = totalled();
    const ws = wb.getWorksheet('S')!;
    const table = ws.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    // The same value again: the commit has nothing to carry, so nothing
    // is left waiting to answer for the table either.
    table.totalsRow = false;
    table.commit();
    ws.core.setTableTotalsRow('T', true);
    expect(table.totalsRow).toBe(true);
    expect(table.model.totalsRow).toBe(true);
  });

  it('reads no other sheet to show or hide one', () => {
    const wb = totalled();
    const other = wb.addWorksheet('U');
    other.getCell('A1').value = { formula: 'SUM(S!B3:B4)' };
    const watch = vi.spyOn(other.core, 'cells');
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.totalsRow = false;
    table.commit();
    expect(watch).not.toHaveBeenCalled();
  });
});

describe("a table column's filter button", () => {
  /** A three-column table with a button on its first column only. */
  const built = (): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [
        { name: 'a', filterButton: true },
        { name: 'b' },
        { name: 'c' },
      ],
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
    });
    return wb;
  };

  it('writes the buttons the columns asked for', async () => {
    const part = await partOf(built(), 'xl/tables/table1.xml');
    // What ExcelJS writes for the same table, bar an element for every
    // column (4.4.0, measured 2026-12-16): only a column hiding its
    // button needs one, which is how Excel writes the table (16.115.2).
    expect(part).toContain(
      '<autoFilter ref="B2:D4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
  });

  it('shows one on commit, and reads the change before it runs', async () => {
    const wb = built();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.getColumn(1).filterButton = true;
    // ExcelJS answers with what was assigned before the commit too.
    expect(table.getColumn(1).filterButton).toBe(true);
    expect(table.getColumn(2).filterButton).toBe(false);
    table.commit();
    expect(table.getColumn(1).filterButton).toBe(true);
    expect(await partOf(wb, 'xl/tables/table1.xml')).toContain(
      '<autoFilter ref="B2:D4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
  });

  it('hides one, and gives a table with no filter one when a button goes on', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[1, 2]],
    });
    // Nothing asked for a button, so the part says no filter at all.
    expect(await partOf(wb, 'xl/tables/table1.xml')).not.toContain(
      '<autoFilter',
    );
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.getColumn(1).filterButton = true;
    table.commit();
    expect(await partOf(wb, 'xl/tables/table1.xml')).toContain(
      '<autoFilter ref="B2:C3"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="0"/></autoFilter>',
    );
    table.getColumn(1).filterButton = false;
    table.commit();
    expect(await partOf(wb, 'xl/tables/table1.xml')).toContain(
      '<autoFilter ref="B2:C3"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="1"/></autoFilter>',
    );
  });

  it('asks for what the table already says, which is no change at all', async () => {
    const wb = built();
    const before = await partOf(wb, 'xl/tables/table1.xml');
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.getColumn(0).filterButton = true;
    table.getColumn(1).filterButton = false;
    table.commit();
    expect(await partOf(wb, 'xl/tables/table1.xml')).toBe(before);
  });

  it('names a value that is neither true nor false', () => {
    // ExcelJS draws a button for any truthy value (`filterButton ? '0' :
    // '1'`, 4.4.0 measured 2026-12-16 — `1` and `'yes'` both drew one).
    // compat names it instead of guessing which was meant.
    const table = built().getWorksheet('S')!.getTable('T')!;
    const loose = table.getColumn(1) as unknown as Record<string, unknown>;
    expect(() => {
      loose['filterButton'] = 'yes';
    }).toThrow(/column 1's `filterButton` must be true or false, not yes/);
    expect(table.getColumn(1).filterButton).toBe(false);
  });

  it('names one in a table going in', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    expect(() => {
      ws.addTable({
        name: 'T',
        ref: 'A1',
        columns: [
          { name: 'a' },
          { name: 'b', filterButton: 1 as unknown as boolean },
        ],
        rows: [[1, 2]],
      });
    }).toThrow(/column 1's `filterButton` must be true or false, not 1/);
  });

  it('takes a column that says nothing, and one that says null', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [
        { name: 'a' },
        { name: 'b', filterButton: null as unknown as boolean },
      ],
      rows: [[1, 2]],
    });
    const table = ws.getTable('T')!;
    expect([0, 1].map((i) => table.getColumn(i).filterButton)).toEqual([
      false,
      false,
    ]);
  });

  it('says a column waiting to go out cannot have one', () => {
    const table = built().getWorksheet('S')!.getTable('T')!;
    const column = table.getColumn(2);
    table.removeColumns(2, 1);
    expect(() => {
      column.filterButton = true;
    }).toThrow(/waiting to be taken out of it/);
  });

  it('does not ride with a column going in or out', () => {
    const wb = built();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.getColumn(1).filterButton = true;
    table.addColumn({ name: 'd' }, [7, 8]);
    expect(() => table.commit()).toThrow(
      /cannot show or hide the filter button of a column of table "T" while a column goes in or out/,
    );
  });

  it('hides the button of a column going in, as ExcelJS does', async () => {
    // ExcelJS splices in the column object as it was given, so one with
    // no `filterButton` is written `hiddenButton="1"` (4.4.0, measured
    // 2026-12-16: `addColumn({name:'Q3'})` on a filtered table).
    const wb = built();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'd' }, [7, 8]);
    table.commit();
    expect([0, 1, 2, 3].map((i) => table.getColumn(i).filterButton)).toEqual([
      true,
      false,
      false,
      false,
    ]);
    expect(await partOf(wb, 'xl/tables/table1.xml')).toContain(
      '<autoFilter ref="B2:E4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="1"/>' +
        '<filterColumn colId="3" hiddenButton="1"/></autoFilter>',
    );
  });

  it('leaves a table that draws no button alone when a column goes in', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[1, 2]],
    });
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'c' }, [3]);
    table.commit();
    // No filter to join, so the part still says nothing about one.
    expect(await partOf(wb, 'xl/tables/table1.xml')).not.toContain(
      '<autoFilter',
    );
  });

  it('hides the button of a column going into a table drawing none', async () => {
    // ExcelJS writes every button hidden for a table no column of which
    // asked for one, and the filter is still there: the core would give
    // the column going in the only button in it.
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[1, 2]],
    });
    const edited = repack(new Uint8Array(await made.xlsx.writeBuffer()), {
      'xl/tables/table1.xml': (held) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(held)
            .replace(
              '<tableColumns',
              '<autoFilter ref="B2:C3"><filterColumn colId="0" hiddenButton="1"/>' +
                '<filterColumn colId="1" hiddenButton="1"/></autoFilter>' +
                '<tableColumns',
            ),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(Buffer.from(edited));
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'c' }, [3]);
    table.commit();
    expect(await partOf(wb, 'xl/tables/table1.xml')).toContain(
      '<autoFilter ref="B2:D3"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
  });

  it('hides it on a column going into a table with no header row', async () => {
    // ExcelJS writes an `<autoFilter>` for a headerless table too, so
    // the column going in has a filter to join; hiding a button asks
    // nothing of the header row, and showing one is not what happens.
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: false,
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[1, 2]],
    });
    const edited = repack(new Uint8Array(await made.xlsx.writeBuffer()), {
      'xl/tables/table1.xml': (held) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(held)
            .replace(
              '<tableColumns',
              '<autoFilter ref="B2:C2"><filterColumn colId="0" hiddenButton="1"/>' +
                '<filterColumn colId="1" hiddenButton="1"/></autoFilter>' +
                '<tableColumns',
            ),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(Buffer.from(edited));
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'c' }, [3]);
    table.commit();
    // The file was bent on purpose: a headerless table with a filter
    // is one Excel asks to repair, so writing it has to be asked for.
    expect(
      await partOf(wb, 'xl/tables/table1.xml', [
        'autofilter-without-header-row',
      ]),
    ).toContain(
      '<autoFilter ref="B2:D2"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
  });

  it('refuses a filter whose columns may stand in a compatibility branch', async () => {
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [{ name: 'a', filterButton: true }, { name: 'b' }],
      rows: [[1, 2]],
    });
    const edited = repack(new Uint8Array(await made.xlsx.writeBuffer()), {
      'xl/tables/table1.xml': (held) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(held)
            .replace(
              /<filterColumn colId="1"[^>]*\/>/u,
              (column) =>
                '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/' +
                `markup-compatibility/2006"><mc:Choice Requires="x">${column}` +
                '</mc:Choice><mc:Fallback/></mc:AlternateContent>',
            ),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(Buffer.from(edited));
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.getColumn(0).filterButton = false;
    expect(() => table.commit()).toThrow(
      /holds a compatibility wrapper, which may hold what a column of it filters by/u,
    );
  });

  it('refuses a column going in where the part holds unknown markup', async () => {
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [{ name: 'a', filterButton: true }, { name: 'b' }],
      rows: [[1, 2]],
    });
    const bytes = new Uint8Array(await made.xlsx.writeBuffer());
    const edited = repack(bytes, {
      'xl/tables/table1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace(
              /<tableStyleInfo[^>]*\/>/u,
              (held) =>
                `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x">${held}</mc:Choice><mc:Fallback>${held}</mc:Fallback></mc:AlternateContent>`,
            ),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(Buffer.from(edited));
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.addColumn({ name: 'c' }, [3]);
    expect(() => table.commit()).toThrow(
      /cannot put a column into table "T", whose filter button it would have to show or hide: .*markup xcelljs does not model/u,
    );
  });

  it('does not ride with the header row or the totals row toggles', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    const sheet = wb.getWorksheet('S')!;
    const first = sheet.getTable('T')!;
    first.getColumn(0).filterButton = true;
    first.totalsRow = true;
    expect(() => first.commit()).toThrow(
      /cannot show the totals row of table "T" while its rows, its columns or their filter buttons change/,
    );
    const second = sheet.getTable('T')!;
    second.getColumn(0).filterButton = true;
    second.headerRow = false;
    expect(() => second.commit()).toThrow(
      /cannot hide the header row of table "T" while its rows, its columns, what they total, their names, their filter buttons or its totals row change/,
    );
  });

  it('draws none on a table with no header row', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'B2',
      headerRow: false,
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [[1, 2]],
    });
    const table = wb.getWorksheet('S')!.getTable('T')!;
    expect(table.getColumn(0).filterButton).toBe(false);
    table.getColumn(0).filterButton = true;
    expect(() => table.commit()).toThrow(
      /cannot show the filter button of column "a" of table "T": .*no header row/,
    );
  });

  it('rides with the rows and the names', async () => {
    const wb = built();
    const table = wb.getWorksheet('S')!.getTable('T')!;
    table.getColumn(1).filterButton = true;
    table.getColumn(1).name = 'B';
    table.addRow([7, 8, 9]);
    table.commit();
    const part = await partOf(wb, 'xl/tables/table1.xml');
    expect(part).toContain('name="B"');
    expect(part).toContain(
      '<autoFilter ref="B2:D5"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
    expect(wb.getWorksheet('S')!.getCell('B5').value).toBe(7);
  });
});

describe('the formula a total writes', () => {
  /** The written totals cell of a one-column table, as its formula. */
  const written = async (
    column: string,
    total: Record<string, unknown>,
  ): Promise<string | undefined> => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: column, ...total }],
      rows: [[1], [2]],
    });
    const sheet = await partOf(wb, 'xl/worksheets/sheet1.xml');
    return /<c r="A4"[^>]*>(?:<f>([^<]*)<\/f>)?/u.exec(sheet ?? '')?.[1];
  };

  /** The same table, for asking its `getFormula`. */
  const table = (column: string, total: Record<string, unknown>): Table => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    return ws.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: column, ...total }],
      rows: [[1], [2]],
    });
  };

  // Every built-in total, against the cell the file ends up holding. If
  // the core's SUBTOTAL codes or its escaping ever move, this goes red.
  const FUNCTIONS = [
    'average',
    'countNums',
    'count',
    'max',
    'min',
    'stdDev',
    'var',
    'sum',
  ] as const;
  for (const totalsRowFunction of FUNCTIONS) {
    it(`says what the file holds for a ${totalsRowFunction} total`, async () => {
      const total = { totalsRowFunction };
      const got = table('q', total).getFormula({ name: 'q', ...total });
      expect(got).toBe(await written('q', total));
      expect(got).toMatch(/^SUBTOTAL\(1(?:0[1-9]|10),T\[q\]\)$/u);
    });
  }

  // The names Excel escapes, and the two it brackets twice. ExcelJS
  // escapes none of them.
  const NAMES = ["o'x", 'a[b', 'a]b', 'a#b', 'a@b', ' lead', 'trail '];
  for (const name of NAMES) {
    it(`says what the file holds for a column called ${JSON.stringify(name)}`, async () => {
      const total = { totalsRowFunction: 'sum' as const };
      const got = table(name, total).getFormula({ name, ...total });
      expect(got).toBe(await written(name, total));
    });
  }

  it('takes a column object the table hands out', () => {
    const made = table('q', { totalsRowFunction: 'sum' });
    expect(made.getFormula(made.getColumn(0))).toBe('SUBTOTAL(109,T[q])');
    // And the frozen, read-only column off the model, which `tsc` has
    // to let through as well.
    expect(made.getFormula(made.model.columns[0]!)).toBe('SUBTOTAL(109,T[q])');
  });

  it('spells the name a rename is waiting to give the table', async () => {
    // Every other getter here reads the table as `commit()` will leave
    // it, and ExcelJS follows a pending rename too (4.4.0 measured,
    // 2026-12-18). The cell the commit writes is the proof.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const made = ws.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'p', totalsRowLabel: 'Tot' },
        { name: 'q', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    made.name = 'New';
    const said = made.getFormula({ name: 'q', totalsRowFunction: 'sum' });
    expect(said).toBe('SUBTOTAL(109,New[q])');
    made.commit();
    const sheet = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(/<c r="B4"[^>]*><f>([^<]*)<\/f>/u.exec(sheet ?? '')?.[1]).toBe(said);
  });

  it("keeps a loaded custom total's formula, which ExcelJS loses", async () => {
    // ExcelJS reads no `totalsRowFormula` back off a file, so its
    // `getFormula` answers `undefined` there (4.4.0 measured,
    // 2026-12-18). compat keeps what the file holds — and the file
    // holds the formula as Excel stores it: without the leading `=`,
    // and with the `_xlfn.` a newer function is written under.
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'p', totalsRowLabel: 'Tot' },
        {
          name: 'q',
          totalsRowFunction: 'custom',
          totalsRowFormula: '=XLOOKUP(A2,A2:A3,B2:B3)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    const wb = new Workbook();
    await wb.xlsx.load(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    const table1 = wb.getWorksheet('S')!.getTable('T')!;
    const column = table1.getColumn(1);
    expect(column.totalsRowFormula).toBe('_xlfn.XLOOKUP(A2,A2:A3,B2:B3)');
    expect(table1.getFormula(column)).toBe('_xlfn.XLOOKUP(A2,A2:A3,B2:B3)');
  });

  /** A two-column table whose second column totals nothing. */
  const nothingTotalled = (total: Record<string, unknown>): Workbook => {
    const wb = new Workbook();
    wb.addWorksheet('S').addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'p', totalsRowLabel: 'Tot' },
        { name: 'q', ...total },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    return wb;
  };

  // Asked through the column objects themselves, never a literal:
  // compat models `'none'` and no function at all alike, so a literal
  // saying `'none'` never reaches the column a caller actually holds.
  for (const [what, total] of [
    ['says so', { totalsRowFunction: 'none' as const }],
    ['names no total at all', {}],
    ['holds only a label', { totalsRowLabel: 'L' }],
  ] as const) {
    it(`answers with nothing for a column that ${what}`, () => {
      const made = nothingTotalled(total);
      const table1 = made.getWorksheet('S')!.getTable('T')!;
      expect(table1.getFormula(table1.getColumn(1))).toBeNull();
      expect(table1.getFormula(table1.model.columns[1]!)).toBeNull();
    });
  }

  it('answers with nothing for such a column read back from a file', async () => {
    // Round-tripped, the attribute is simply absent — which is its own
    // default. ExcelJS throws for this very column while answering
    // `null` for the one it wrote `none` on (4.4.0 measured,
    // 2026-12-18), so compat answers once for both.
    const made = nothingTotalled({ totalsRowFunction: 'none' });
    const wb = new Workbook();
    await wb.xlsx.load(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    const table1 = wb.getWorksheet('S')!.getTable('T')!;
    expect(table1.getColumn(1).totalsRowFunction).toBeUndefined();
    expect(table1.getFormula(table1.getColumn(1))).toBeNull();
  });

  it("hands back a custom total's own formula", () => {
    const total = {
      totalsRowFunction: 'custom' as const,
      totalsRowFormula: 'MY(1)',
    };
    expect(table('q', total).getFormula({ name: 'q', ...total })).toBe('MY(1)');
  });

  it('hands back nothing for a custom total holding no formula', () => {
    // ExcelJS gives `undefined` here, not the `null` of a column that
    // totals nothing, and the core writes no formula into the cell.
    const made = table('q', {
      totalsRowFunction: 'custom',
      totalsRowFormula: 'MY(1)',
    });
    expect(
      made.getFormula({ name: 'q', totalsRowFunction: 'custom' }),
    ).toBeUndefined();
  });

  it("answers with nothing when a custom column's formula is in the cell alone", async () => {
    // ExcelJS writes `totalsRowFunction="custom"` with no formula beside
    // it and keeps the formula in the totals cell only. Neither library
    // reads the cell, so both answer nothing there (4.4.0 measured,
    // 2026-12-18); the cell itself is kept, and reading it is the way to
    // that formula.
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'p', totalsRowLabel: 'Tot' },
        {
          name: 'q',
          totalsRowFunction: 'custom',
          totalsRowFormula: 'SUM(B2:B3)',
        },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/tables/table1.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(part)
              .replace(
                '><totalsRowFormula>SUM(B2:B3)</totalsRowFormula></tableColumn>',
                '/>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table1 = wb.getWorksheet('S')!.getTable('T')!;
    expect(wb.getWorksheet('S')!.getCell('B4').formula).toBe('SUM(B2:B3)');
    expect(table1.getFormula(table1.getColumn(1))).toBeUndefined();
  });

  it('builds the formula rather than reading the cell', async () => {
    // A totals cell read from a file keeps the file's own spelling —
    // Excel writes the table-relative `[q]` — while `getFormula` builds
    // `T[q]`. Both name the same column; ExcelJS builds it too.
    const made = new Workbook();
    made.addWorksheet('S').addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'p', totalsRowLabel: 'Tot' },
        { name: 'q', totalsRowFunction: 'sum' },
      ],
      rows: [
        [1, 2],
        [3, 4],
      ],
    });
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(part)
              .replace('SUBTOTAL(109,T[q])', 'SUBTOTAL(109,[q])'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table1 = wb.getWorksheet('S')!.getTable('T')!;
    expect(wb.getWorksheet('S')!.getCell('B4').formula).toBe(
      'SUBTOTAL(109,[q])',
    );
    expect(table1.getFormula(table1.getColumn(1))).toBe('SUBTOTAL(109,T[q])');
    // And the file keeps what it said, untouched.
    const after = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(after).toContain('SUBTOTAL(109,[q])');
  });

  it('turns down a total it does not know', () => {
    const made = table('q', { totalsRowFunction: 'sum' });
    expect(() =>
      made.getFormula({
        name: 'q',
        totalsRowFunction: 'bogus' as never,
      }),
    ).toThrow('Invalid Totals Row Function: bogus');
  });

  it('spells the table by the name a formula answers to', async () => {
    // A file may call the table one thing for the object model (`name`)
    // and another for formulas (`displayName`); compat keeps both, and
    // the reference has to use the second or Excel cannot resolve it.
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [{ name: 'q', totalsRowFunction: 'sum' }],
      rows: [[1], [2]],
    });
    const bytes = await made.xlsx.writeBuffer();
    const given = repack(new Uint8Array(bytes as unknown as ArrayBuffer), {
      'xl/tables/table1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace('displayName="T"', 'displayName="D"'),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const table1 = wb.getWorksheet('S')!.getTable('T')!;
    expect(table1.displayName).toBe('D');
    const said = table1.getFormula({ name: 'q', totalsRowFunction: 'average' });
    expect(said).toBe('SUBTOTAL(101,D[q])');
    // And the cell a commit writes says the same, so the two cannot
    // drift: ExcelJS would have written `T[q]`, which Excel repairs.
    table1.getColumn(0).totalsRowFunction = 'average';
    table1.commit();
    const part = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(/<c r="A4"[^>]*><f>([^<]*)<\/f>/u.exec(part ?? '')?.[1]).toBe(said);
  });
});

describe('a format given with a table column', () => {
  /** A sheet holding a styled table; the second row is short. */
  function made() {
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'n', totalsRowLabel: 'Total', style: { font: { bold: true } } },
        {
          name: 'q',
          totalsRowFunction: 'sum',
          style: { numFmt: '0.00', alignment: { horizontal: 'right' } },
        },
        { name: 'r', style: { font: { italic: true } } },
      ],
      rows: [['a', 1, 9], ['b']],
    });
    return { wb, sheet };
  }

  it('puts it on the cells the table writes, and no others', async () => {
    // Cell for cell what ExcelJS writes (4.4.0, measured 2026-12-20).
    // Excel 16.115.2 opened the file compat wrote without repair
    // (2026-12-20): A1 and A4 bold, B2 `0.00`, B4 right-aligned, C4
    // italic, B3 plain, and the totals cell held 1.
    const { wb, sheet } = made();
    for (const a of ['A1', 'A2', 'A3', 'A4'])
      expect(sheet.getCell(a).font).toEqual({ bold: true });
    for (const a of ['B1', 'B2', 'B4']) {
      expect(sheet.getCell(a).numFmt).toBe('0.00');
      expect(sheet.getCell(a).alignment).toEqual({ horizontal: 'right' });
    }
    for (const a of ['C1', 'C2', 'C4'])
      expect(sheet.getCell(a).font).toEqual({ italic: true });
    // The short row gave no value here, so ExcelJS leaves these alone.
    for (const a of ['B3', 'C3']) {
      expect(sheet.getCell(a).font).toBeUndefined();
      expect(sheet.getCell(a).numFmt).toBeUndefined();
    }
    // And it reaches the file, not just the object.
    const part = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(/<c r="A1" s="(\d+)"/u.exec(part ?? '')).not.toBeNull();
    expect(/<c r="B3"[^>]*s="/u.test(part ?? '')).toBe(false);
  });

  it('leaves the rest of a cell’s format where it was', () => {
    // ExcelJS assigns the style key by key, so a style naming only a
    // font does not clear a number format the cell already had — and a
    // cell the table writes keeps nothing else of its own anyway, since
    // the value is written over it.
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.getCell('A2').numFmt = '0%';
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      columns: [{ name: 'n', style: { font: { bold: true } } }],
      rows: [[1]],
    });
    expect(sheet.getCell('A2').font).toEqual({ bold: true });
    expect(sheet.getCell('A2').numFmt).toBe('0%');
  });

  it('takes a part said to be nothing as a part not given', () => {
    // `{ numFmt: undefined }` is the same as leaving it out, which is
    // how every other thing compat is handed reads an `undefined`.
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.getCell('A2').numFmt = '0%';
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      headerRow: true,
      columns: [
        {
          name: 'n',
          // What a JS caller can hand in; the type leaves it out.
          style: { font: { bold: true }, numFmt: undefined } as never,
        },
        // And a column beside it that was given no style at all.
        { name: 'm' },
      ],
      rows: [[1, 2]],
    });
    expect(sheet.getCell('A2').font).toEqual({ bold: true });
    expect(sheet.getCell('A2').numFmt).toBe('0%');
    expect(sheet.getCell('B1').font).toBeUndefined();
    expect(sheet.getCell('B2').font).toBeUndefined();
  });

  it('is undone whole when the table is refused', () => {
    // "A refused table leaves the sheet exactly as it was" — the format
    // goes back with the value.
    const { sheet } = made();
    sheet.getCell('E1').value = 'was';
    sheet.getCell('E1').font = { italic: true };
    expect(() =>
      // The core turns this down for its name — after the cells, and
      // their formats, have gone in.
      sheet.addTable({
        name: 'T',
        ref: 'E1',
        headerRow: true,
        columns: [{ name: 'z', style: { font: { bold: true } } }],
        rows: [[1]],
      }),
    ).toThrow(/is taken by another table or a defined name/u);
    expect(sheet.getCell('E1').value).toBe('was');
    expect(sheet.getCell('E1').font).toEqual({ italic: true });
    expect(sheet.getTables()).toHaveLength(1);
  });

  it('is undone whole when a part of the style is refused', async () => {
    // A value the cell turns down is only found as it is put on, which
    // is why the style goes on **before** the core is asked: a throw
    // after that would leave the table standing over cells put back to
    // what they were, and a table part in the file to match.
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.getCell('B1').value = 'was';
    sheet.getCell('B1').font = { italic: true };
    expect(() =>
      sheet.addTable({
        name: 'T',
        ref: 'A1',
        headerRow: true,
        totalsRow: true,
        columns: [
          { name: 'n', totalsRowLabel: 'Total' },
          {
            name: 'q',
            totalsRowFunction: 'sum',
            style: { alignment: { textRotation: 400 } },
          },
        ],
        rows: [['a', 1]],
      }),
    ).toThrow(/textRotation must be between -90 and 90/u);
    expect(sheet.getTables()).toHaveLength(0);
    expect(sheet.getCell('A1').value).toBeNull();
    expect(sheet.getCell('B1').value).toBe('was');
    expect(sheet.getCell('B1').font).toEqual({ italic: true });
    // And no table part went into the file.
    expect(await partOf(wb, 'xl/tables/table1.xml')).toBeUndefined();
  });

  it('leaves a merge it was refused over exactly as it was', async () => {
    // A format written into a cell a merge covers shows on every cell of
    // the block, so putting back only the cells the table aimed at left
    // the rest of the block wearing it.
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.mergeCells('A1:C1');
    sheet.getCell('A1').value = 'was';
    sheet.getCell('A1').font = { italic: true };
    // A merge the table never reaches is no part of this.
    sheet.mergeCells('F8:G8');
    sheet.getCell('F8').font = { underline: true };
    expect(() =>
      sheet.addTable({
        name: 'T',
        ref: 'B1',
        headerRow: true,
        columns: [{ name: 'n', style: { font: { bold: true } } }],
        rows: [[1]],
      }),
    ).toThrow(/overlaps the merged range A1:C1/u);
    for (const a of ['A1', 'B1', 'C1'])
      expect(sheet.getCell(a).font).toEqual({ italic: true });
    // And in the file, not only on the object.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    for (const a of ['A1', 'B1', 'C1'])
      expect(back.getWorksheet('S')!.getCell(a).font).toEqual({
        italic: true,
      });
    expect(back.getWorksheet('S')!.getCell('F8').font).toEqual({
      underline: true,
    });
  });

  it('turns a huge merge down by its corners, not cell by cell', async () => {
    // Walking a merge to put its cells back cost more memory than the
    // whole file: `A1:Z50000` is 1.3 million cells, and collecting them
    // ended the process. A merge is turned down by its range now, and
    // nothing of the table is written first.
    const built = new Workbook();
    const made = built.addWorksheet('S');
    made.getCell('A1').value = 'was';
    const given = repack(
      new Uint8Array(
        (await built.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</sheetData>',
                '</sheetData><mergeCells count="1"><mergeCell ref="A1:Z50000"/></mergeCells>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const sheet = wb.getWorksheet('S')!;
    // What the refusal costs is the point of this one, and it is counted
    // rather than weighed: the heap moves for reasons that have nothing
    // to do with this call, and weighing it made the test flake.
    const reached = vi.spyOn(sheet, 'cellAt');
    const asked = vi.spyOn(sheet.core, 'cell');
    expect(() =>
      sheet.addTable({
        name: 'T',
        ref: 'B1',
        headerRow: true,
        columns: [{ name: 'n', style: { font: { bold: true } } }],
        rows: [[1]],
      }),
    ).toThrow(/overlaps the merged range A1:Z50000/u);
    // Walking the block asked after 1,300,000 cells and took 389 MB
    // (measured 2026-12-20). Turning it down by the corners asks after
    // none at all — the refusal comes before a single cell is reached —
    // so the number to hold it to is zero, not a budget.
    expect(reached).not.toHaveBeenCalled();
    expect(asked).not.toHaveBeenCalled();
    expect(sheet.getTables()).toHaveLength(0);
  });

  it('reads the style once, and writes what it checked', async () => {
    // A key that is no part of a style at all would reach the cell, and
    // `value` would write over the table's own data.
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    let reads = 0;
    expect(() =>
      sheet.addTable({
        name: 'T',
        ref: 'A1',
        headerRow: true,
        columns: [
          {
            name: 'n',
            style: {
              font: { bold: true },
              get value() {
                reads += 1;
                return reads === 1 ? undefined : 99;
              },
            } as never,
          },
        ],
        rows: [[1]],
      }),
    ).toThrow(/`value` in a table column's style/u);
    expect(reads).toBe(1);
    expect(sheet.getTables()).toHaveLength(0);
    expect(sheet.getCell('A2').value).toBeNull();
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('A2').value).toBeNull();
  });

  it('still turns down `style` on a column object', () => {
    // The style is a thing to give when the table is made. A column read
    // back carries none — compat writes no `dxfId`, which is what
    // ExcelJS reads its own back from and which carries nothing in Excel
    // (measured 2026-12-20). ExcelJS's own setter does nothing on its
    // own either: it skips `_set`, so `cacheState()` never runs and
    // `commit()` returns at once — only a change through another setter
    // makes `store()` run again and put the style on (4.4.0, measured
    // 2026-12-20).
    const { sheet } = made();
    // The property is there at runtime and not in the type, as every
    // member compat turns down by name is.
    const column = sheet.getTable('T')!.getColumn(0) as unknown as {
      style: unknown;
    };
    expect(column.style).toBeUndefined();
    expect(() => {
      column.style = { font: { bold: true } };
    }).toThrow(/`style`/u);
  });
});

describe('a table told to spell its two names apart', () => {
  /** A sheet holding a table built from `name` and `displayName`. */
  function made(displayName?: string) {
    const wb = new Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.addTable({
      name: 'T',
      ...(displayName === undefined ? {} : { displayName }),
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'n', totalsRowLabel: 'Total' },
        { name: 'q', totalsRowFunction: 'sum' },
      ],
      rows: [
        ['a', 1],
        ['b', 2],
      ],
    });
    return { wb, sheet };
  }

  it('writes the file’s own two names', async () => {
    // Excel 16.115.2 (2026-12-19) opened this very file without repair
    // (`saved` true), gave the totals cell 3 and called the table `T` in
    // its object model, while `=SUM(D[q])` outside the table answered 3
    // as well: `displayName` is what a reference resolves against.
    const { wb, sheet } = made('D');
    const table = sheet.getTable('T')!;
    expect(table.name).toBe('T');
    expect(table.displayName).toBe('D');
    // ExcelJS keys its tables on `name` and not on `displayName`.
    expect(sheet.getTable('D')).toBeUndefined();
    expect(table.getFormula(table.model.columns[1]!)).toBe(
      'SUBTOTAL(109,D[q])',
    );
    expect(sheet.getCell('B4').formula).toBe('SUBTOTAL(109,D[q])');
    const part = await partOf(wb, 'xl/tables/table1.xml');
    expect(part).toContain('name="T" displayName="D"');
  });

  it('reads back as it was written', async () => {
    const { wb } = made('D');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const table = back.getWorksheet('S')!.getTable('T')!;
    expect(table.name).toBe('T');
    expect(table.displayName).toBe('D');
    expect(table.getFormula(table.model.columns[1]!)).toBe(
      'SUBTOTAL(109,D[q])',
    );
  });

  it('writes one name where nothing else was asked for', async () => {
    for (const same of [undefined, 'T']) {
      const { wb, sheet } = made(same);
      expect(sheet.getTable('T')!.displayName).toBe('T');
      const part = await partOf(wb, 'xl/tables/table1.xml');
      expect(part).toContain('name="T" displayName="T"');
    }
  });

  it('turns down a second name that is no name, or another table’s', () => {
    expect(() => made(7 as unknown as string)).toThrow(
      /`displayName` must be a string/u,
    );
    expect(() => made('')).toThrow(/`displayName` must not be empty/u);
    expect(() => made('1nope')).toThrow(/must start with a letter/u);
    // Either of a table's two names is taken, however the next one asks.
    const { sheet } = made('D');
    const rest = {
      ref: 'D1',
      headerRow: true,
      columns: [{ name: 'z' }],
      rows: [[1]],
    };
    for (const taken of ['T', 'd'])
      expect(() => sheet.addTable({ name: taken, ...rest })).toThrow(
        /is taken by another table or a defined name/u,
      );
    expect(() =>
      sheet.addTable({ name: 'Free', displayName: 'T', ...rest }),
    ).toThrow(/is taken by another table or a defined name/u);
    sheet.addTable({ name: 'Free', displayName: 'Other', ...rest });
    expect(sheet.getTable('Free')!.displayName).toBe('Other');
  });

  it('writes both names where they differ only in case', async () => {
    // ExcelJS writes both here too (`name="T" displayName="t"`, 4.4.0
    // measured 2026-12-19), and its `getTable('T')` still answers, since
    // a lookup ignores case. Excel 16.115.2 opened the file compat wrote
    // without repair (2026-12-19).
    const { wb, sheet } = made('t');
    expect(sheet.getTable('T')!.displayName).toBe('t');
    const part = await partOf(wb, 'xl/tables/table1.xml');
    expect(part).toContain('name="T" displayName="t"');
  });

  it('hands back the very object `getTable` gives', () => {
    // ExcelJS hands back one object for both (4.4.0, measured
    // 2026-12-19), and compat keys its tables on the file's `name` — so
    // a table made under two names has to be keyed on that one too, or
    // the object `addTable` returns can find nothing.
    const { sheet } = made('D');
    const table = sheet.addTable({
      name: 'Second',
      displayName: 'Shown',
      ref: 'E1',
      headerRow: true,
      columns: [{ name: 'z' }],
      rows: [[1]],
    });
    expect(table.name).toBe('Second');
    expect(sheet.getTable('Second')).toBe(table);
    table.addRow([2]);
    table.commit();
    expect(sheet.getCell('E3').value).toBe(2);
  });

  it('takes no table away by a name that finds none', async () => {
    // `removeTable` looks a table up the way `getTable` does. A name
    // that finds nothing there finds nothing at all — handing it on
    // would take away the table whose `displayName` it matched, which
    // ExcelJS leaves standing (4.4.0, measured 2026-12-19).
    const { wb, sheet } = made('D');
    expect(sheet.getTable('D')).toBeUndefined();
    sheet.removeTable('D');
    sheet.removeTable('Nope');
    expect(sheet.getTables()).toHaveLength(1);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getTables()).toHaveLength(1);
    // The name it does answer to finds it.
    sheet.removeTable('T');
    expect(sheet.getTables()).toHaveLength(0);
  });

  it('turns down renaming one it made itself', () => {
    // ExcelJS writes a valid file here — it moves `name` alone and leaves
    // `displayName`, with no reference to rewrite — but compat renames
    // the name formulas answer to, which is the other one, so there is
    // nothing to rename by the name ExcelJS hands in.
    const { sheet } = made('D');
    const table = sheet.getTable('T')!;
    table.name = 'New';
    expect(() => table.commit()).toThrow(/only the second can be renamed/u);
  });

  it('still turns down renaming one read back from a file', async () => {
    // Only the name formulas answer to can be renamed, and ExcelJS's
    // `name` is the other one (apps/docs/migration.md).
    const { wb } = made('D');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const table = back.getWorksheet('S')!.getTable('T')!;
    table.name = 'New';
    expect(() => table.commit()).toThrow(/only the second can be renamed/u);
  });
});

describe('what a total comes to', () => {
  const totalled = () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addTable({
      name: 'T',
      ref: 'A1',
      totalsRow: true,
      columns: [
        { name: 'a', totalsRowLabel: 'Sum', totalsRowResult: 1 },
        { name: 'b', totalsRowFunction: 'sum', totalsRowResult: 7 },
        { name: 'c' },
      ],
      rows: [
        [1, 3, 5],
        [2, 4, 6],
      ],
    });
    return { wb, ws, table: ws.getTable('T')! };
  };
  const total = (result?: unknown) => ({
    formula: 'SUBTOTAL(109,T[b])',
    ...(result === undefined ? {} : { result }),
  });

  it('is kept in the cell beside the formula, as in ExcelJS', async () => {
    const { wb, ws, table } = totalled();
    expect(ws.getCell('B4').value).toEqual(total(7));
    // A label has no result, and neither has a column totalling nothing.
    expect(ws.getCell('A4').value).toBe('Sum');
    const results = () =>
      [0, 1, 2].map((at) => table.getColumn(at).totalsRowResult);
    expect(results()).toEqual([undefined, 7, undefined]);
    table.getColumn(1).totalsRowResult = 9;
    expect(table.getColumn(1).totalsRowResult).toBe(9);
    expect(ws.getCell('B4').value).toEqual(total(7));
    table.commit();
    expect(ws.getCell('B4').value).toEqual(total(9));
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('B4').value).toEqual(total(9));
    table.getColumn(1).totalsRowResult = undefined;
    table.commit();
    expect(ws.getCell('B4').value).toEqual(total());
  });

  it('goes in with a new total, a new name and new rows', () => {
    const { ws, table } = totalled();
    const column = table.getColumn(2);
    column.totalsRowFunction = 'max';
    expect(column.totalsRowResult).toBeUndefined();
    column.totalsRowResult = 8;
    column.name = 'd';
    table.addRow([1, 2, 8]);
    table.commit();
    expect(ws.getCell('C5').value).toEqual({
      formula: 'SUBTOTAL(104,T[d])',
      result: 8,
    });
  });

  it('is refused where no cell would hold it, changing nothing', () => {
    const { ws, table } = totalled();
    const column = table.getColumn(1);
    expect(() => {
      column.totalsRowResult = { formula: 'A1' } as never;
    }).toThrow(/cannot be another formula/);
    table.getColumn(0).totalsRowResult = 3;
    expect(() => table.commit()).toThrow(/column "a" .* adds nothing up/);
    const other = totalled();
    other.table.getColumn(1).totalsRowResult = 3;
    other.table.headerRow = false;
    expect(() => other.table.commit()).toThrow(/commit that first/);
    expect(ws.getCell('B4').value).toEqual(total(7));
    expect(other.ws.getCell('B4').value).toEqual(total(7));
  });

  it('says nothing of a table with no totals row, or a column going in', () => {
    const ws = new Workbook().addWorksheet('S');
    const table = ws.addTable({
      name: 'T',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b', totalsRowResult: 7 }],
      rows: [[1, 2]],
    });
    expect(table.getColumn(1).totalsRowResult).toBeUndefined();
    table.addColumn({ name: 'c' }, [3], 2);
    expect(() => table.getColumn(2).totalsRowResult).toThrow(
      /not on the sheet until commit/,
    );
    expect(() => table.getColumn(9).totalsRowResult).toThrow(/no column 9/);
    table.getColumn(1).totalsRowResult = 7;
    expect(() => table.commit()).toThrow(/adds nothing up in a totals row/);
  });
});
