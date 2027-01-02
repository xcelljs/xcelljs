import type { SheetHandle } from '../codec/spreadsheet';
import type { checkSheetView } from './input';

import { describe, expect, it } from 'vitest';

import { MAX_PAGE_BREAKS } from '../codec/breaks';
import { WorksheetPart } from '../codec/worksheet';
import { OpcPackage } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { XcellError } from '../util/errors';
import { Cell } from './cell';
import { MAX_VALIDATIONS } from './validation';
import { Workbook } from './workbook';
import { Worksheet } from './worksheet';

function handle(state: SheetHandle['entry']['state']): SheetHandle {
  const worksheet = WorksheetPart.create();
  return {
    entry: { name: 'H', sheetId: 1, relationshipId: 'rId1', state },
    partName: '/xl/worksheets/sheet1.xml',
    worksheet,
  };
}

describe('Worksheet', () => {
  it('shares one formula across the cells that read it', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let r = 1; r <= 4; r++) ws.cell(r, 1).value = r;
    ws.cell('B1').value = {
      kind: 'formula',
      formula: 'A1*2',
      result: { kind: 'number', value: 2 },
    };
    ws.shareFormula('B1', 'B1:B4', [2, 4, 6, 8]);
    expect(ws.cell('B1').value).toEqual({
      kind: 'formula',
      formula: 'A1*2',
      result: { kind: 'number', value: 2 },
      shared: { index: 0, ref: 'B1:B4' },
    });
    expect(ws.cell('B3').value).toEqual({
      kind: 'formula',
      formula: '',
      shared: { index: 0 },
      result: { kind: 'number', value: 6 },
    });
    // The file says it the way Excel's own fill does: the text once, and
    // the group number on the cells that read it.
    const pkg = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    expect(sheet).toContain('<f t="shared" ref="B1:B4" si="0">A1*2</f>');
    expect(sheet).toContain('<c r="B3"><f t="shared" si="0"/><v>6</v></c>');
  });

  it('says the formula a cell shares, and takes one as a file holds it', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('B1').value = { kind: 'formula', formula: '_xlfn.XLOOKUP(A1)' };
    ws.shareFormula('B1', 'B1:B2');
    // A member holds no text of its own; what it says is the anchor's,
    // read from where it is — stored form and shown form alike.
    expect(ws.cell('B2').storedFormula).toBe('_xlfn.XLOOKUP(A2)');
    expect(ws.cell('B2').formula).toBe('XLOOKUP(A2)');
    expect(ws.cell('A1').storedFormula).toBeUndefined();
    // A member whose group has no cell holding the text is all the file
    // gives: only a file (or code mirroring one) holds that shape.
    ws.cell('D1').putAsRead({
      kind: 'formula',
      formula: '',
      shared: { index: 9 },
    });
    expect(ws.cell('D1').storedFormula).toBe('');
    expect(ws.cell('D1').value).toEqual({
      kind: 'formula',
      formula: '',
      shared: { index: 9 },
    });
  });

  it('lets a group grow, and gives a new one a number of its own', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('B1').value = { kind: 'formula', formula: 'A1*2' };
    ws.shareFormula('B1', 'B2');
    expect(ws.cell('B1').value).toMatchObject({
      shared: { index: 0, ref: 'B1:B2' },
    });
    // A cell far from the group still joins it, and the `ref` grows to
    // hold it: Excel reads a member outside the `ref` as `#N/A`
    // (16.115.2 measured, 2026-12-11).
    ws.shareFormula('B1', 'E9');
    expect(ws.cell('B1').value).toMatchObject({
      shared: { index: 0, ref: 'B1:E9' },
    });
    expect(ws.cell('E9').value).toEqual({
      kind: 'formula',
      formula: '',
      shared: { index: 0 },
    });
    ws.cell('G1').value = { kind: 'formula', formula: 'A1+10' };
    ws.shareFormula('G1', 'G1:G2');
    expect(ws.cell('G1').value).toMatchObject({
      shared: { index: 1, ref: 'G1:G2' },
    });
  });

  it('refuses to share what cannot head a group', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(() => ws.shareFormula('B1', 'B2')).toThrow(
      /B1 holds no formula to share/,
    );
    ws.cell('C1').value = 5;
    expect(() => ws.shareFormula('C1', 'C2')).toThrow(
      /C1 holds no formula to share/,
    );
    ws.cell('B1').value = { kind: 'formula', formula: 'A1*2' };
    ws.shareFormula('B1', 'B2');
    expect(() => ws.shareFormula('B2', 'B3')).toThrow(
      /B2 reads another cell's formula/,
    );
    ws.cell('D1').value = {
      kind: 'formula',
      formula: 'SUM(A1:A3*2)',
      array: { ref: 'D1:D2' },
    };
    expect(() => ws.shareFormula('D1', 'D3')).toThrow(/array formula/);
    ws.cell('F1').value = { kind: 'formula', formula: 'SEQUENCE(3)' };
    expect(ws.cell('F1').value).toMatchObject({ dynamic: true });
    expect(() => ws.shareFormula('F1', 'F2')).toThrow(/array formula/);
    expect(() => ws.shareFormula('B 1', 'B2')).toThrow(/invalid address/);
  });

  it('refuses a cell that would read the formula differently', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('C3').value = { kind: 'formula', formula: 'B3*2' };
    // Excel reads a member by how far it is from the anchor, so one above
    // or left of it would read references moved the other way — it wraps
    // them round the sheet (16.115.2 measured, 2026-12-11).
    expect(() => ws.shareFormula('C3', 'C1')).toThrow(
      /C1 is above or left of C3/,
    );
    expect(() => ws.shareFormula('C3', 'B3')).toThrow(
      /B3 is above or left of C3/,
    );
    // A reference that would leave the sheet is no formula at all.
    ws.cell('A1').value = { kind: 'formula', formula: 'XFD1' };
    expect(() => ws.shareFormula('A1', 'B1')).toThrow(
      /A1 read from B1 would point off the sheet/,
    );
    // One that already says `#REF!` says it from anywhere.
    ws.cell('A3').value = { kind: 'formula', formula: '#REF!+1' };
    ws.shareFormula('A3', 'B3');
    expect(ws.cell('B3').value).toMatchObject({ shared: { index: 0 } });
  });

  it('sees a reference leaving the sheet through text that says #REF!', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    // Looking for `#REF!` in the moved text would find the one already
    // written here and let the broken reference through; Excel reads the
    // moved reference as one wrapped round the sheet.
    ws.cell('B1').value = {
      kind: 'formula',
      formula: 'IF(TRUE,XFD1,"#REF!")',
    };
    expect(() => ws.shareFormula('B1', 'C1')).toThrow(
      /B1 read from C1 would point off the sheet/,
    );
    expect(ws.cell('C1').value).toEqual({ kind: 'empty' });
    // Down a row it is the same formula, so it is shared.
    ws.shareFormula('B1', 'B2');
    expect(ws.cell('B2').storedFormula).toBe('IF(TRUE,XFD2,"#REF!")');
  });

  it('reads a formula from where it was told the group is', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    // A read that hands its rows over as it goes has let the cell
    // holding the text go by the time the ones below it are asked.
    // Written as a read writes it: a cell of a group whose own cell is
    // not here is never typed in by hand.
    ws.cell('B2').putAsRead({
      kind: 'formula',
      formula: '',
      shared: { index: 0 },
    });
    expect(ws.cell('B2').formula).toBe('');
    // What it is told covers every group, the one the sheet comes to
    // hold itself included — that one is still read from the sheet.
    ws.sharedTold = (index) =>
      index === 0
        ? { row: 1, col: 2, formula: 'A1*2' }
        : { row: 1, col: 4, formula: 'Z1' };
    expect(ws.cell('B2').formula).toBe('A2*2');
    ws.cell('C1').value = { kind: 'formula', formula: 'A1+1' };
    ws.shareFormula('C1', 'C1:C2');
    expect(ws.cell('C2').formula).toBe('A2+1');
    ws.sharedTold = undefined;
    expect(ws.cell('B2').formula).toBe('');
  });

  it('stays fast when many cells read one formula', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('B1').value = { kind: 'formula', formula: 'A1*2' };
    ws.shareFormula('B1', 'B1:B5000');
    const start = cpuMillis();
    let last = '';
    for (let row = 2; row <= 5000; row++) last = ws.cell(row, 2).formula!;
    // CPU milliseconds: looking the anchor up by walking the sheet is
    // 5,000 × 5,000 cells, which took 438 ms here before the anchors
    // were kept; reading them from what is kept takes about 3 ms.
    expect(cpuMillis() - start).toBeLessThan(100);
    expect(last).toBe('A5000*2');
  });

  it('writes nothing where one cell of the fill is refused', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('B1').value = { kind: 'formula', formula: 'A1*2' };
    ws.cell('C2').value = {
      kind: 'formula',
      formula: 'SUM(A1:A2)',
      array: { ref: 'C2:C3' },
    };
    const before = await wb.write();
    expect(() => ws.shareFormula('B1', 'B1:C3')).toThrow(
      /inside the array formula/,
    );
    expect(ws.cell('B2').value).toEqual({ kind: 'empty' });
    expect(ws.cell('B1').value).toEqual({
      kind: 'formula',
      formula: 'A1*2',
    });
    expect(await wb.write()).toEqual(before);
    // A result is a value, never another formula.
    expect(() =>
      ws.shareFormula('B1', 'B1:B2', [
        undefined,
        { kind: 'formula', formula: 'A1' },
      ]),
    ).toThrow(/takes a result, not another formula/);
  });

  it('takes a cell out of a group only through its own formula', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('B1').value = { kind: 'formula', formula: 'A1*2' };
    ws.shareFormula('B1', 'B1:B2');
    // Joining a group is `shareFormula`'s to do: a cell given a group of
    // its own would be a member Excel reads as `#N/A`, or a second anchor
    // with the same number.
    expect(() => {
      ws.cell('C5').value = {
        kind: 'formula',
        formula: '',
        shared: { index: 0 },
      };
    }).toThrow(/joins a shared formula with ws.shareFormula/);
    expect(() => {
      ws.cell('C5').value = ws.cell('B1').value;
    }).toThrow(/joins a shared formula with ws.shareFormula/);
    // What the cell already says it can say again, result and all.
    const held = ws.cell('B2').value;
    ws.cell('B2').value = held;
    expect(ws.cell('B2').value).toEqual(held);
    ws.cell('B2').value = {
      kind: 'formula',
      formula: '',
      shared: { index: 0 },
      result: { kind: 'number', value: 4 },
    };
    expect(ws.cell('B2').value).toMatchObject({
      result: { kind: 'number', value: 4 },
    });
    // Its own formula takes it out of the group, as any other value does.
    ws.cell('B2').value = { kind: 'formula', formula: 'A2*2' };
    expect(ws.cell('B2').value).toEqual({ kind: 'formula', formula: 'A2*2' });
  });
  it('exposes the name and visibility of its sheet', () => {
    const workbook = new Workbook();
    const ws = workbook.addSheet('Visible');
    expect(ws.name).toBe('Visible');
    expect(ws.state).toBe('visible');
    for (const state of ['hidden', 'veryHidden'] as const) {
      const h = handle(state);
      expect(new Worksheet(workbook, h, h.worksheet!).state).toBe(state);
    }
  });

  it('exposes the sheet id the file records', () => {
    const workbook = new Workbook();
    expect(workbook.addSheet('One').id).toBe(1);
    expect(workbook.addSheet('Two').id).toBe(2);
    const h = handle('visible');
    expect(new Worksheet(workbook, h, h.worksheet!).id).toBe(1);
  });

  it('lists the rows and column ranges the file holds', () => {
    const ws = new Workbook().addSheet('S');
    expect([ws.rowNumbers(), ws.columnRanges()]).toEqual([[], []]);
    ws.cell('A1').value = 'x';
    // A row with only a height is stored, though no cell sits in it.
    ws.row(10).height = 40;
    ws.column(5).width = 20;
    expect(ws.rowNumbers()).toEqual([1, 10]);
    expect(ws.columnRanges()).toEqual([{ min: 5, max: 5 }]);
    // The used range is the cells only, which is the other question.
    expect(ws.dimension).toBe('A1');
  });

  it('lists the cells one row stores, and says where a cell sits', () => {
    const ws = new Workbook().addSheet('S');
    expect([ws.rowCells(1), ws.hasCell(1, 1)]).toEqual([[], false]);
    ws.cell('C1').value = 'x';
    ws.cell('A1').style = { border: { top: { style: 'thin' } } };
    // A cell is stored for its style alone, as `cells()` has it, and the
    // numbers come back in order.
    expect(ws.rowCells(1)).toEqual([1, 3]);
    expect([ws.hasCell(1, 1), ws.hasCell(1, 2)]).toEqual([true, false]);
  });

  it('says whether a row is stored, cell or no cell', () => {
    const ws = new Workbook().addSheet('S');
    expect([ws.hasRow(1), ws.hasRow(4)]).toEqual([false, false]);
    ws.cell('A1').value = 'x';
    // A row counts for its own properties too, as `rowNumbers` has it.
    ws.row(4).height = 30;
    expect([ws.hasRow(1), ws.hasRow(4), ws.hasRow(2)]).toEqual([
      true,
      true,
      false,
    ]);
  });

  it('says the last row it stores without listing them', () => {
    const ws = new Workbook().addSheet('S');
    expect(ws.lastRowNumber()).toBe(0);
    ws.cell('B7').value = 'x';
    // A row counts for its own properties too, as `rowNumbers` has it,
    // and the rows are not stored in order.
    ws.row(3).height = 30;
    expect([ws.lastRowNumber(), ws.rowNumbers()]).toEqual([7, [3, 7]]);
    ws.row(20).hidden = true;
    expect(ws.lastRowNumber()).toBe(20);
  });

  it('counts every edit it takes, merges and all', () => {
    const ws = new Workbook().addSheet('S');
    let seen = ws.edits;
    const counts = (what: string, write: () => void): string => {
      write();
      const grew = ws.edits > seen;
      seen = ws.edits;
      return `${what}: ${grew ? 'counted' : 'missed'}`;
    };
    expect([
      counts('value', () => (ws.cell('A1').value = 'x')),
      // The same value again: the count says the sheet was written to,
      // not that what it holds came out different.
      counts('same value', () => (ws.cell('A1').value = 'x')),
      counts('style', () => (ws.cell('A1').style = { font: { bold: true } })),
      counts('height', () => (ws.row(3).height = 20)),
      counts('hidden row', () => (ws.row(3).hidden = true)),
      counts('width', () => (ws.column(2).width = 12)),
      counts('hidden column', () => (ws.column(2).hidden = true)),
      counts('outline', () => (ws.column(2).outlineLevel = 1)),
      counts('merge', () => ws.merge('A5:B5')),
      counts('unmerge', () => void ws.unmerge('A5:B5')),
      counts('merge resized', () => {
        ws.merge('A5:B5');
        void ws.resizeMerge('A5:B5', 'A5:C5');
        void ws.unmerge('A5:C5');
      }),
      counts('rows in', () => ws.insertRows(1, 1)),
      counts('rows out', () => ws.deleteRows(1, 1)),
      counts('new cell', () => (ws.cell('D9').value = 1)),
      counts('cleared', () => (ws.cell('D9').value = null)),
      // Nothing was there, so nothing was written.
      counts('cleared again', () => (ws.cell('D9').value = null)),
    ]).toEqual([
      'value: counted',
      'same value: counted',
      'style: counted',
      'height: counted',
      'hidden row: counted',
      'width: counted',
      'hidden column: counted',
      'outline: counted',
      'merge: counted',
      'unmerge: counted',
      'merge resized: counted',
      'rows in: counted',
      'rows out: counted',
      'new cell: counted',
      'cleared: counted',
      'cleared again: missed',
    ]);
    // Reading changes nothing.
    const after = ws.edits;
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: 'x' });
    expect(ws.edits).toBe(after);
  });

  it('returns cells by address or by row and column', () => {
    const ws = new Workbook().addSheet('S');
    const byAddress = ws.cell('AB12');
    expect(byAddress).toBeInstanceOf(Cell);
    expect([byAddress.row, byAddress.col]).toEqual([12, 28]);
    const byNumber = ws.cell(12, 28);
    expect(byNumber.address).toBe('AB12');
    byAddress.value = 'same cell';
    expect(byNumber.text).toBe('same cell');
  });

  it.each(['', 'A0', '1A', 'A1:B2', 'XFE1', 'A1048577'])(
    'rejects the address %j',
    (address) => {
      const ws = new Workbook().addSheet('S');
      expect(() => ws.cell(address)).toThrow(XcellError);
      expect(() => ws.cell(address)).toThrow(
        `invalid cell address: ${address}`,
      );
    },
  );

  it('requires a column when given a row number', () => {
    const ws = new Workbook().addSheet('S');
    const loose = ws as unknown as { cell(row: number): Cell };
    expect(() => loose.cell(1)).toThrow('cell(row, col) needs a column');
  });

  it('lists stored cells row by row, left to right, in numeric order', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell(10, 1).value = 1;
    ws.cell(2, 10).value = 2;
    ws.cell(2, 2).value = 3;
    ws.cell(2, 1).style = { font: { bold: true } }; // a style alone counts
    expect([...ws.cells()].map((c) => c.address)).toEqual([
      'A2',
      'B2',
      'J2',
      'A10',
    ]);
  });

  it('has no cells and no dimension when empty', () => {
    const ws = new Workbook().addSheet('S');
    expect([...ws.cells()]).toEqual([]);
    expect(ws.dimension).toBeUndefined();
  });

  it('reports the range spanning every stored cell', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('C3').value = 1;
    expect(ws.dimension).toBe('C3');
    ws.cell('B5').value = 1;
    ws.cell('E2').value = 1;
    expect(ws.dimension).toBe('B2:E5');
    ws.cell('B5').clear();
    expect(ws.dimension).toBe('C2:E3');
  });
});

describe('rows, columns and sheet defaults', () => {
  it('returns row and column handles', () => {
    const ws = new Workbook().addSheet('S');
    expect(ws.row(4).index).toBe(4);
    expect(ws.column(3).letter).toBe('C');
    expect(ws.column('aa').index).toBe(27);
    expect(() => ws.column('A1')).toThrow(/invalid column: A1/);
  });

  it('reads and sets the default row height and column width', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(ws.defaultRowHeight).toBe(15);
    expect(ws.defaultColumnWidth).toBeUndefined();
    ws.defaultRowHeight = 18;
    ws.defaultColumnWidth = 11.5;
    const reread = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(reread.defaultRowHeight).toBe(18);
    expect(reread.defaultColumnWidth).toBe(11.5);
    ws.defaultColumnWidth = undefined;
    expect(ws.defaultColumnWidth).toBeUndefined();
    expect(() => (ws.defaultRowHeight = 500)).toThrow(/default row height/);
    expect(() => (ws.defaultColumnWidth = 300)).toThrow(/default column width/);
  });

  it('marks a default row height custom, which is what Excel reads', async () => {
    const { OpcPackage } = await import('../opc');
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.defaultRowHeight = 30;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = await pkg.readText('/xl/worksheets/sheet1.xml');
    expect(xml).toContain(
      '<sheetFormatPr defaultRowHeight="30" customHeight="1"/>',
    );
  });

  it('colours the tab, and takes the colour away again', async () => {
    const { OpcPackage } = await import('../opc');
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(ws.tabColor).toBeUndefined();
    ws.tabColor = { rgb: '00FF00' };
    expect(ws.tabColor).toEqual({ rgb: 'FF00FF00' });
    const back = await Workbook.read(await wb.write());
    const reread = back.sheets[0]!;
    expect(reread.tabColor).toEqual({ rgb: 'FF00FF00' });
    reread.tabColor = undefined;
    expect(reread.tabColor).toBeUndefined();
    const pkg = await OpcPackage.open(await back.write());
    expect(await pkg.readText('/xl/worksheets/sheet1.xml')).not.toContain(
      'sheetPr',
    );
    expect(() => (ws.tabColor = { rgb: 'nope' })).toThrow(/invalid color/);
  });

  it('says how deep its groups go, and takes a depth of its own', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(ws.rowOutlineLevel).toBe(0);
    expect(ws.columnOutlineLevel).toBe(0);
    ws.row(2).outlineLevel = 2;
    ws.column(3).outlineLevel = 1;
    expect(ws.rowOutlineLevel).toBe(2);
    // What the groups come to, and nothing the sheet itself has said.
    expect(ws.saidOutlineLevel('row')).toBe(0);
    expect(ws.columnOutlineLevel).toBe(1);
    // Said outright, the rows' own levels no longer set it.
    ws.rowOutlineLevel = 5;
    ws.columnOutlineLevel = 3;
    expect(ws.rowOutlineLevel).toBe(5);
    expect(ws.saidOutlineLevel('row')).toBe(5);
    expect(ws.saidOutlineLevel('column')).toBe(3);
    expect(ws.columnOutlineLevel).toBe(3);
    const reread = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(reread.rowOutlineLevel).toBe(5);
    expect(reread.columnOutlineLevel).toBe(3);
    // 0 said outright is written out, so it survives the round trip: a
    // sheet that left it unsaid would answer with the depth of the
    // columns it does group.
    ws.columnOutlineLevel = 0;
    expect(ws.columnOutlineLevel).toBe(0);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.columnOutlineLevel,
    ).toBe(0);
    expect(() => (ws.rowOutlineLevel = 8)).toThrow(/outline level/);
    expect(() => (ws.columnOutlineLevel = -1)).toThrow(/outline level/);
  });

  it('counts the groups again once one has moved, not what the file said', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.row(2).outlineLevel = 2;
    const read = (await Workbook.read(await wb.write())).sheets[0]!;
    // Straight off the file it is the number the file carries.
    expect(read.rowOutlineLevel).toBe(2);
    read.row(2).outlineLevel = 1;
    expect(read.rowOutlineLevel).toBe(1);
  });

  it('reports no default row height when the sheet has no sheetFormatPr', async () => {
    const { OpcPackage } = await import('../opc');
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = (await pkg.readText('/xl/worksheets/sheet1.xml')).replace(
      /<sheetFormatPr[^>]*\/>/,
      '',
    );
    pkg.setPart('/xl/worksheets/sheet1.xml', new TextEncoder().encode(xml));
    expect(
      (await Workbook.read(await pkg.write())).sheets[0]!.defaultRowHeight,
    ).toBeUndefined();
  });

  it('merges and unmerges ranges, and tells cells their merge', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'title';
    ws.merge('A1:C1');
    ws.merge('b3:a2'); // any corner order
    expect(ws.merges).toEqual(['A1:C1', 'A2:B3']);
    expect(ws.cell('B1').merge).toBe('A1:C1');
    expect(ws.cell('D1').merge).toBeUndefined();
    expect(() => ws.merge('C1:D2')).toThrow(/overlaps the merged range A1:C1/);
    expect(() => ws.merge('E5')).toThrow(/more than one cell/);
    expect(() => ws.merge('nope')).toThrow(
      new XcellError('invalid range: nope'),
    );
    expect(ws.unmerge('A2:B3')).toBe(true);
    expect(ws.unmerge('A2:B3')).toBe(false);
    // A merge can be given other edges without going and coming back,
    // which keeps it where it is in the file.
    ws.merge('E1:F1');
    expect(ws.resizeMerge('A1:C1', 'A1:D1')).toBe(true);
    expect(ws.resizeMerge('A9:B9', 'A9:C9')).toBe(false);
    expect(() => ws.resizeMerge('A1:D1', 'A1:E1')).toThrow(
      /overlaps the merged range E1:F1/,
    );
    expect(ws.merges).toEqual(['A1:D1', 'E1:F1']);
    expect(ws.resizeMerge('A1:D1', 'A1:C1')).toBe(true);
    expect(ws.unmerge('E1:F1')).toBe(true);
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.merges).toEqual(['A1:C1']);
    expect(back.cell('A1').text).toBe('title');
  });

  it('says how the sheet is shown, and writes what it is told', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    // A new sheet has the one view Excel writes on one.
    expect(ws.views).toMatchObject([
      { workbookView: 0, zoom: 100, layout: 'normal', pane: undefined },
    ]);
    ws.views = [
      {
        zoom: 150,
        layout: 'pageLayout',
        showGridLines: false,
        pane: { frozen: true, x: 1, y: 2, active: 'bottomRight' },
        activeCell: 'C3',
      },
    ];
    // Freezing through the one surface is read by the other.
    expect(ws.frozen).toEqual({ rows: 2, columns: 1 });
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.views).toMatchObject([
      {
        zoom: 150,
        layout: 'pageLayout',
        showGridLines: false,
        activeCell: 'C3',
        pane: { frozen: true, x: 1, y: 2, active: 'bottomRight' },
      },
    ]);
    // A split takes the freeze off, and `frozen` says so.
    back.views = [{ pane: { x: 2000, y: 3000 } }];
    expect(back.frozen).toBeUndefined();
    expect(back.views[0]!.pane).toMatchObject({ frozen: false, x: 2000 });
    back.views = [];
    expect(back.views).toEqual([]);
  });

  it('takes back what the file says, however it says it', async () => {
    const { OpcPackage } = await import('../opc');
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const text = new TextDecoder().decode(
      await pkg.read('/xl/worksheets/sheet1.xml'),
    );
    // Zooms Excel takes but would not be written here, and a window
    // beyond the one a new workbook opens in.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        text.replace(
          /<sheetViews>.*?<\/sheetViews>/s,
          '<sheetViews><sheetView workbookViewId="1" zoomScale="500"' +
            ' zoomScaleNormal="0"/></sheetViews>',
        ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    const held = read.sheet('S')!;
    expect(held.views[0]).toMatchObject({
      workbookView: 1,
      zoom: 500,
      normalZoom: 0,
    });
    // Changing one thing cannot be refused for the rest: the file says
    // it already.
    held.views = held.views.map((view) => ({ ...view, showGridLines: false }));
    const back = (await Workbook.read(await read.write())).sheet('S')!;
    expect(back.views[0]).toMatchObject({
      workbookView: 1,
      zoom: 500,
      normalZoom: 0,
      showGridLines: false,
    });
    // A frozen view handed back as it stands is the file's own again.
    const held2 = back.views[0]!;
    back.views = [{ ...held2, pane: { frozen: true, x: 1, y: 2 } }];
    back.views = back.views.map((view) => ({ ...view, zoom: 120 }));
    expect(back.views[0]!.pane).toMatchObject({ frozen: true, x: 1, y: 2 });

    // The windows are the workbook's own, however many it says.
    const two = await OpcPackage.open(await read.write());
    const workbook = new TextDecoder().decode(
      await two.read('/xl/workbook.xml'),
    );
    two.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        workbook.replace('</bookViews>', '<workbookView/></bookViews>'),
      ),
    );
    const windows = (await Workbook.read(await two.write())).sheet('S')!;
    expect(() => (windows.views = [{ workbookView: 2 }])).toThrow(
      /from 0 to 1: the workbook opens in 2 windows/,
    );
    // A workbook naming no window still opens in one. (The view at that
    // place says window 1 itself, so that one is let through.)
    const none = await OpcPackage.open(await read.write());
    none.setPart(
      '/xl/workbook.xml',
      new TextEncoder().encode(
        workbook.replace(/<bookViews>.*<\/bookViews>/s, ''),
      ),
    );
    const one = (await Workbook.read(await none.write())).sheet('S')!;
    expect(one.views[0]!.workbookView).toBe(1);
    expect(() => (one.views = [{ workbookView: 2 }])).toThrow(
      /opens in 1 window/,
    );

    // Asking for them anew is another matter.
    const fresh = new Workbook().addSheet('S');
    expect(() => (fresh.views = [{ zoom: 500 }])).toThrow(/zoom/);
    expect(() => (fresh.views = [{ workbookView: 1 }])).toThrow(
      /opens in 1 window/,
    );
    // Automatic is a value of its own on the normal zoom, and is written
    // as one; the view's own zoom has no such word.
    fresh.views = [{ normalZoom: 0 }];
    expect(fresh.views[0]!.normalZoom).toBe(0);
    expect(() => (fresh.views = [{ zoom: 0 }])).toThrow(/zoom/);
    expect(() => (fresh.views = [{}, {}])).toThrow(
      /both of the workbook’s window 0/,
    );
  });

  it('says what a view may not say', () => {
    const ws = new Workbook().addSheet('S');
    const bad = (view: Parameters<typeof checkSheetView>[0]) => () =>
      (ws.views = [view]);
    expect(bad({ zoom: 9 })).toThrow(/zoom must be an integer from 10 to 400/);
    // Only the normal zoom may be automatic.
    expect(bad({ zoom: 0 })).toThrow(/zoom must be an integer/);
    expect(bad({ normalZoom: 0 })).not.toThrow();
    expect(bad({ zoom: 401 })).toThrow(/zoom/);
    expect(bad({ normalZoom: 1.5 })).toThrow(/normal zoom/);
    expect(bad({ workbookView: -1 })).toThrow(/workbook view/);
    expect(bad({ topLeftCell: 'nope' })).toThrow(/top-left cell/);
    expect(bad({ activeCell: 'A1:B2' })).toThrow(/active cell/);
    expect(bad({ layout: 'sideways' as never })).toThrow(/layout must be/);
    expect(bad({ pane: { active: 'middle' as never } })).toThrow(
      /active corner must be/,
    );
    expect(bad({ pane: { frozen: true, x: 16_384 } })).toThrow(
      /frozen pane’s columns/,
    );
    expect(bad({ pane: { frozen: true, y: -1 } })).toThrow(
      /frozen pane’s rows/,
    );
    // A split is a number, not a count: only what is not one is refused.
    expect(bad({ pane: { x: Number.NaN } })).toThrow(/split pane’s width/);
    expect(bad({ pane: { y: -1 } })).toThrow(/split pane’s height/);
    expect(bad({ pane: { topLeftCell: 'A0' } })).toThrow(
      /pane’s top-left cell/,
    );
  });

  it('freezes panes, sets the autofilter and summary positions, with checks', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(ws.frozen).toBeUndefined();
    const untouched = await Workbook.read(await wb.write());
    untouched.sheets[0]!.autoFilter = undefined; // no filter: nothing changes
    expect(untouched.document.isModified).toBe(false);
    ws.frozen = { rows: 1 };
    expect(ws.frozen).toEqual({ rows: 1, columns: 0 });
    ws.frozen = { rows: 0, columns: 0 }; // nothing frozen: unfreezes
    expect(ws.frozen).toBeUndefined();
    ws.frozen = { columns: 2 };
    for (const bad of [{ rows: -1 }, { rows: 1.5 }, { rows: 1_048_576 }])
      expect(() => (ws.frozen = bad)).toThrow(/frozen rows/);
    expect(() => (ws.frozen = { columns: 16_384 })).toThrow(/frozen columns/);
    ws.autoFilter = 'b5:a1';
    expect(ws.autoFilter).toBe('A1:B5');
    expect(() => (ws.autoFilter = 'x')).toThrow(XcellError);
    ws.summaryColumnsRight = false;
    expect(() => (ws.summaryRowsBelow = 'no' as unknown as boolean)).toThrow(
      TypeError,
    );
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.frozen).toEqual({ rows: 0, columns: 2 });
    expect(back.autoFilter).toBe('A1:B5');
    expect([back.summaryRowsBelow, back.summaryColumnsRight]).toEqual([
      true,
      false,
    ]);
    back.autoFilter = undefined;
    expect(back.autoFilter).toBeUndefined();
    const { OpcPackage } = await import('../opc');
    const xml = new TextDecoder().decode(
      await (await OpcPackage.open(await wb.write())).read('/xl/workbook.xml'),
    );
    expect(xml).toContain('>S!$A$1:$B$5</definedName>');
  });
});

describe('checking a data validation', () => {
  it('throws what adding it would, and changes nothing', () => {
    const ws = new Workbook().addSheet('S');
    ws.addDataValidation('A1', { type: 'whole', formula1: 1, formula2: 9 });
    expect(() => ws.checkDataValidation({ type: 'nope' as never })).toThrow(
      XcellError,
    );
    expect(() =>
      ws.checkDataValidation({ type: 'list', operator: 'equal' }),
    ).toThrow(XcellError);
    ws.checkDataValidation({ type: 'decimal', formula1: 0, formula2: 9 });
    // Nothing was added, removed or changed by any of that.
    expect(ws.dataValidations).toEqual([
      {
        ranges: ['A1'],
        type: 'whole',
        operator: 'between',
        formula1: '1',
        formula2: '9',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        errorStyle: 'stop',
      },
    ]);
  });
});

describe('setting a data validation over cells that have one', () => {
  it('replaces it, and leaves it alone when it cannot', () => {
    const ws = new Workbook().addSheet('S');
    const rule = { type: 'list', values: ['a', 'b'] } as const;
    ws.addDataValidation('A1:A3', rule);
    ws.setDataValidation('A2', { type: 'custom', formula1: 'TRUE()' });
    expect(ws.cell('A2').dataValidation).toMatchObject({ type: 'custom' });
    expect(ws.cell('A1').dataValidation).toMatchObject({ type: 'list' });
    // One element still, now over A1 and A3, plus the new one on A2.
    expect(ws.dataValidations).toHaveLength(2);
    expect(ws.dataValidations[0]?.ranges).toEqual(['A1', 'A3']);

    // A rule it cannot write leaves every rule as it was.
    expect(() => ws.setDataValidation('A1', { type: 'nope' as never })).toThrow(
      XcellError,
    );
    expect(ws.cell('A1').dataValidation).toMatchObject({ type: 'list' });
    expect(ws.dataValidations).toHaveLength(2);
  });
});

describe('how many data validations a sheet takes', () => {
  it('stops at the number Excel reads', () => {
    const ws = new Workbook().addSheet('S');
    const rule = { type: 'list', values: ['a', 'b'] } as const;
    for (let row = 1; row <= MAX_VALIDATIONS; row++)
      ws.addDataValidation(`A${row}`, rule);
    // [MS-OI29500] 2.1.1763: one more and Excel repairs the file.
    expect(() => ws.addDataValidation(`A${MAX_VALIDATIONS + 1}`, rule)).toThrow(
      /data validation rules/,
    );
    expect(ws.dataValidations).toHaveLength(MAX_VALIDATIONS);
  });
});

describe('how far a row\u2019s font reaches below the baseline', () => {
  it('writes it with a prefix of its own, and reads one by namespace', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    expect(ws.rowDescent).toBeUndefined();
    // Taking off what is not there changes nothing.
    ws.rowDescent = undefined;
    expect(ws.rowDescent).toBeUndefined();
    ws.rowDescent = 0.25;
    expect(ws.rowDescent).toBe(0.25);
    const xml = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // A sheet xcelljs writes binds no prefix for Excel 2009's
    // namespace, so the element declares one: a prefix with no
    // declaration is not well-formed XML.
    // The prefix is marked ignorable, as Excel marks it: a reader that
    // knows nothing of that namespace may drop what it spells.
    expect(xml).toContain(
      '<sheetFormatPr defaultRowHeight="15" ' +
        'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" ' +
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
        'mc:Ignorable="x14ac" x14ac:dyDescent="0.25"/>',
    );
    const file = await Workbook.read(await wb.write());
    const read = file.sheet('S')!;
    expect(read.rowDescent).toBe(0.25);
    // Taking it off takes the attribute off.
    read.rowDescent = undefined;
    expect(read.rowDescent).toBeUndefined();
    const again = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(again).not.toContain('dyDescent');
  });

  it('uses the prefix the file binds, and the one the element says', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';
    // A sheet written the way Excel writes one: the prefix is bound on
    // the `<worksheet>`, and nothing has been written with it yet.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(xml.replace('<worksheet ', `<worksheet xmlns:ac="${AC}" `)),
    );
    const file = await Workbook.read(await pkg.write());
    const ws = file.sheet('S')!;
    expect(ws.rowDescent).toBeUndefined();
    ws.rowDescent = 0.45;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // Written with the prefix the file binds, and no second
    // declaration of a namespace the sheet already has.
    expect(written).toContain('ac:dyDescent="0.45"');
    expect(written).not.toContain('xmlns:x14ac');
  });

  it('writes into a sheetFormatPr spelled with a prefix', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '<sheetFormatPr defaultRowHeight="15"/>',
          `<sf:sheetFormatPr xmlns:sf="${NS}" defaultRowHeight="15"></sf:sheetFormatPr>`,
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheet('S')!.rowDescent = 0.25;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // The element keeps its own name: a start tag spelled another way
    // than the end tag that stays is not XML at all.
    expect(written).toContain('<sf:sheetFormatPr ');
    expect(written).toContain('</sf:sheetFormatPr>');
    expect(written).not.toContain('<sheetFormatPr ');
  });

  it('keeps clear of a prefix the element has given to something else', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '<sheetFormatPr defaultRowHeight="15"/>',
          '<sheetFormatPr xmlns:x14ac="urn:other" x14ac:marker="1" ' +
            'defaultRowHeight="15"/>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const ws = file.sheet('S')!;
    expect(ws.rowDescent).toBeUndefined();
    ws.rowDescent = 0.25;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // `x14ac` is that element's word for something else here, so it is
    // left saying it and another prefix carries the descent.
    expect(written).toContain('xmlns:x14ac="urn:other"');
    expect(written).toContain('x14ac:marker="1"');
    expect(written).toContain(
      'xmlns:x14ac2="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"',
    );
    expect(written).toContain('x14ac2:dyDescent="0.25"');
    const read = (await Workbook.read(await file.write())).sheet('S')!;
    expect(read.rowDescent).toBe(0.25);
  });

  it('marks the prefix ignorable beside what the element already says', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '<sheetFormatPr defaultRowHeight="15"/>',
          // `mc` is this element's word for something else, and what it
          // already marks ignorable has to stay marked.
          `<sheetFormatPr xmlns:mc="urn:other" xmlns:c="${MC}" ` +
            'xmlns:k="urn:k" c:Ignorable="k" defaultRowHeight="15"/>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheet('S')!.rowDescent = 0.25;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('c:Ignorable="k x14ac"');
    expect(written).toContain('xmlns:mc="urn:other"');
    expect(written).not.toContain('xmlns:mc2');
  });

  it('marks the prefix of a value written without it', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';
    // A file something else wrote: the value is there, the prefix is
    // bound, and nothing marks it ignorable.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '<sheetFormatPr defaultRowHeight="15"/>',
          `<sheetFormatPr xmlns:ac="${AC}" defaultRowHeight="15" ` +
            'ac:dyDescent="0.3"/>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    const ws = file.sheet('S')!;
    expect(ws.rowDescent).toBe(0.3);
    ws.rowDescent = 0.45;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('ac:dyDescent="0.45"');
    expect(written).toContain('mc:Ignorable="ac"');
  });

  it('adds to the Ignorable the element already has, under its own prefix', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace('<worksheet ', `<worksheet xmlns:mc="${MC}" `).replace(
          '<sheetFormatPr defaultRowHeight="15"/>',
          // The same namespace under a second name, and the element's
          // own `Ignorable` is spelled with that one.
          `<sheetFormatPr xmlns:m="${MC}" xmlns:k="urn:k" ` +
            'm:Ignorable="k" defaultRowHeight="15"/>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheet('S')!.rowDescent = 0.25;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // One `Ignorable`, not two: a second under another prefix would be
    // the same attribute twice, which no parser takes.
    expect(written).toContain('m:Ignorable="k x14ac"');
    expect(written).not.toContain('mc:Ignorable');
  });

  it('marks a prefix the file already binds ignorable too', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(xml.replace('<worksheet ', `<worksheet xmlns:ac="${AC}" `)),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheet('S')!.rowDescent = 0.25;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('ac:dyDescent="0.25"');
    expect(written).toContain('mc:Ignorable="ac"');
    // A sheet that already says so — which is how Excel writes one —
    // is left saying it once.
    const twice = await Workbook.read(await file.write());
    const sheet = twice.sheet('S')!;
    sheet.rowDescent = undefined;
    sheet.rowDescent = 0.5;
    const again = utf8Decode(
      await (
        await OpcPackage.open(await twice.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(again).toContain('ac:dyDescent="0.5"');
    expect(again.match(/Ignorable="ac"/g)?.length).toBe(1);
  });

  it('declares a prefix for markup compatibility where the element has none', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '<sheetFormatPr defaultRowHeight="15"/>',
          '<sheetFormatPr xmlns:mc="urn:other" defaultRowHeight="15"/>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheet('S')!.rowDescent = 0.25;
    const written = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // `mc` is taken, so the next one along carries it.
    expect(written).toContain(
      'xmlns:mc2="http://schemas.openxmlformats.org/markup-compatibility/2006"',
    );
    expect(written).toContain('mc2:Ignorable="x14ac"');
  });

  it('refuses a descent the file could not carry', () => {
    const ws = new Workbook().addSheet('S');
    expect(() => {
      ws.rowDescent = -1;
    }).toThrow(/invalid row descent/);
    expect(() => {
      ws.rowDescent = Number.NaN;
    }).toThrow(/invalid row descent/);
    // The schema types it as a double, so nothing bounds it above: a
    // number that could be written is written.
    ws.rowDescent = 500;
    expect(ws.rowDescent).toBe(500);
  });
});

describe('where a printed sheet breaks', () => {
  it('writes the breaks Excel writes, and reads them back', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 12; row++) ws.cell(row, 1).value = row;
    expect(ws.rowPageBreaks).toEqual([]);
    expect(ws.columnPageBreaks).toEqual([]);
    // Out of order and twice over: one break after each row named.
    ws.rowPageBreaks = [8, 4, 4];
    ws.columnPageBreaks = [2];
    expect(ws.rowPageBreaks.map((brk) => brk.after)).toEqual([4, 8]);
    const xml = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="2">' +
        '<brk id="4" max="16383" man="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
    expect(xml).toContain(
      '<colBreaks count="1" manualBreakCount="1">' +
        '<brk id="2" max="1048575" man="1"/></colBreaks>',
    );
    const file = await Workbook.read(await wb.write());
    const read = file.sheet('S')!;
    expect(read.rowPageBreaks).toEqual([
      { after: 4, from: 0, to: 16383, manual: true, pivot: false },
      { after: 8, from: 0, to: 16383, manual: true, pivot: false },
    ]);
    expect(read.columnPageBreaks.map((brk) => brk.after)).toEqual([2]);
    // They follow the rows, as everything on the sheet does.
    read.insertRows(2, 1);
    expect(read.rowPageBreaks.map((brk) => brk.after)).toEqual([5, 9]);
    read.rowPageBreaks = [];
    expect(read.rowPageBreaks).toEqual([]);
    const again = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(again).not.toContain('<rowBreaks');
  });

  it('keeps what a break already written says, and what is written around it', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell(1, 1).value = 1;
    const bytes = await wb.write();
    const pack = await OpcPackage.open(bytes);
    const sheet = utf8Decode(await pack.read('/xl/worksheets/sheet1.xml'));
    // A sheet as another writer left it: a break over part of the
    // columns, said with attributes xcelljs does not model, and a
    // comment beside it.
    pack.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</worksheet>',
          '<rowBreaks count="1" manualBreakCount="0">' +
            '<!-- from the pivot --><brk id="4" min="1" max="4" pt="1"/>' +
            '</rowBreaks></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pack.write());
    const ws = file.sheet('S')!;
    // Read as it stands, not as a manual break across the sheet.
    expect(ws.rowPageBreaks).toEqual([
      { after: 4, from: 1, to: 4, manual: false, pivot: true },
    ]);
    ws.rowPageBreaks = [...ws.rowPageBreaks, 8];
    const xml = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="1">' +
        '<!-- from the pivot --><brk id="4" min="1" max="4" pt="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
  });

  it('adds to the breaks a file written elsewhere holds', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell(1, 1).value = 1;
    const pack = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pack.read('/xl/worksheets/sheet1.xml'));
    // What ExcelJS 4.4.0 writes: `max="16838"`, which is no column of
    // Excel's (2026-12-04 measured).
    pack.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</worksheet>',
          '<rowBreaks count="1" manualBreakCount="1">' +
            '<brk id="9" max="16838" man="1"/></rowBreaks></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pack.write());
    const ws = file.sheet('S')!;
    // Saying back what the sheet holds changes nothing, and a break
    // beside it is added rather than the file being refused.
    ws.rowPageBreaks = [...ws.rowPageBreaks];
    ws.rowPageBreaks = [...ws.rowPageBreaks, 11];
    const xml = utf8Decode(
      await (
        await OpcPackage.open(await file.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="2">' +
        '<brk id="9" max="16838" man="1"/>' +
        '<brk id="11" max="16383" man="1"/></rowBreaks>',
    );
    // A reach like that is still refused where the file does not say it.
    expect(() => {
      ws.rowPageBreaks = [{ after: 12, to: 16838 }];
    }).toThrow(/reaches column 0 to 16383, not `to` 16838/);
  });

  it('refuses the breaks markup compatibility keeps out of reach', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell(1, 1).value = 1;
    const pack = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pack.read('/xl/worksheets/sheet1.xml'));
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    // Excel resolves the wrapper and sees the break in it; xcelljs does
    // not reach inside, so it would read none and write a second
    // <rowBreaks> beside this one.
    pack.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</worksheet>',
          `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x">` +
            '<rowBreaks count="1" manualBreakCount="1">' +
            '<brk id="4" max="16383" man="1"/></rowBreaks>' +
            '<colBreaks count="1" manualBreakCount="1">' +
            '<brk id="2" max="1048575" man="1"/></colBreaks>' +
            '</mc:Choice></mc:AlternateContent></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pack.write());
    const ws = file.sheet('S')!;
    const refused = /keeps its <rowBreaks> inside markup compatibility/;
    expect(() => ws.rowPageBreaks).toThrow(refused);
    expect(() => {
      ws.rowPageBreaks = [8];
    }).toThrow(refused);
    // Both elements are in the one wrapper, so neither axis answers.
    expect(() => ws.columnPageBreaks).toThrow(
      /keeps its <colBreaks> inside markup compatibility/,
    );
    // Nor can the rows move, since the breaks would be left behind:
    // an `mc:AlternateContent` holding anything but form controls has
    // always blocked an edit.
    expect(() => ws.insertRows(2, 1)).toThrow(
      /elements xcelljs does not model/,
    );
  });

  it('counts the breaks it cannot read against Excel limit', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell(1, 1).value = 1;
    const pack = await OpcPackage.open(await wb.write());
    const sheet = utf8Decode(await pack.read('/xl/worksheets/sheet1.xml'));
    const many = Array.from(
      { length: MAX_PAGE_BREAKS - 1 },
      (_, at) => `<brk id="${at + 1}" max="16383" man="1"/>`,
    ).join('');
    pack.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</worksheet>',
          `<rowBreaks count="${MAX_PAGE_BREAKS}" manualBreakCount="${MAX_PAGE_BREAKS}">` +
            `${many}<brk id="x" man="1"/></rowBreaks></worksheet>`,
        ),
      ),
    );
    const file = await Workbook.read(await pack.write());
    const ws = file.sheet('S')!;
    // The one with an unreadable id is not in the list, but it stays in
    // the element and is written in its `count`.
    expect(ws.rowPageBreaks).toHaveLength(MAX_PAGE_BREAKS - 1);
    expect(() => {
      ws.rowPageBreaks = [...ws.rowPageBreaks, MAX_PAGE_BREAKS];
    }).toThrow(/a sheet holds 1026 row page breaks, not 1027/);
  });

  it('refuses more breaks than Excel holds', () => {
    const ws = new Workbook().addSheet('S');
    expect(() => {
      ws.rowPageBreaks = Array.from(
        { length: MAX_PAGE_BREAKS + 1 },
        (_, at) => at + 1,
      );
    }).toThrow(/a sheet holds 1026 row page breaks, not 1027/);
  });

  it('refuses a break that falls nowhere', () => {
    const ws = new Workbook().addSheet('S');
    expect(() => (ws.rowPageBreaks = [-1])).toThrow(
      /a row page break falls after row 0 to 1048575, not -1/,
    );
    expect(() => (ws.columnPageBreaks = [1.5])).toThrow(
      /a column page break falls after column 0 to 16383, not 1.5/,
    );
    expect(() => (ws.rowPageBreaks = 4 as never)).toThrow(
      /row page breaks must be an array/,
    );
  });
});

describe('moves', () => {
  it('counts what carries cells to another place, and nothing else', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A3').value = 1;
    expect(ws.moves).toBe(0);
    ws.insertRows(1);
    ws.deleteColumns(3);
    expect(ws.moves).toBe(2);
    expect(() => ws.insertRows(0)).toThrow();
    expect(ws.moves).toBe(2);
  });
});
