import type { ValueTypeValue } from './cell';
import type { Worksheet } from './worksheet';

import { describe, expect, it } from 'vitest';

import { FormulaType, ValueType } from './cell';
import { WorkbookWriter } from './stream';
import { WorkbookReader } from './stream-reader';
import { Workbook } from './workbook';

const DATE = new Date(Date.UTC(2026, 10, 26, 13, 45));

function sheet() {
  return new Workbook().addWorksheet('S');
}

/**
 * The sheet's part, for the shapes only a file holds: a member whose
 * group has no anchor is one, since `shareFormula` writes both at once.
 */
function partOf(wb: Workbook, name: string) {
  return wb.xcelljs.document.sheet(name)!.worksheet!;
}

describe('Cell', () => {
  it('tells where it is', () => {
    const cell = sheet().getCell('B3');
    expect([cell.address, cell.row, cell.col]).toEqual(['B3', 3, 2]);
    expect(cell.isMerged).toBe(false);
  });

  it('reads back every value it was given', () => {
    const ws = sheet();
    // Each expectation is what ExcelJS 4.4.0 gave for the same snippet
    // (measured 2026-11-26).
    ws.getCell('A1').value = DATE;
    ws.getCell('A2').value = { formula: 'B1+1', result: 7 };
    ws.getCell('A3').value = {
      richText: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
    };
    ws.getCell('A4').value = { error: '#N/A' };
    ws.getCell('A5').value = 12;
    ws.getCell('A7').value = true;
    expect(ws.getCell('A1').value).toEqual(DATE);
    expect(ws.getCell('A2').value).toEqual({ formula: 'B1+1', result: 7 });
    expect(ws.getCell('A3').value).toEqual({
      richText: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
    });
    expect(ws.getCell('A4').value).toEqual({ error: '#N/A' });
    expect(ws.getCell('A6').value).toBeNull();
    expect([
      ws.getCell('A1').type,
      ws.getCell('A2').type,
      ws.getCell('A3').type,
      ws.getCell('A4').type,
      ws.getCell('A5').type,
      ws.getCell('A6').type,
      ws.getCell('A7').type,
    ]).toEqual([
      ValueType.Date,
      ValueType.Formula,
      ValueType.RichText,
      ValueType.Error,
      ValueType.Number,
      ValueType.Null,
      ValueType.Boolean,
    ]);
    expect([ws.getCell('A2').formula, ws.getCell('A2').result]).toEqual([
      'B1+1',
      7,
    ]);
    expect(ws.getCell('A5').formula).toBeUndefined();
    expect(ws.getCell('A5').result).toBeUndefined();
    expect(ws.getCell('A2').value).toEqual({ formula: 'B1+1', result: 7 });
  });

  it('shows the text ExcelJS shows', () => {
    const ws = sheet();
    ws.getCell('A1').value = DATE;
    ws.getCell('A2').value = { formula: 'B1+1', result: 7 };
    ws.getCell('A3').value = 'plain';
    // ExcelJS 4.4.0 gives the JS Date's own toString() here (2026-11-26).
    expect(ws.getCell('A1').text).toBe(DATE.toString());
    expect(ws.getCell('A2').text).toBe('7');
    expect(ws.getCell('A3').toString()).toBe('plain');
    expect(ws.getCell('A2').result).toBe(7);
  });

  it('gives the formula as the file stores it, as ExcelJS does', () => {
    const ws = sheet();
    ws.core.cell('A1').value = {
      kind: 'formula',
      formula: '_xlfn.XLOOKUP(1,A:A,B:B)',
    };
    expect(ws.getCell('A1').formula).toBe('_xlfn.XLOOKUP(1,A:A,B:B)');
    // The core's own handle gives the form Excel displays instead.
    expect(ws.core.cell('A1').formula).toBe('XLOOKUP(1,A:A,B:B)');
  });

  it('reads a shared formula member as the cell it shares with', () => {
    // A fill-down writes one formula and makes the rest share it; ExcelJS
    // reads those as `{sharedFormula: 'A1'}`.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.core.cell('A1').value = { kind: 'formula', formula: 'B1+1' };
    ws.core.shareFormula('A1', 'A2', [7]);
    expect(ws.getCell('A1').value).toEqual({
      formula: 'B1+1',
      shareType: 'shared',
      ref: 'A1:A2',
    });
    // Put in another cell it is a formula of that cell's own, and said
    // again where it stands it only brings a new result.
    ws.getCell('D9').value = ws.getCell('A1').value;
    expect(ws.getCell('D9').value).toEqual({ formula: 'B1+1' });
    expect(ws.getCell('D10').value).toBeNull();
    ws.getCell('A1').value = { formula: 'B1+1', result: 6 };
    expect(ws.getCell('A1').value).toEqual({
      formula: 'B1+1',
      result: 6,
      shareType: 'shared',
      ref: 'A1:A2',
    });
    ws.getCell('A1').value = ws.getCell('D9').value;
    expect(ws.getCell('A1').result).toBeUndefined();
    expect(ws.getCell('A2').formula).toBe('B2+1');
    // Anything else would take the formula from under the others.
    for (const other of [
      1,
      { formula: 'B1+2' },
      { formula: 'B1+1', shareType: 'array' as const, ref: 'A1' },
    ])
      expect(() => {
        ws.getCell('A1').value = other;
      }).toThrow(/is the anchor of a shared formula/);
    expect(ws.getCell('A2').value).toEqual({
      sharedFormula: 'A1',
      result: 7,
    });
    // A member whose group has no cell holding the text is all the file
    // gives, so it reads as the empty formula it is.
    partOf(wb, 'S').setCell(3, 1, {
      kind: 'formula',
      formula: '',
      shared: { index: 9 },
    });
    expect(ws.getCell('A3').value).toEqual({ formula: '' });
    // And compat will not write one back.
    expect(() => {
      ws.getCell('A4').value = { formula: '' };
    }).toThrow(/formula cannot be empty/);
    // Written back, it joins the group the named cell heads.
    ws.getCell('A4').value = { sharedFormula: 'A1', result: 9 };
    expect(ws.getCell('A4').value).toEqual({
      sharedFormula: 'A1',
      result: 9,
    });
    expect(ws.getCell('A4').formula).toBe('B4+1');
    // A `ref` that names no range is no range to write.
    expect(() => {
      ws.getCell('A6').value = {
        formula: 'A1',
        shareType: 'shared',
        ref: 'nope',
      };
    }).toThrow(/invalid range: nope/);
    expect(ws.getCell('A6').value).toBeNull();
    // The cell has to hold a formula to share: an empty one, or one that
    // only reads another's, is nothing to share.
    expect(() => {
      ws.getCell('A5').value = { sharedFormula: 'B9' };
    }).toThrow(/B9 holds no formula to share/);
    expect(() => {
      ws.getCell('A5').value = { sharedFormula: 'A4' };
    }).toThrow(/A4 reads another cell's formula/);
  });

  it('says what it really holds, a formula result and all', () => {
    // ExcelJS 4.4.0 for the same cells (2026-12-06): a formula reads as
    // the kind of its cached result, and a result ExcelJS has no kind
    // for — a boolean, an error — leaves it `Null`.
    const ws = sheet();
    ws.getCell('A1').value = null;
    ws.getCell('A2').value = 42;
    ws.getCell('A3').value = 'text';
    ws.getCell('A4').value = DATE;
    ws.getCell('A5').value = true;
    ws.getCell('A6').value = { error: '#DIV/0!' };
    ws.getCell('A7').value = { richText: [{ text: 'a' }] };
    ws.getCell('A8').value = { formula: 'SUM(1,2)', result: 3 };
    ws.getCell('A9').value = { formula: 'CONCAT("a","b")', result: 'ab' };
    ws.getCell('A10').value = { formula: 'NOW()' };
    ws.getCell('A11').value = { text: 'site', hyperlink: 'https://x.test' };
    ws.getCell('A12').value = { formula: 'TODAY()', result: DATE };
    ws.getCell('A13').value = { formula: 'ISBLANK(A1)', result: true };
    ws.getCell('A14').value = {
      formula: 'A1/0',
      result: { error: '#DIV/0!' },
    };
    const held = (row: number): [ValueTypeValue, ValueTypeValue] => {
      const cell = ws.getCell(`A${row}`);
      return [cell.type, cell.effectiveType];
    };
    expect([1, 2, 3, 4, 5, 6, 7].map(held)).toEqual([
      [ValueType.Null, ValueType.Null],
      [ValueType.Number, ValueType.Number],
      [ValueType.String, ValueType.String],
      [ValueType.Date, ValueType.Date],
      [ValueType.Boolean, ValueType.Boolean],
      [ValueType.Error, ValueType.Error],
      [ValueType.RichText, ValueType.RichText],
    ]);
    expect([8, 9, 10, 11, 12, 13, 14].map(held)).toEqual([
      [ValueType.Formula, ValueType.Number],
      [ValueType.Formula, ValueType.String],
      [ValueType.Formula, ValueType.Null],
      [ValueType.Hyperlink, ValueType.Hyperlink],
      [ValueType.Formula, ValueType.Date],
      [ValueType.Formula, ValueType.Null],
      [ValueType.Formula, ValueType.Null],
    ]);
  });

  it('tells a formula of its own from one it shares', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 42;
    ws.getCell('A2').value = { formula: 'A1+1', result: 43 };
    ws.core.cell('A3').value = { kind: 'formula', formula: 'A1+2' };
    ws.core.shareFormula('A3', 'A4', [44]);
    // A member of a group whose text is nowhere in the sheet holds a
    // formula and no text, which is ExcelJS's `None`.
    partOf(wb, 'S').setCell(5, 1, {
      kind: 'formula',
      formula: '',
      shared: { index: 9 },
    });
    // A formula cell in no group at all is `None` as well.
    ws.core.cell('A6').value = { kind: 'formula', formula: '' };
    // A cell a merge covers answers for itself, which is no formula.
    ws.mergeCells('A2:B2');
    expect(
      [1, 2, 3, 4, 5, 6].map((r) => ws.getCell(`A${r}`).formulaType),
    ).toEqual([
      undefined,
      FormulaType.Master,
      FormulaType.Master,
      FormulaType.Shared,
      FormulaType.None,
      FormulaType.None,
    ]);
    expect(ws.getCell('B2').formulaType).toBeUndefined();
    // Its `effectiveType` is the top-left cell's, which is its result.
    expect(ws.getCell('B2').effectiveType).toBe(ValueType.Number);
  });

  it('escapes the text for HTML, and escapes it again if it was', () => {
    // ExcelJS 4.4.0 (2026-12-06): `html` is `text` with the five XML
    // characters replaced, so text already holding `&amp;` comes back as
    // `&amp;amp;`.
    const ws = sheet();
    ws.getCell('A1').value = 'plain <b>&amp; "quoted" \'x\'</b>';
    ws.getCell('A2').value = { richText: [{ text: 'a<b>' }, { text: ' & b' }] };
    ws.getCell('A3').value = 42;
    ws.getCell('A4').value = null;
    expect([1, 2, 3, 4].map((r) => ws.getCell(`A${r}`).html)).toEqual([
      'plain &lt;b&gt;&amp;amp; &quot;quoted&quot; &apos;x&apos;&lt;/b&gt;',
      'a&lt;b&gt; &amp; b',
      '42',
      '',
    ]);
  });

  it('gives a formula cell the html its own text makes', () => {
    // `html` only escapes `text`, so it carries the places where `text`
    // itself is not ExcelJS's. ExcelJS 4.4.0 (2026-12-06) gave `"3"`,
    // the escaped string and `""` for a formula with no result — the
    // same three — and then `"[object Object]"` for an error result,
    // `"true"` for a boolean one and the `Date.toString()` text for a
    // date; compat gives the result it holds, written out plainly.
    const ws = sheet();
    ws.getCell('A1').value = { formula: 'SUM(1,2)', result: 3 };
    ws.getCell('A2').value = { formula: 'CONCAT("a","<b>")', result: 'a<b>' };
    ws.getCell('A3').value = { formula: 'NOW()' };
    ws.getCell('A4').value = { formula: 'A1/0', result: { error: '#DIV/0!' } };
    ws.getCell('A5').value = { formula: 'ISBLANK(B1)', result: true };
    // UTC, so the text does not move with the machine's time zone.
    ws.getCell('A6').value = {
      formula: 'TODAY()',
      result: new Date(Date.UTC(2020, 0, 3)),
    };
    expect([1, 2, 3, 4, 5, 6].map((r) => ws.getCell(`A${r}`).html)).toEqual([
      '3',
      'a&lt;b&gt;',
      '',
      '#DIV/0!',
      'TRUE',
      '2020-01-03',
    ]);
  });

  it('keeps a link in the value, as ExcelJS does', () => {
    const ws = sheet();
    ws.getCell('A1').value = {
      text: 'site',
      hyperlink: 'https://example.com',
      tooltip: 'tip',
    };
    ws.getCell('A2').value = { text: 'here', hyperlink: 'Sheet2!D3' };
    expect(ws.getCell('A1').value).toEqual({
      text: 'site',
      hyperlink: 'https://example.com',
      tooltip: 'tip',
    });
    expect(ws.getCell('A2').value).toEqual({
      text: 'here',
      hyperlink: 'Sheet2!D3',
    });
    expect(ws.getCell('A1').type).toBe(ValueType.Hyperlink);
    expect(ws.getCell('A1').text).toBe('site');
    expect(ws.getCell('A1').hyperlink).toBe('https://example.com');
    expect(ws.getCell('A1').isHyperlink).toBe(true);
    expect(ws.getCell('B1').hyperlink).toBeUndefined();
    expect(ws.getCell('B1').isHyperlink).toBe(false);
    // Assigning another value takes the link off: in ExcelJS the link is
    // part of the value, so there is nothing left to carry it.
    ws.getCell('A1').value = 'bare';
    expect(ws.getCell('A1').value).toBe('bare');
    expect(ws.getCell('A1').type).toBe(ValueType.String);
  });

  it('says which names it is in, as ExcelJS does', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Data');
    wb.addWorksheet('My Sheet');
    // Each of these is what ExcelJS 4.4.0 answered for the same code
    // (measured 2026-12-01).
    expect([ws.getCell('A1').name, ws.getCell('A1').names]).toEqual([
      undefined,
      [],
    ]);
    ws.getCell('A1').name = 'one';
    expect([ws.getCell('A1').name, ws.getCell('A1').names]).toEqual([
      'one',
      ['one'],
    ]);
    ws.getCell('B2').names = ['a', 'b'];
    expect(wb.definedNames.model).toEqual([
      { name: 'one', ranges: ['Data!$A$1'] },
      { name: 'a', ranges: ['Data!$B$2'] },
      { name: 'b', ranges: ['Data!$B$2'] },
    ]);
    // Saying the list again takes the cell out of the names it left.
    ws.getCell('B2').names = ['b', 'later'];
    expect(ws.getCell('B2').names).toEqual(['b', 'later']);
    // A name over more than this cell keeps its other cells.
    wb.definedNames.add('Data!$C$3:$C$4', 'block');
    ws.getCell('C3').names = [];
    expect(wb.definedNames.getRanges('block').ranges).toEqual(['Data!$C$4']);
    // The first of two names is the one `name` answers with.
    wb.definedNames.add('Data!$A$1', 'two');
    expect([ws.getCell('A1').name, ws.getCell('A1').names]).toEqual([
      'one',
      ['one', 'two'],
    ]);
    // One name said twice is that name once: Excel tells names apart
    // without case, so these are not two (ExcelJS would hold both).
    ws.getCell('D4').names = ['dup', 'DUP'];
    expect(ws.getCell('D4').names).toEqual(['dup']);
    // A sheet whose name needs quotes is quoted.
    wb.getWorksheet('My Sheet')!.getCell('A1').name = 'spaced';
    expect(wb.definedNames.getRanges('spaced').ranges).toEqual([
      "'My Sheet'!$A$1",
    ]);
  });

  it('puts one name on and takes one off', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Data');
    const cell = ws.getCell('A1');
    cell.addName('x');
    cell.addName('y');
    cell.removeName('x');
    expect(cell.names).toEqual(['y']);
    cell.removeAllNames();
    expect([cell.names, wb.definedNames.model]).toEqual([[], []]);
    // A merged cell is named where it stands, as in ExcelJS: the block's
    // top-left is not in the name.
    ws.mergeCells('B1:C2');
    ws.getCell('C2').name = 'block';
    expect([ws.getCell('C2').names, ws.getCell('B1').names]).toEqual([
      ['block'],
      [],
    ]);
  });

  it('takes no name it cannot put on, and keeps the ones it had', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Data');
    const cell = ws.getCell('A1');
    cell.names = ['keep'];
    // Every name is looked at before any is written, so a name Excel
    // will not take leaves the cell in the name it was in.
    expect(() => {
      cell.names = ['fine', 'A1'];
    }).toThrow(/reads as a cell reference/);
    expect(cell.names).toEqual(['keep']);
    expect(() => {
      cell.names = 'one' as never;
    }).toThrow(/must be an array/);
    // Nothing is said for a name that is not a list of ranges.
    wb.xcelljs.setName('Discount', '0.07');
    expect(() => {
      cell.names = ['Discount'];
    }).toThrow(/not a list of ranges/);
    expect(cell.names).toEqual(['keep']);
    // A name that would grow past the cell cap is turned down before
    // anything is written, like one Excel will not take.
    wb.definedNames.add('Data!$A$1:$J$25000', 'AtLimit');
    expect(() => {
      ws.getCell('Z30000').names = ['far', 'AtLimit'];
    }).toThrow(/may cover 250000 cells/);
    expect(ws.getCell('Z30000').names).toEqual([]);
    expect(() => {
      cell.names = ['keep', 'AtLimit'];
    }).not.toThrow();
    // ExcelJS writes a name called `undefined`; here both it and the
    // empty string take the names off (apps/docs/migration.md).
    cell.name = undefined;
    expect(cell.names).toEqual([]);
    cell.name = 'again';
    cell.name = '';
    expect([cell.names, wb.xcelljs.names.map((held) => held.name)]).toEqual([
      [],
      ['Discount', 'AtLimit'],
    ]);
  });
});

describe('what a cell says about where it is', () => {
  it('names its sheet, its workbook and its pinned address', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const cell = ws.getCell('B2');
    expect(cell.worksheet).toBe(ws);
    expect(cell.workbook).toBe(wb);
    expect(cell.$col$row).toBe('$B$2');
    expect(cell.fullAddress).toEqual({
      sheetName: 'S',
      address: 'B2',
      row: 2,
      col: 2,
    });
    // A covered cell speaks for itself here, as ExcelJS's does.
    ws.mergeCells('D1:E1');
    expect(ws.getCell('E1').$col$row).toBe('$E$1');
  });

  it('gives itself as one field of a CSV line', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'he said "hi", ok';
    ws.getCell('A2').value = 7;
    ws.getCell('A3').value = true;
    ws.getCell('A4').value = false;
    ws.getCell('A5').value = { error: '#DIV/0!' };
    ws.getCell('A6').value = new Date(Date.UTC(2020, 0, 2));
    ws.getCell('A7').value = { text: 'go', hyperlink: 'https://e.com' };
    ws.getCell('A8').value = { formula: 'B1' };
    ws.getCell('A9').value = { formula: 'B1', result: 5 };
    ws.getCell('A10').value = { richText: [{ text: 'a"b' }, { text: 'c' }] };
    ws.mergeCells('C1:D1');
    ws.getCell('C1').value = 'm';
    const said = (address: string): string | number =>
      ws.getCell(address).toCsvString();
    // Measured against ExcelJS 4.4.0 cell by cell (2026-12-14); a boolean
    // is a number there too.
    expect(said('A1')).toBe('"he said ""hi"", ok"');
    expect(said('A2')).toBe('7');
    expect([said('A3'), said('A4')]).toEqual([1, 0]);
    expect(said('A5')).toBe('#DIV/0!');
    expect(said('A6')).toBe('2020-01-02T00:00:00.000Z');
    expect(said('A7')).toBe('https://e.com');
    expect(said('A8')).toBe('');
    expect(said('A9')).toBe('5');
    expect(said('C1')).toBe('"m"');
    // Nothing in it, and a cell a merge covers, are empty text.
    expect([said('D1'), said('Z9')]).toEqual(['', '']);
    // A cell that carries a link goes as its address whatever it holds,
    // as ExcelJS's does and as `type` says.
    // A number with a link beside it, as a file holds one.
    ws.getCell('A12').value = 7;
    ws.core.cell('A12').hyperlink = { url: 'https://e.com/7' };
    expect(said('A12')).toBe('https://e.com/7');
  });

  it('keeps a value that holds a comma in one CSV field', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { formula: 'B1', result: 'x,y' };
    ws.getCell('A2').value = {
      text: 'go',
      hyperlink: 'https://example.com/a,b',
    };
    // ExcelJS hands both of these back as they are (4.4.0 measured,
    // 2026-12-14), so one value becomes two fields of the line.
    expect(ws.getCell('A1').toCsvString()).toBe('"x,y"');
    expect(ws.getCell('A2').toCsvString()).toBe('"https://example.com/a,b"');
    // A line built from them reads back as the two fields it was.
    const line = `${ws.getCell('A1').toCsvString()},end`;
    const read = new Workbook();
    await read.csv.read(line);
    expect(read.getWorksheet(1)!.getRow(1).values).toEqual([
      undefined,
      'x,y',
      'end',
    ]);
  });

  it('writes the day Excel keeps that no calendar has', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 60;
    ws.getCell('A1').numFmt = 'yyyy-mm-dd';
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    // Excel counts 1900-02-29, a day the year never had, and the core
    // keeps it; a JS `Date` has no such day and would say 1900-03-01.
    expect(back.getWorksheet('S')!.getCell('A1').toCsvString()).toBe(
      '1900-02-29T00:00:00.000Z',
    );
  });

  it('says more than ExcelJS does where ExcelJS loses the value', () => {
    const ws = new Workbook().addWorksheet('S');
    const said = (address: string): string | number =>
      ws.getCell(address).toCsvString();
    // ExcelJS writes `${result || ''}` and leaves everything else to the
    // result's own `toString`, so these five come out as `''`, `''`,
    // `'true'`, a local-time `Date.toString()` and `'[object Object]'`
    // (4.4.0 measured, 2026-12-14). Here each reads as the cell shows
    // it, and rich text — which throws in ExcelJS — gives its text.
    ws.getCell('A1').value = { formula: 'B1', result: 0 };
    ws.getCell('A2').value = { formula: 'B1', result: false };
    ws.getCell('A3').value = { formula: 'B1', result: true };
    ws.getCell('A4').value = {
      formula: 'B1',
      result: new Date(Date.UTC(2020, 0, 2)),
    };
    ws.getCell('A5').value = { formula: 'B1', result: { error: '#N/A' } };
    ws.getCell('A6').value = { richText: [{ text: 'a"b' }, { text: 'c' }] };
    expect(['A1', 'A2', 'A3', 'A4', 'A5', 'A6'].map(said)).toEqual([
      '0',
      'FALSE',
      'TRUE',
      '2020-01-02',
      '#N/A',
      '"a""bc"',
    ]);
  });

  it('says where it is in the types ExcelJS declares', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const cell = ws.getCell('B2');
    // Written out one by one: these are the types ExcelJS's own
    // declarations give (`readonly worksheet: Worksheet`,
    // `readonly workbook: Workbook`, `address: string`), so code
    // written against ExcelJS keeps compiling. `tsc --noEmit` reads
    // this file, which is where this test does its work.
    const sheet: Worksheet = ws.getRow(1).worksheet;
    const from: Worksheet = cell.worksheet;
    const book: Workbook = cell.workbook;
    const held: Workbook = ws.workbook;
    const address: string = cell.fullAddress.address;
    expect(sheet.getTables()).toEqual([]);
    expect([from.name, book === wb, held === wb, address]).toEqual([
      'S',
      true,
      true,
      'B2',
    ]);
  });

  it('names the sheet of the file while a reader is streaming', async () => {
    const made = new Workbook();
    for (const name of ['One', 'Two']) {
      const sheet = made.addWorksheet(name);
      sheet.getCell('A1').value = name;
    }
    const bytes = new Uint8Array(
      (await made.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const seen: [string, number, string[]][] = [];
    for await (const sheet of new WorkbookReader(bytes, {
      worksheets: 'emit',
    }))
      for await (const row of sheet) {
        const cell = row.getCell(1);
        seen.push([
          cell.worksheet.name,
          cell.worksheet.id,
          cell.workbook.worksheets.map((one) => one.name),
        ]);
      }
    // The rows of a read wait in a buffer sheet too, and it carries the
    // name and the **id of the sheet the file names** — the buffer
    // workbook hands its own ids out in reading order, which a file's
    // ids need not follow. ExcelJS gives the sheet reader and the
    // workbook reader (4.4.0 measured, 2026-12-14).
    expect(seen).toEqual([
      ['One', 1, ['One']],
      ['Two', 2, ['One', 'Two']],
    ]);
  });

  it('carries the id of the file even where the ids have gaps', async () => {
    const made = new Workbook();
    for (const name of ['One', 'Mid', 'Three'])
      made.addWorksheet(name).getCell('A1').value = name;
    made.removeWorksheet(made.getWorksheet('Mid')!.id);
    const bytes = new Uint8Array(
      (await made.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const seen: [number, number, string | undefined][] = [];
    for await (const sheet of new WorkbookReader(bytes, {
      worksheets: 'emit',
    }))
      for await (const row of sheet) {
        const cell = row.getCell(1);
        // The sheet is the one the file names, and the workbook finds it
        // under that id — the buffer's own second sheet is its second.
        seen.push([
          sheet.id,
          cell.worksheet.id,
          cell.workbook.getWorksheet(cell.worksheet.id)?.name,
        ]);
      }
    expect(seen).toEqual([
      [1, 1, 'One'],
      [3, 3, 'Three'],
    ]);
  });

  it('turns down what belongs to the reader, not the buffer', async () => {
    const made = new Workbook();
    made.addWorksheet('S').getCell('A1').value = 'x';
    const bytes = new Uint8Array(
      (await made.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    for await (const sheet of new WorkbookReader(bytes, {
      worksheets: 'emit',
    }))
      for await (const row of sheet) {
        const book = row.getCell(1).workbook;
        expect(() => book.addWorksheet('X')).toThrow(
          /streaming read has in hand, not the file.*WorkbookReader/,
        );
        await expect(book.xlsx.writeBuffer()).rejects.toThrow(/not the file/);
      }
  });

  it('turns down what belongs to the writer, not the buffer', async () => {
    const chunks: Uint8Array[] = [];
    const wb = new WorkbookWriter({
      stream: {
        write(chunk: Uint8Array) {
          chunks.push(chunk);
          return true;
        },
        end() {},
      },
    });
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getRow(1).commit();
    // What a sheet says before its rows is already written by now, and
    // the writer turns it down on its own sheet; reaching the buffer
    // through a cell must not be a way round that.
    const buffer = ws.getCell('A2').worksheet;
    expect(() => {
      buffer.views = [{ state: 'frozen', ySplit: 1 }];
    }).toThrow(/views is written before its rows/);
    expect(() => {
      buffer.pageSetup = { fitToPage: true };
    }).toThrow(/page setup is written before its rows/);
    expect(() => {
      buffer.headerFooter = { oddHeader: 'h' };
    }).toThrow(/header and footer is written before its rows/);
    // The workbook a cell names holds the rows in hand, not the file.
    const book = ws.getCell('A2').workbook;
    expect(() => book.addWorksheet('X')).toThrow(/not the file/);
    expect(() => book.removeWorksheet(1)).toThrow(/not the file/);
    await expect(book.xlsx.writeBuffer()).rejects.toThrow(/not the file/);
    await expect(book.xlsx.load(new Uint8Array())).rejects.toThrow(
      /not the file/,
    );
    await expect(book.csv.read('a,b')).rejects.toThrow(/not the file/);
    await expect(book.csv.writeBuffer()).rejects.toThrow(/not the file/);
    await wb.commit();
    expect(chunks.length).toBeGreaterThan(0);
  });

  it('names the sheet of the file while a writer is streaming', async () => {
    const chunks: Uint8Array[] = [];
    const wb = new WorkbookWriter({
      stream: {
        write(chunk: Uint8Array) {
          chunks.push(chunk);
          return true;
        },
        end() {},
      },
    });
    wb.addWorksheet('First');
    const ws = wb.addWorksheet('S');
    const cell = ws.getCell('A1');
    cell.value = 'x';
    // The rows wait in a buffer sheet, and that is the sheet a cell of
    // them names: same name, same id, and a workbook holding the
    // writer's sheets. ExcelJS gives the writer and its own sheet here
    // (4.4.0 measured, 2026-12-14, apps/docs/migration.md).
    expect(cell.worksheet.name).toBe('S');
    expect(cell.worksheet.id).toBe(ws.id);
    expect(cell.workbook.worksheets.map((sheet) => sheet.name)).toEqual([
      'First',
      'S',
    ]);
    expect(ws.getRow(1).worksheet.name).toBe('S');
    await wb.commit();
    expect(chunks.length).toBeGreaterThan(0);
  });
});
