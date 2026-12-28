import { describe, expect, it } from 'vitest';

import { formatRange, parseRange } from '../model/address';
import { NS_MAIN, NS_RELATIONSHIPS, Spelling } from './namespace';
import { RelationshipIds } from './relationship-ids';
import {
  SheetTables,
  TABLE_RELATIONSHIP,
  checkColumnNames,
  checkTableName,
  dropColumnReferences,
  filterButtons,
  mentionsOwnTable,
  mentionsTable,
  parseTable,
  renameColumnReferences,
  renameTableReferences,
  serializeTable,
} from './tables';

const r = (text: string) => parseRange(text)!;

const PART = (attributes: string, body = '') =>
  `<table xmlns="${NS_MAIN}" ${attributes}>${body}</table>`;

const STYLE: Parameters<typeof serializeTable>[0]['style'] = {
  name: 'TableStyleMedium2',
  showFirstColumn: false,
  showLastColumn: true,
  showRowStripes: true,
  showColumnStripes: false,
};

describe('table parts', () => {
  it('reads and writes what the columns put in the totals row', () => {
    const table = parseTable(
      PART(
        'id="1" name="T" displayName="T" ref="A1:D5" totalsRowCount="1"',
        '<autoFilter ref="A1:D4"/><tableColumns count="4">' +
          '<tableColumn id="1" name="a" totalsRowLabel="Total"/>' +
          '<tableColumn id="2" name="b" totalsRowFunction="sum"/>' +
          '<tableColumn id="3" name="c" totalsRowFunction="custom">' +
          '<totalsRowFormula>SUBTOTAL(109,T[b])*2</totalsRowFormula></tableColumn>' +
          // "none" and a function xcelljs does not know say nothing.
          '<tableColumn id="4" name="d" totalsRowFunction="none"/></tableColumns>',
      ),
    );
    expect(table!.totals).toEqual([
      { label: 'Total' },
      { function: 'sum' },
      { function: 'custom', formula: 'SUBTOTAL(109,T[b])*2' },
      undefined,
    ]);
    const written = serializeTable({ ...table!, id: 1 });
    expect(written).toContain(
      'ref="A1:D5" headerRowCount="1" totalsRowCount="1"',
    );
    expect(written).toContain('<autoFilter ref="A1:D4"/>');
    expect(written).toContain('name="a" totalsRowLabel="Total"/>');
    expect(written).toContain(
      '<tableColumn id="3" name="c" totalsRowFunction="custom">' +
        '<totalsRowFormula>SUBTOTAL(109,T[b])*2</totalsRowFormula></tableColumn>',
    );
    expect(parseTable(written)!.totals).toEqual(table!.totals);
    // A table the totals row has been hidden on keeps what its columns
    // total, so showing it again brings them back.
    expect(serializeTable({ ...table!, id: 1, totalsRow: false })).toContain(
      '<tableColumn id="1" name="a" totalsRowLabel="Total"/>',
    );
    const { totals: _totals, ...bare } = table!;
    expect(serializeTable({ ...bare, id: 1, totalsRow: false })).toContain(
      '<tableColumn id="1" name="a"/>',
    );
    const unknown = parseTable(
      PART(
        'id="1" name="T" displayName="T" ref="A1:B3"',
        '<tableColumns count="2"><tableColumn id="1" name="a" totalsRowFunction="median"/>' +
          '<tableColumn id="2" name="b"/></tableColumns>',
      ),
    );
    expect(unknown!.totals).toBeUndefined();
  });

  it('reads a table part', () => {
    const table = parseTable(
      PART(
        'id="3" name="T_old" displayName="Sales" ref="A1:C5" totalsRowCount="1"',
        '<autoFilter ref="A1:C4"/><tableColumns count="3"><tableColumn id="1" name="Region"/>' +
          '<tableColumn id="2" name="Q&amp;A"/><x:tableColumn xmlns:x="urn:other" name="no"/><tableColumn id="3"/></tableColumns>' +
          '<tableStyleInfo name="TableStyleLight1" showFirstColumn="1" showLastColumn="0" showRowStripes="true" showColumnStripes="0"/><extLst/>',
      ),
    );
    expect(table).toEqual({
      id: 3,
      name: 'Sales',
      nameAttribute: 'T_old',
      ref: r('A1:C5'),
      columns: ['Region', 'Q&A', ''],
      headerRow: true,
      totalsRow: true,
      autoFilter: true,
      style: {
        name: 'TableStyleLight1',
        showFirstColumn: true,
        showLastColumn: false,
        showRowStripes: true,
        showColumnStripes: false,
      },
    });
  });

  it('reads a prefixed part, and one without a header row or style', () => {
    expect(
      parseTable(
        `<x:table xmlns:x="${NS_MAIN}" id="1" name="T" ref="B2:B3" headerRowCount="0"><x:tableColumns><x:tableColumn name="c"/></x:tableColumns></x:table>`,
      ),
    ).toEqual({
      id: 1,
      name: 'T',
      ref: r('B2:B3'),
      columns: ['c'],
      headerRow: false,
      totalsRow: false,
      autoFilter: false,
      style: undefined,
    });
  });

  it('leaves out parts it cannot model', () => {
    expect(parseTable('<table')).toBeUndefined();
    expect(parseTable('<table xmlns="urn:other"/>')).toBeUndefined();
    expect(parseTable(`<worksheet xmlns="${NS_MAIN}"/>`)).toBeUndefined();
    expect(parseTable(PART('name="T"'))).toBeUndefined();
    expect(parseTable(PART('ref="A1:B2"'))).toBeUndefined();
  });

  it('writes a part as Excel does', () => {
    const table = {
      id: 2,
      name: 'Q&A',
      ref: r('A1:B3'),
      columns: ['a', 'b<c'],
      headerRow: true,
      totalsRow: false,
      autoFilter: true,
      style: STYLE,
    };
    const xml = serializeTable(table);
    expect(xml).toContain(
      'id="2" name="Q&amp;A" displayName="Q&amp;A" ref="A1:B3" headerRowCount="1" totalsRowShown="0">' +
        '<autoFilter ref="A1:B3"/>' +
        '<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b&lt;c"/></tableColumns>' +
        '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="1" showRowStripes="1" showColumnStripes="0"/></table>',
    );
    expect(parseTable(xml)).toEqual(table);
    const bare = serializeTable({
      ...table,
      headerRow: false,
      style: { ...STYLE, name: undefined },
    });
    expect(bare).toContain(
      'headerRowCount="0" totalsRowShown="0"><tableColumns',
    );
    expect(bare).toContain('<tableStyleInfo showFirstColumn="0"');
    // `headerRowCount` is written even where ECMA-376 would read a
    // missing one as 1: ExcelJS 4.4.0 reads a table without it as having
    // no header row, and a table of ours came back from it that way
    // (measured 2026-11-27). Excel reads both spellings.
    expect(xml).toContain('headerRowCount="1"');
    expect(serializeTable({ ...table, style: undefined })).not.toContain(
      'tableStyleInfo',
    );
  });
});

describe('names', () => {
  it.each([
    'Sales',
    '_x',
    '\\a.b_1',
    '매출표',
    'ABCD1',
    'R1C1x',
    'a'.repeat(255),
  ])('accepts %s', (name) => {
    expect(() => checkTableName(name)).not.toThrow();
  });

  it.each([
    [42, TypeError],
    ['', /1–255/],
    ['a'.repeat(256), /1–255/],
    ['1abc', /must start/],
    ['a b', /must start/],
    ['a-b', /must start/],
    ['A1', /cell reference/],
    ['xfd1048576', /cell reference/],
    ['R1C1', /cell reference/],
    ['rc', /cell reference/],
    ['R', /cell reference/],
    ['c', /cell reference/],
    ['_xlnm.Print_Area', /reserved/],
  ])('refuses %s', (name, error) => {
    expect(() => checkTableName(name)).toThrow(error as never);
  });

  it('checks column names', () => {
    expect(() => checkColumnNames(['a', 'B', '매출'])).not.toThrow();
    expect(() => checkColumnNames([1 as never])).toThrow(TypeError);
    expect(() => checkColumnNames([' '])).toThrow(/not only spaces/);
    expect(() => checkColumnNames(['a'.repeat(256)])).toThrow(/1–255/);
    expect(() => checkColumnNames(['a\nb'])).toThrow(/line break/);
    expect(() => checkColumnNames(['￾'])).toThrow();
    expect(() => checkColumnNames(['Name', 'name'])).toThrow(/used twice/);
  });
});

describe('references to a table', () => {
  it.each([
    ['SUM(Sales[Q1])', true],
    ['sales[#All]', true],
    ["'My Sheet'!Sales[[#This Row],[Q1]]", true],
    ['1+SALES[Q1]', true],
    ['XSales[Q1]', false],
    ['a.Sales[Q1]', false],
    ['_Sales[Q1]', false],
    ['매Sales[Q1]', false],
    ['Sales2[Q1]', false],
    // The name alone refers to the table's data.
    ['Sales [Q1]', true],
    ['SUM(Sales)', true],
    ['ROWS(sales)', true],
    ['Sales', true],
    // A sheet, a function, a longer name.
    ['Sales!A1', false],
    ["'Sales'!A1", false],
    ['SALES(1)', false],
    ['Sales.x', false],
    ['Sales_2', false],
    // A column of another table named like it.
    ['SUM(Other[Sales])', false],
    ["Other[[#This Row],[Sales]]+Other['[Sales']]", false],
    ['Other[a]+Sales[b]', true],
    ['x]+Sales', true],
    // Brackets in strings and quoted sheet names are text.
    ['"["&SUM(Sales[a])', true],
    ['"a""["&Sales', true],
    ["'[x]'!A1+Sales", true],
    ["'it''s ['!A1+Sales", true],
    ['"Sales"', true],
    ['"unclosed [', false],
  ])('%s → %s', (formula, expected) => {
    expect(mentionsTable(formula, 'Sales')).toBe(expected);
  });

  it.each([
    // Named columns: the whole reference goes, as Excel shows it.
    ['SUM(T[b])', 'SUM(#REF!)'],
    ['SUM(t[B])+1', 'SUM(#REF!)+1'],
    ['T[[#This Row],[b]]*2', '#REF!*2'],
    ['T[[#This Row], [b]]', '#REF!'],
    ['T[@b]+T[@[b]]', '#REF!+#REF!'],
    ['Alias[b]', '#REF!'],
    // A range loses an end, not a column inside it.
    ['SUM(T[[a]:[b]])', 'SUM(#REF!)'],
    ['SUM(T[[a]:[c]])', 'SUM(T[[a]:[c]])'],
    ['T[[#Headers],[a]:[c]]', 'T[[#Headers],[a]:[c]]'],
    // Escaped characters in column names.
    ["T['[x']]", '#REF!'],
    ["T[[#Data],['#y]]", '#REF!'],
    // Other columns, tables and special items stay; so does text.
    ['T[a]+T[#All]+T+U[b]+XT[b]', 'T[a]+T[#All]+T+U[b]+XT[b]'],
    ['"T[b]"&\'T[b]\'!A1', '"T[b]"&\'T[b]\'!A1'],
    ['"a""T[b]"&T[b]', '"a""T[b]"&#REF!'],
    // Without a table name: only in the table's own formulas.
    ['[b]*2', '[b]*2'],
    // A table in another workbook.
    ['[1]!T[b]+T[b]', '[1]!T[b]+#REF!'],
    ['SUM([1]!T[b])+[1]Sheet1!A1', 'SUM([1]!T[b])+[1]Sheet1!A1'],
    // The grammar's spaces sit around a bracketed item; a bare item's
    // own spaces are part of the name, in brackets or not (Excel read
    // `T[ b ]` and `T[[ b ]]` as the column ` b `, measured 2026-11-22).
    ['SUM(T[ [b] ])', 'SUM(#REF!)'],
    ['T[ b ]+T[[ b ]]', 'T[ b ]+T[[ b ]]'],
    ['T[ [#This Row], [b] ]+T[@ [b] ]', '#REF!+#REF!'],
    ['T[[a] : [b]]', '#REF!'],
    // A plain name is the name: `b ` is another column.
    ['T[b ]+T[ b]', 'T[b ]+T[ b]'],
    // Only U+0020 is a grammar space: `b` + NBSP is another column.
    [
      'SUM(T[[b\u00A0]])+T[ [b\u00A0] ]+T[@b\u00A0]',
      'SUM(T[[b\u00A0]])+T[ [b\u00A0] ]+T[@b\u00A0]',
    ],
    // An unclosed bracket is left as it is.
    ['SUM(T[b', 'SUM(T[b'],
  ])('%s → %s', (formula, expected) => {
    const cut = {
      table: model('T', 'A1:C3'),
      names: ['t', 'alias'],
      columns: new Set(['b', '[x]', '#y']),
    };
    expect(dropColumnReferences(formula, [cut])).toBe(expected);
  });

  it('drops references without a table name in the table’s own formulas', () => {
    const cut = {
      table: model('T', 'A1:C3'),
      names: ['t'],
      columns: new Set(['b']),
    };
    expect(dropColumnReferences('SUBTOTAL(109,[b])*2', [cut], cut)).toBe(
      'SUBTOTAL(109,#REF!)*2',
    );
    expect(dropColumnReferences('[@b]+[a]+[@[b]]', [cut], cut)).toBe(
      '#REF!+[a]+#REF!',
    );
    expect(dropColumnReferences('[@]+[]', [cut], cut)).toBe('[@]+[]');
    // The row marker is no part of a name, in either spelling.
    expect(dropColumnReferences('t[@[b]]+t[[@b]]', [cut], cut)).toBe(
      '#REF!+#REF!',
    );
    // A workbook index is not a column, even one named like it.
    const one = { ...cut, columns: new Set(['1']) };
    expect(dropColumnReferences('SUM([1]!U[b])+[1]', [one], one)).toBe(
      'SUM([1]!U[b])+#REF!',
    );
  });

  it('renames a table where formulas name it, and nowhere else', () => {
    const cases: [string, string][] = [
      ['SUM(Sales[a])', 'SUM(Sales3[a])'],
      [
        'sales[[#This Row],[a]]+SUM(Sales)',
        'Sales3[[#This Row],[a]]+SUM(Sales3)',
      ],
      ['"Sales"&Other[Sales]', '"Sales"&Other[Sales]'],
      ["'Sales'!A1+Sales.x[a]", "'Sales'!A1+Sales.x[a]"],
      ['[1]!Sales[a]+Sales[b]', '[1]!Sales[a]+Sales3[b]'],
      ["Sales['[x']]+Sales[[a]:[b]]", "Sales3['[x']]+Sales3[[a]:[b]]"],
      ['SalesX[a]+XSales[a]+Sales(1)', 'SalesX[a]+XSales[a]+Sales(1)'],
      ['"unclosed Sales', '"unclosed Sales'],
      ["Sales['", "Sales3['"],
      // The sheets of a 3-D reference are not the table, at either end.
      [
        'SUM(Sales:Other!A1)+Other:Sales!A1',
        'SUM(Sales:Other!A1)+Other:Sales!A1',
      ],
      ["SUM('Sales:Other'!A1)", "SUM('Sales:Other'!A1)"],
    ];
    for (const [formula, expected] of cases)
      expect(renameTableReferences(formula, 'Sales', 'Sales3')).toBe(expected);
    expect(renameTableReferences('a.b[x]+axb[x]', 'a.b', 'c')).toBe(
      'c[x]+axb[x]',
    );
    // An error constant spells names a table may be called: `DIV` and
    // `NAME`, and `N` and `A` in `#N/A`. None of them is the table.
    expect(renameTableReferences('IFERROR(#DIV/0!,DIV[a])', 'DIV', 'R')).toBe(
      'IFERROR(#DIV/0!,R[a])',
    );
    expect(renameTableReferences('ISERR(#NAME?)', 'NAME', 'R')).toBe(
      'ISERR(#NAME?)',
    );
    expect(renameTableReferences('ISNA(#N/A)+A[x]', 'A', 'R')).toBe(
      'ISNA(#N/A)+R[x]',
    );
    expect(renameTableReferences('#REF!+REF[a]', 'REF', 'R')).toBe(
      '#REF!+R[a]',
    );
    expect(mentionsTable('ISNA(#N/A)', 'A')).toBe(false);
    expect(mentionsTable('IFERROR(#DIV/0!,DIV[a])', 'DIV')).toBe(true);
  });

  it('renames a column where a reference names it, and nowhere else', () => {
    const cases: [string, string][] = [
      ['SUM(Sales[a])', 'SUM(Sales[qty])'],
      // A space at either end is part of the name: another column.
      ['SUM(sales[ a ])', 'SUM(sales[ a ])'],
      ['SUM(sales[ [a] ])', 'SUM(sales[ [qty] ])'],
      ['SUM(Sales[[#Totals],[a]])', 'SUM(Sales[[#Totals],[qty]])'],
      ['SUM(Sales[[a]:[b]])', 'SUM(Sales[[qty]:[b]])'],
      ['SUM(Sales[[b]:[a]])', 'SUM(Sales[[b]:[qty]])'],
      // The row marker is no part of the name, in either spelling.
      ['Sales[@a]', 'Sales[@qty]'],
      ['Sales[@[a]]', 'Sales[@[qty]]'],
      ['Sales[[@a]]', 'Sales[[@qty]]'],
      ['SUM(Other[a])', 'SUM(Other[a])'],
      ['SUM([1]!Sales[a])', 'SUM([1]!Sales[a])'],
      ['"Sales[a]"', '"Sales[a]"'],
      ['SUM(Sales[b])', 'SUM(Sales[b])'],
      ['SUM(Sales[#All])', 'SUM(Sales[#All])'],
      ["SUM('Sales'!A1)", "SUM('Sales'!A1)"],
      ['[a]', '[a]'],
      ['Sales[a', 'Sales[a'],
    ];
    for (const [formula, expected] of cases)
      expect(renameColumnReferences(formula, ['sales'], 'a', 'qty')).toBe(
        expected,
      );
    // Without a table name, inside the table's own formulas.
    expect(
      renameColumnReferences('[a]+[@a]+[b]', ['sales'], 'a', 'qty', true),
    ).toBe('[qty]+[@qty]+[b]');
    // The new name is escaped as Excel escapes one, and a name with a
    // space at either end takes brackets of its own.
    expect(renameColumnReferences('Sales[a]', ['sales'], 'a', 'q]x')).toBe(
      "Sales[q']x]",
    );
    expect(renameColumnReferences('Sales[a]', ['sales'], 'a', ' q ')).toBe(
      'Sales[[ q ]]',
    );
    // An escaped name is read unescaped.
    expect(renameColumnReferences("Sales['#a]", ['sales'], '#a', 'q')).toBe(
      'Sales[q]',
    );
  });

  it('tells references read from the table they are in', () => {
    for (const formula of [
      '[@a]+1',
      'SUM([a])',
      '[[#This Row],[a]]',
      'A1+[@[b c]]',
    ])
      expect(mentionsOwnTable(formula)).toBe(true);
    for (const formula of [
      'T[@a]',
      'SUM(T[a])',
      '[1]!T[a]',
      '[1]Sheet1!A1',
      '"[a]"',
      'IF(B3>0,"[]","")',
      'IF(B3>0,"a""[]","")',
      "'[]'!A1",
      "[1]'Sheet 1'!A1",
      "'[x]'!A1",
      'A1',
    ])
      expect(mentionsOwnTable(formula)).toBe(false);
  });

  it('matches names with dots and backslashes literally', () => {
    expect(mentionsTable('a.b[x]', 'a.b')).toBe(true);
    expect(mentionsTable('axb[x]', 'a.b')).toBe(false);
    expect(mentionsTable('\\t[x]', '\\t')).toBe(true);
  });
});

const NS = Spelling.DEFAULT;
const source = (id: string, n: number, attributes: string) => ({
  relationshipId: id,
  partName: `/xl/tables/table${n}.xml`,
  text: PART(
    attributes,
    '<tableColumns count="2"><tableColumn name="a"/><tableColumn name="b"/></tableColumns>',
  ),
});
const model = (name: string, ref: string, headerRow = true) => ({
  id: 9,
  name,
  ref: r(ref),
  columns: ['a', 'b'],
  headerRow,
  totalsRow: false,
  autoFilter: headerRow,
  style: undefined,
});

describe('a sheet’s tables', () => {
  it('reads <tableParts> and keeps what it cannot model', () => {
    const tables = new SheetTables(
      '<tableParts count="3"><tablePart r:id="rId2"/><tablePart r:id="rId9"/><tablePart/><z:other xmlns:z="urn:z"/></tableParts>',
      NS,
      [source('rId2', 1, 'id="1" name="T1" ref="A1:B3"')],
      new RelationshipIds(['rId1', 'rId2']),
    );
    expect(tables.size).toBe(3);
    expect(tables.list().map((t) => t.name)).toEqual(['T1']);
    expect(tables.find('t1')?.name).toBe('T1');
    expect(tables.find('none')).toBeUndefined();
    expect(tables.partNames()).toEqual(['/xl/tables/table1.xml']);
    expect(tables.headerAt(1, 2)).toBe('b');
    expect(tables.headerAt(2, 2)).toBeUndefined();
    expect(tables.headerAt(1, 3)).toBeUndefined();
    expect(tables.overlapping(r('B3:C4'))?.name).toBe('T1');
    expect(tables.overlapping(r('C1'))).toBeUndefined();
    expect(tables.isModified).toBe(false);
  });

  it('adds and removes tables with their parts and relationships', () => {
    const tables = new SheetTables(
      undefined,
      NS,
      [],
      new RelationshipIds(['rId1']),
    );
    expect(tables.headerAt(1, 1)).toBeUndefined();
    tables.add(
      model('A', 'A1:B3'),
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    tables.add(
      model('B', 'D5:E6', false),
      '/xl/tables/table2.xml',
      '../tables/table2.xml',
    );
    expect(tables.headerAt(5, 4)).toBeUndefined(); // no header row
    expect(() =>
      tables.add(model('C', 'B3:D4'), '/xl/tables/table3.xml', 'x'),
    ).toThrow(/overlaps table "A" \(A1:B3\)/);
    expect(tables.isModified).toBe(true);
    expect(tables.body()).toBe(
      '<tablePart r:id="rId2"/><tablePart r:id="rId3"/>',
    );
    expect(tables.relationshipChanges()).toEqual({
      added: [
        {
          id: 'rId2',
          type: TABLE_RELATIONSHIP,
          target: '../tables/table1.xml',
        },
        {
          id: 'rId3',
          type: TABLE_RELATIONSHIP,
          target: '../tables/table2.xml',
        },
      ],
      removed: new Set(),
    });
    expect(tables.partChanges().written.map(([name]) => name)).toEqual([
      '/xl/tables/table1.xml',
      '/xl/tables/table2.xml',
    ]);
    expect(tables.remove('a')?.name).toBe('A');
    expect(tables.remove('a')).toBeUndefined();
    expect(tables.relationshipChanges()).toEqual({
      added: [
        {
          id: 'rId3',
          type: TABLE_RELATIONSHIP,
          target: '../tables/table2.xml',
        },
      ],
      removed: new Set(['rId2']),
    });
    expect(tables.partChanges()).toEqual({
      written: [['/xl/tables/table2.xml', expect.any(String)]],
      removed: ['/xl/tables/table1.xml'],
    });
    // Adding a part again takes it off the removal list.
    tables.add(
      model('A', 'A1:B3'),
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    expect(tables.partChanges().removed).toEqual([]);
    expect(tables.size).toBe(2);
  });

  it('keeps original elements and parts beside new ones', () => {
    const tables = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      NS,
      [source('rId1', 1, 'id="1" name="T1" ref="A1:B3"')],
      new RelationshipIds(['rId1']),
    );
    tables.add(model('N', 'D1:E3'), '/xl/tables/table2.xml', 't');
    expect(tables.body()).toBe(
      '<tablePart r:id="rId1"/><tablePart r:id="rId2"/>',
    );
    expect(tables.partChanges().written.map(([name]) => name)).toEqual([
      '/xl/tables/table2.xml',
    ]);
  });

  it('removes a table read from the file', () => {
    const tables = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      NS,
      [source('rId1', 4, 'id="1" name="T1" ref="A1:B3"')],
      new RelationshipIds(['rId1']),
    );
    tables.remove('T1');
    expect(tables.size).toBe(0);
    expect(tables.relationshipChanges().removed).toEqual(new Set(['rId1']));
    expect(tables.partChanges().removed).toEqual(['/xl/tables/table4.xml']);
  });

  it('refuses to drop elements it does not model with the last table', () => {
    const tables = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId1"/><z:other xmlns:z="urn:z"/></tableParts>',
      NS,
      [source('rId1', 1, 'id="1" name="T1" ref="A1:B3"')],
      new RelationshipIds(['rId1']),
    );
    expect(() => tables.remove('T1')).toThrow(/last one/);
  });

  it('writes new elements with the bindings in effect', () => {
    const ns = new Spelling('x', false, undefined, new Map([['x', NS_MAIN]]));
    const tables = new SheetTables(
      `<x:tableParts xmlns:rel="${NS_RELATIONSHIPS}" count="0"/>`,
      ns,
      [],
      new RelationshipIds(),
    );
    tables.add(model('A', 'A1:B3'), '/xl/tables/table1.xml', 't');
    expect(tables.body()).toBe('<x:tablePart rel:id="rId1"/>');
  });
});

const cols2 = (at: number, count: number) =>
  ({ axis: 'col', at, count }) as const;

describe('following row edits', () => {
  const scope = { sheet: 'S', own: true, order: ['S', 'T'] };
  const other = { ...scope, own: false };
  const ins = (at: number, count = 1) => ({ axis: 'row', at, count }) as const;
  const del = (at: number, count = 1) =>
    ({ axis: 'row', at, count: -count }) as const;
  const sheet = (
    ...parts: { relationshipId: string; partName: string; text: string }[]
  ) =>
    new SheetTables(
      `<tableParts count="${parts.length}">${parts.map((p) => `<tablePart r:id="${p.relationshipId}"/>`).join('')}</tableParts>`,
      NS,
      parts,
      new RelationshipIds(parts.map((p) => p.relationshipId)),
    );
  const part = (id: string, n: number, attributes: string, body: string) => ({
    relationshipId: id,
    partName: `/xl/tables/table${n}.xml`,
    text: PART(attributes, body),
  });

  it('moves a read part, rewriting its range, filter, sort and formulas', () => {
    const tables = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="A2:B6" xmlns:xr="urn:xr" xr:uid="{U}"',
        '<autoFilter ref="A2:B6"/><sortState ref="A3:B6"><sortCondition ref="B3:B6"/></sortState>' +
          '<tableColumns count="2"><tableColumn id="1" name="a"><calculatedColumnFormula>T[[#This Row],[b]]*2</calculatedColumnFormula></tableColumn><tableColumn id="2" name="b"><calculatedColumnFormula>$D$9+A3</calculatedColumnFormula></tableColumn></tableColumns>',
      ),
    );
    expect(tables.planShift(ins(4, 2), scope)).toEqual({
      removed: [],
      cut: [],
    });
    tables.shift(ins(4, 2), scope);
    expect(tables.isModified).toBe(true);
    expect(tables.list()[0]!.ref).toEqual(r('A2:B8'));
    const [[name, text]] = tables.partChanges().written as [[string, string]];
    expect(name).toBe('/xl/tables/table1.xml');
    expect(text).toBe(
      PART(
        'id="1" name="T" ref="A2:B8" xmlns:xr="urn:xr" xr:uid="{U}"',
        '<autoFilter ref="A2:B8"/><sortState ref="A3:B8"><sortCondition ref="B3:B8"/></sortState>' +
          '<tableColumns count="2"><tableColumn id="1" name="a"><calculatedColumnFormula>T[[#This Row],[b]]*2</calculatedColumnFormula></tableColumn><tableColumn id="2" name="b"><calculatedColumnFormula>$D$11+A3</calculatedColumnFormula></tableColumn></tableColumns>',
      ),
    );
    // Again: rewritten from the part as read, with every edit so far.
    tables.shift(del(3, 2), scope);
    expect(tables.partChanges().written[0]![1]).toContain(
      'ref="A2:B6" xmlns:xr="urn:xr" xr:uid="{U}"><autoFilter ref="A2:B6"/><sortState ref="A3:B6"><sortCondition ref="B3:B6"/></sortState>',
    );
    // A calculated column reads its own row: the new first data row (was
    // row 5) reads A3 again.
    expect(tables.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>$D$9+A3</calculatedColumnFormula>',
    );
  });

  it('moves or removes tables whole on column edits', () => {
    const cols = (at: number, count: number) =>
      ({ axis: 'col', at, count }) as const;
    const read = () =>
      sheet(
        part(
          'rId1',
          1,
          'id="1" name="T" ref="C2:D5"',
          '<autoFilter ref="C2:D5"><filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn></autoFilter>' +
            '<tableColumns count="2"><tableColumn id="1" name="a"><calculatedColumnFormula>B3*2+$A$1</calculatedColumnFormula></tableColumn><tableColumn id="2" name="b"/></tableColumns>',
        ),
      );
    // Inserted left of it: it moves whole, its formula reading the same
    // cells, its filter columns numbered from its own left column.
    const moved = read();
    expect(moved.planShift(cols(1, 2), scope)).toEqual({
      removed: [],
      cut: [],
    });
    moved.shift(cols(1, 2), scope);
    expect(moved.list()[0]!.ref).toEqual(r('E2:F5'));
    expect(moved.partChanges().written[0]![1]).toBe(
      PART(
        'id="1" name="T" ref="E2:F5"',
        '<autoFilter ref="E2:F5"><filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn></autoFilter>' +
          '<tableColumns count="2"><tableColumn id="1" name="a"><calculatedColumnFormula>D3*2+$C$1</calculatedColumnFormula></tableColumn><tableColumn id="2" name="b"/></tableColumns>',
      ),
    );
    // Deleted left of it: it moves back; right of it: nothing.
    const back = read();
    back.shift(cols(1, -1), scope);
    expect(back.list()[0]!.ref).toEqual(r('B2:C5'));
    const right = read();
    expect(right.planShift(cols(5, 3), scope)).toEqual({
      removed: [],
      cut: [],
    });
    right.shift(cols(5, 3), scope);
    expect(right.isModified).toBe(false);
    // Every column deleted: it goes.
    expect(
      read()
        .planShift(cols(2, -4), scope)
        .removed.map((t) => t.name),
    ).toEqual(['T']);
    expect(read().planShift(cols(1, 16_381), scope).reason).toMatch(
      /push table "T" past the sheet's last column/,
    );
  });

  it('adds and removes table columns on column edits inside a table', () => {
    const cols = (at: number, count: number) =>
      ({ axis: 'col', at, count }) as const;
    const body = (columns: string) =>
      '<autoFilter ref="B2:E5"><filterColumn colId="2"><filters><filter val="x"/></filters></filterColumn></autoFilter>' +
      `<tableColumns count="4">${columns}</tableColumns><tableStyleInfo name="TableStyleMedium2"/>`;
    const COLUMNS =
      '<tableColumn id="1" name="a" totalsRowLabel="Total"/>' +
      '<tableColumn id="2" name="Column1" totalsRowFunction="sum" xr3:uid="{B}"/>' +
      '<tableColumn id="7" name="c"/>' +
      '<tableColumn id="4" name="d"><calculatedColumnFormula>T[[#This Row],[a]]*2+F3</calculatedColumnFormula></tableColumn>';
    const read = () =>
      sheet(
        part(
          'rId1',
          1,
          'id="1" name="T" ref="B2:E6" totalsRowCount="1" xmlns:xr3="urn:xr3"',
          body(COLUMNS),
        ),
      );
    // Inserted inside: new columns named after the free Column<n>, with
    // ids after the highest; the others keep their markup.
    const grown = read();
    expect(grown.planShift(cols(3, 2), scope)).toEqual({
      removed: [],
      cut: [],
    });
    expect(grown.shift(cols(3, 2), scope)).toEqual([
      { row: 2, col: 3, name: 'Column2' },
      { row: 2, col: 4, name: 'Column3' },
    ]);
    expect(grown.list()[0]).toMatchObject({
      ref: r('B2:G6'),
      columns: ['a', 'Column2', 'Column3', 'Column1', 'c', 'd'],
    });
    expect(grown.partChanges().written[0]![1]).toBe(
      PART(
        'id="1" name="T" ref="B2:G6" totalsRowCount="1" xmlns:xr3="urn:xr3"',
        '<autoFilter ref="B2:G5"><filterColumn colId="4"><filters><filter val="x"/></filters></filterColumn></autoFilter>' +
          '<tableColumns count="6"><tableColumn id="1" name="a" totalsRowLabel="Total"/>' +
          '<tableColumn id="8" name="Column2"/><tableColumn id="9" name="Column3"/>' +
          '<tableColumn id="2" name="Column1" totalsRowFunction="sum" xr3:uid="{B}"/>' +
          '<tableColumn id="7" name="c"/>' +
          '<tableColumn id="4" name="d"><calculatedColumnFormula>T[[#This Row],[a]]*2+H3</calculatedColumnFormula></tableColumn>' +
          '</tableColumns><tableStyleInfo name="TableStyleMedium2"/>',
      ),
    );
    // Read again after the change: the next edit finds its columns.
    grown.shift(cols(1, 1), scope);
    expect(grown.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>T[[#This Row],[a]]*2+I3</calculatedColumnFormula>',
    );
    // Deleted inside: those columns and their formulas go; references to
    // them become #REF! (see dropColumnReferences) before the cells move.
    const cut = read();
    const plan = cut.planShift(cols(3, -2), scope);
    expect(plan.removed).toEqual([]);
    expect(plan.cut).toEqual([
      {
        table: cut.list()[0],
        names: ['t'],
        columns: new Set(['column1', 'c']),
      },
    ]);
    expect(cut.shift(cols(3, -2), scope)).toEqual([]);
    expect(cut.list()[0]).toMatchObject({
      ref: r('B2:C6'),
      columns: ['a', 'd'],
    });
    expect(cut.partChanges().written[0]![1]).toBe(
      PART(
        'id="1" name="T" ref="B2:C6" totalsRowCount="1" xmlns:xr3="urn:xr3"',
        '<autoFilter ref="B2:C5"></autoFilter>' +
          '<tableColumns count="2"><tableColumn id="1" name="a" totalsRowLabel="Total"/>' +
          '<tableColumn id="4" name="d"><calculatedColumnFormula>T[[#This Row],[a]]*2+D3</calculatedColumnFormula></tableColumn>' +
          '</tableColumns><tableStyleInfo name="TableStyleMedium2"/>',
      ),
    );
    // Across its left edge.
    const edge = read();
    edge.shift(cols(1, -2), scope);
    expect(edge.list()[0]).toMatchObject({
      ref: r('A2:C6'),
      columns: ['Column1', 'c', 'd'],
    });
    // A prefixed part spells new columns the same way.
    const prefixed = sheet({
      relationshipId: 'rId1',
      partName: '/xl/tables/table1.xml',
      text:
        `<x:table xmlns:x="${NS_MAIN}" id="1" name="T" ref="A1:B3"><x:tableColumns count="2">` +
        '<x:tableColumn id="1" name="a"/><x:tableColumn id="2" name="b"/></x:tableColumns></x:table>',
    });
    prefixed.shift(cols(2, 1), scope);
    expect(prefixed.partChanges().written[0]![1]).toContain(
      '<x:tableColumn id="1" name="a"/><x:tableColumn id="3" name="Column1"/><x:tableColumn id="2" name="b"/>',
    );
  });

  it('refuses column edits inside a table it cannot follow', () => {
    const cols = (at: number, count: number) =>
      ({ axis: 'col', at, count }) as const;
    const read = (attributes: string, columns: string, extra = '') =>
      sheet(
        part(
          'rId1',
          1,
          `id="1" name="T" ${attributes}`,
          `${extra}<tableColumns>${columns}</tableColumns>`,
        ),
      );
    const two = '<tableColumn id="1" name="a"/><tableColumn id="2" name="b"/>';
    // Sorted by a column it would delete.
    const sorted = read(
      'ref="A1:B3"',
      two,
      '<sortState ref="A2:B3"><sortCondition ref="B2:B3"/></sortState>',
    );
    expect(sorted.planShift(cols(2, -1), scope).reason).toMatch(
      /delete a column table "T" is sorted by/,
    );
    expect(sorted.planShift(cols(1, -1), scope).reason).toBeUndefined();
    // Spelled with a prefix and single quotes; one in another namespace is
    // an extension, refused as such.
    const spelled = read(
      `ref="A1:B3" xmlns:x="${NS_MAIN}"`,
      two,
      "<x:sortState ref='A2:B3'><x:sortCondition ref='B2:B3'/></x:sortState>",
    );
    expect(spelled.planShift(cols(2, -1), scope).reason).toMatch(/sorted by/);
    const foreign = read(
      'ref="A1:B3" xmlns:z="urn:z"',
      two,
      '<sortState ref="A2:B3"><z:sortCondition ref="B2:B3"/></sortState>',
    );
    expect(foreign.planShift(cols(2, -1), scope).reason).toMatch(
      /the filter of table "T" holds extensions/,
    );
    // A condition without a range sorts by nothing.
    const bare = read(
      'ref="A1:B3"',
      two,
      '<sortState ref="A2:B3"><sortCondition/></sortState>',
    );
    expect(bare.planShift(cols(2, -1), scope).reason).toBeUndefined();
    // Not one <tableColumn> per column.
    expect(
      read('ref="A1:C3"', two).planShift(cols(2, 1), scope).reason,
    ).toMatch(/does not have one column per cell across/);
    const model3 = new SheetTables(undefined, NS, [], new RelationshipIds([]));
    model3.add(
      { ...model('M', 'A1:C3'), columns: ['a'] },
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    expect(model3.planShift(cols(2, -1), scope).reason).toMatch(
      /does not have one column per cell across/,
    );
    // Cutting into one table while moving another from its first column, as
    // with rows.
    const stacked = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="C1:D3"',
        `<tableColumns>${two}</tableColumns>`,
      ),
      part(
        'rId2',
        2,
        'id="2" name="V" ref="B5:C7"',
        `<tableColumns>${two}</tableColumns>`,
      ),
    );
    expect(stacked.planShift(cols(3, 1), scope).reason).toMatch(
      /cut into several tables at once \("T", "V"\)/,
    );
    expect(stacked.planShift(cols(2, 1), scope).reason).toBeUndefined();
  });

  it('changes the columns of tables added in memory', () => {
    const cols = (at: number, count: number) =>
      ({ axis: 'col', at, count }) as const;
    const tables = new SheetTables(undefined, NS, [], new RelationshipIds([]));
    tables.add(
      model('M', 'B1:C3'),
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    expect(tables.shift(cols(3, 1), scope)).toEqual([
      { row: 1, col: 3, name: 'Column1' },
    ]);
    expect(tables.list()[0]!.columns).toEqual(['a', 'Column1', 'b']);
    expect(tables.partChanges().written[0]![1]).toContain(
      '<tableColumns count="3"><tableColumn id="1" name="a"/><tableColumn id="2" name="Column1"/><tableColumn id="3" name="b"/></tableColumns>',
    );
    expect(tables.planShift(cols(2, -1), scope).cut[0]!.columns).toEqual(
      new Set(['a']),
    );
    tables.shift(cols(2, -1), scope);
    expect(tables.list()[0]).toMatchObject({
      ref: r('B1:C3'),
      columns: ['Column1', 'b'],
    });
    // Without a header row, no header cells to write.
    const bare = new SheetTables(undefined, NS, [], new RelationshipIds([]));
    bare.add(
      model('N', 'B1:C3', false),
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    expect(bare.shift(cols(3, 1), scope)).toEqual([]);
    expect(bare.list()[0]!.columns).toEqual(['a', 'Column1', 'b']);
  });

  it('makes references to deleted columns #REF! in table formulas', () => {
    const own = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="A1:C4" totalsRowCount="1"',
        '<tableColumns count="3"><tableColumn id="1" name="a"><calculatedColumnFormula>[@b]*2</calculatedColumnFormula></tableColumn>' +
          '<tableColumn id="2" name="b" totalsRowFunction="custom"><totalsRowFormula>SUM([b])</totalsRowFormula></tableColumn>' +
          '<tableColumn id="3" name="c" totalsRowFunction="custom"><totalsRowFormula>SUM(T[b])+SUM([c])</totalsRowFormula></tableColumn></tableColumns>',
      ),
    );
    const cut = {
      table: own.list()[0]!,
      names: ['t'],
      columns: new Set(['b']),
    };
    expect(own.checkColumnReferences([cut])).toBeUndefined();
    own.dropColumnReferences([cut]);
    expect([...own.formulas()].map((f) => f.formula)).toEqual([
      '#REF!*2',
      'SUM([b])',
      'SUM(#REF!)+SUM([c])',
    ]);
    own.shift(cols2(2, -1), scope);
    expect(own.partChanges().written[0]![1]).toBe(
      PART(
        'id="1" name="T" ref="A1:B4" totalsRowCount="1"',
        '<tableColumns count="2"><tableColumn id="1" name="a"><calculatedColumnFormula>#REF!*2</calculatedColumnFormula></tableColumn>' +
          '<tableColumn id="3" name="c" totalsRowFunction="custom"><totalsRowFormula>SUM(#REF!)+SUM([c])</totalsRowFormula></tableColumn></tableColumns>',
      ),
    );
    // Another table names the column with the table's name only.
    const another = sheet(
      part(
        'rId1',
        1,
        'id="2" name="U" ref="E1:E3"',
        '<tableColumns count="1"><tableColumn id="1" name="x"><calculatedColumnFormula>T[b]+[b]</calculatedColumnFormula></tableColumn></tableColumns>',
      ),
    );
    another.dropColumnReferences([cut]);
    expect(another.isModified).toBe(true);
    expect(another.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>#REF!+[b]</calculatedColumnFormula>',
    );
    // A formula holding elements cannot be rewritten.
    const extras = sheet(
      part(
        'rId1',
        1,
        'id="2" name="U" ref="E1:E3"',
        '<tableColumns count="1"><tableColumn id="1" name="x"><calculatedColumnFormula>T[b]<z:x xmlns:z="urn:z"/></calculatedColumnFormula></tableColumn></tableColumns>',
      ),
    );
    expect(extras.checkColumnReferences([cut])).toMatch(
      /a formula of table "U" holds elements/,
    );
    expect(another.checkColumnReferences([])).toBeUndefined();
  });

  it('writes a calculated column for its new first data row', () => {
    const column = (formula: string) =>
      sheet(
        part(
          'rId1',
          1,
          'id="1" name="T" ref="A2:B6"',
          `<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"><calculatedColumnFormula>${formula}</calculatedColumnFormula></tableColumn></tableColumns>`,
        ),
      );
    // Rows inserted at the first data row read their own rows too.
    const tables = column('A3*2');
    tables.shift(ins(3, 2), scope);
    expect(tables.list()[0]!.ref).toEqual(r('A2:B8'));
    expect(tables.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>A3*2</calculatedColumnFormula>',
    );
    // Rows that would read it differently are refused.
    expect(column('A4').planShift(del(4), scope).reason).toMatch(
      /rows of table "T" would read its column formula differently: A4/,
    );
    // A table on another sheet reads the edited one the same way.
    expect(column('S!A4').planShift(del(4), other).reason).toMatch(
      /differently/,
    );
    // Without a header row, with a totals row, or with no data rows.
    const shapes = (attributes: string) =>
      sheet(
        part(
          'rId1',
          1,
          `id="1" name="T" ${attributes}`,
          '<tableColumns count="1"><tableColumn id="1" name="a"><calculatedColumnFormula>B2</calculatedColumnFormula><totalsRowFormula>SUM(B2:B5)</totalsRowFormula></tableColumn></tableColumns>',
        ),
      );
    const bare = shapes('ref="A2:A5" headerRowCount="0" totalsRowCount="1"');
    bare.shift(ins(1), scope);
    expect(bare.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>B3</calculatedColumnFormula><totalsRowFormula>SUM(B3:B6)</totalsRowFormula>',
    );
    const empty = shapes('ref="A2:A3" totalsRowCount="1"');
    empty.shift(ins(1), scope);
    expect(empty.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>B3</calculatedColumnFormula>',
    );
    // A table deleted whole leaves its formulas be.
    const whole = shapes('ref="A2:A5"');
    expect(whole.planShift(del(1, 6), scope)).toMatchObject({
      removed: [{ name: 'T' }],
    });
    const moved = column('S!A3');
    moved.shift(ins(1), other);
    expect(moved.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>S!A4</calculatedColumnFormula>',
    );
  });

  it('moves tables added in memory, and leaves those above alone', () => {
    const tables = new SheetTables(undefined, NS, [], new RelationshipIds([]));
    tables.add(
      model('A', 'A5:B7'),
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    tables.add(
      model('B', 'D1:E2'),
      '/xl/tables/table2.xml',
      '../tables/table2.xml',
    );
    tables.shift(ins(5, 3), scope);
    expect(tables.list().map((t) => formatRange(t.ref))).toEqual([
      'A8:B10',
      'D1:E2',
    ]);
    expect(tables.partChanges().written[0]![1]).toMatch(
      /ref="A8:B10"[^>]*><autoFilter ref="A8:B10"\/>/,
    );
    // Formulas on another sheet: nothing to move here.
    tables.shift(ins(1), other);
    expect(tables.list()[0]!.ref).toEqual(r('A8:B10'));
  });

  it('removes a table whose rows all go', () => {
    const tables = sheet(
      part('rId1', 1, 'id="1" name="T" ref="A2:B4"', ''),
      part('rId2', 2, 'id="2" name="U" ref="A9:B10"', ''),
    );
    expect(
      tables.planShift(del(1, 5), scope).removed.map((t) => t.name),
    ).toEqual(['T']);
    tables.shift(del(1, 5), scope);
    expect(tables.list().map((t) => `${t.name} ${formatRange(t.ref)}`)).toEqual(
      ['U A4:B5'],
    );
    expect(tables.partChanges().removed).toEqual(['/xl/tables/table1.xml']);
    // Not when that would drop what <tableParts> also holds.
    const last = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId1"/><z:x xmlns:z="urn:z"/></tableParts>',
      NS,
      [part('rId1', 1, 'id="1" name="T" ref="A2:B4"', '')],
      new RelationshipIds(['rId1']),
    );
    expect(last.planShift(del(1, 5), scope).reason).toMatch(/every table/);
  });

  it('refuses what Excel’s own edit does not do', () => {
    const tables = sheet(
      part('rId1', 1, 'id="1" name="T" ref="A2:B6" totalsRowCount="1"', ''),
      part('rId2', 2, 'id="2" name="U" ref="D4:E8"', ''),
    );
    const reason = (edit: { axis: 'row'; at: number; count: number }) =>
      tables.planShift(edit, scope).reason;
    expect(reason(del(2))).toMatch(/header row of table "T"/);
    expect(reason(del(6))).toMatch(/totals row of table "T"/);
    expect(reason(del(5))).toMatch(/several tables/);
    expect(reason(ins(5))).toMatch(/several tables at once \("T", "U"\)/);
    expect(reason(ins(4))).toMatch(/several tables/);
    expect(reason(ins(9))).toBeUndefined();
    const alone = sheet(part('rId1', 1, 'id="1" name="T" ref="A2:B6"', ''));
    expect(alone.planShift(del(3, 4), scope).reason).toMatch(/every data row/);
    expect(alone.planShift(del(3, 3), scope).reason).toBeUndefined();
    expect(alone.planShift(ins(3, 1048571), scope).reason).toMatch(
      /past the sheet's last row/,
    );
    const bare = sheet(
      part('rId1', 1, 'id="1" name="T" ref="A2:B6" headerRowCount="0"', ''),
    );
    expect(bare.planShift(del(2, 4), scope).reason).toBeUndefined();
  });

  it('refuses tables and formulas it cannot move', () => {
    const query = sheet(
      part('rId1', 1, 'id="1" name="T" ref="A2:B6" tableType="queryTable"', ''),
    );
    expect(query.planShift(ins(1), scope).reason).toMatch(/query or XML table/);
    expect(query.planShift(ins(9), scope).reason).toBeUndefined();
    const filtered = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="A2:B6"',
        '<autoFilter ref="A2:B6"><extLst/></autoFilter>',
      ),
    );
    expect(filtered.planShift(ins(1), scope).reason).toMatch(
      /filter of table "T" holds extensions/,
    );
    const extra = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="A2:B6"',
        '<tableColumns count="1"><tableColumn id="1" name="a"><totalsRowFormula>A3<z:x xmlns:z="urn:z"/></totalsRowFormula></tableColumn></tableColumns>',
      ),
    );
    expect(extra.planShift(ins(1), scope).reason).toMatch(
      /rewriting it would lose/,
    );
    expect(extra.planShift(ins(9), scope).reason).toBeUndefined();
    const span = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="A2:B6"',
        '<tableColumns count="1"><tableColumn id="1" name="a"><calculatedColumnFormula>SUM(S:T!A1)</calculatedColumnFormula></tableColumn></tableColumns>',
      ),
    );
    expect(span.planShift(ins(9), other).reason).toMatch(/across sheets/);
    // A table it cannot read cannot move; on another sheet, only one naming the sheet.
    const unread = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      NS,
      [
        {
          relationshipId: 'rId1',
          partName: '/xl/tables/table1.xml',
          text: '<table ref="bad"><f>S!A1</f></table>',
        },
      ],
      new RelationshipIds(['rId1']),
    );
    expect(unread.planShift(ins(9), scope).reason).toMatch(/cannot read/);
    expect(unread.planShift(ins(9), other).reason).toMatch(/cannot read/);
    expect(
      unread.planShift(ins(9), { ...other, sheet: 'Q' }).reason,
    ).toBeUndefined();
    const missing = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      NS,
      [],
      new RelationshipIds(['rId1']),
    );
    expect(missing.planShift(ins(9), other).reason).toBeUndefined();
    missing.shift(ins(9), other);
    expect(missing.isModified).toBe(false);
  });

  it('moves formulas of tables on other sheets', () => {
    const tables = sheet(
      part(
        'rId1',
        1,
        'id="1" name="T" ref="A2:B6"',
        '<tableColumns count="1"><tableColumn id="1" name="a"><xmlColumnPr mapId="1" xpath="/a"/><calculatedColumnFormula>S!A5*2</calculatedColumnFormula></tableColumn></tableColumns>',
      ),
    );
    tables.shift(ins(1), other);
    expect(tables.list()[0]!.ref).toEqual(r('A2:B6'));
    expect(tables.partChanges().written[0]![1]).toContain(
      '<calculatedColumnFormula>S!A6*2</calculatedColumnFormula>',
    );
  });
});

describe('filter buttons', () => {
  const part = (body: string, attributes = 'id="1" name="T" ref="A1:C4"') =>
    PART(
      attributes,
      `${body}<tableColumns count="3"><tableColumn id="1" name="a"/>` +
        '<tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns>',
    );
  /** A sheet holding one table, written from `body`. */
  const sheet = (body: string, attributes?: string) =>
    new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId2"/></tableParts>',
      NS,
      [
        {
          relationshipId: 'rId2',
          partName: '/xl/tables/table1.xml',
          text: part(body, attributes),
        },
      ],
      new RelationshipIds(['rId1', 'rId2']),
    );
  const written = (tables: SheetTables) => tables.partChanges().written[0]![1];

  it('reads both ways a column hides its button', () => {
    // CT_FilterColumn draws a button unless the column says otherwise:
    // `hiddenButton` is false by default and `showButton` true.
    const table = parseTable(
      part(
        '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="1"/>' +
          '<filterColumn colId="2" showButton="0"/></autoFilter>',
      ),
    )!;
    expect(filterButtons(table)).toEqual([false, true, false]);
    expect(table.buttons).toEqual([false, true, false]);
  });

  it('draws every button where the filter says nothing about them', () => {
    const table = parseTable(part('<autoFilter ref="A1:C4"/>'))!;
    expect(table.buttons).toBeUndefined();
    expect(filterButtons(table)).toEqual([true, true, true]);
  });

  it('draws none at all where the part has no filter', () => {
    // A `<filterColumn>` outside an `<autoFilter>` is no filter: the
    // table draws nothing, whatever it says.
    const table = parseTable(part(''))!;
    expect(filterButtons(table)).toEqual([false, false, false]);
  });

  it('passes over a column it cannot place', () => {
    const table = parseTable(
      part(
        '<autoFilter ref="A1:C4"><filterColumn hiddenButton="1"/>' +
          '<filterColumn colId="1e1" hiddenButton="1"/>' +
          '<z:filterColumn xmlns:z="urn:z" colId="1" hiddenButton="1"/>' +
          '<filterColumn colId="99" hiddenButton="1"/></autoFilter>',
      ),
    )!;
    // A column past the table's last one is nothing to answer about.
    expect(filterButtons(table)).toEqual([true, true, true]);
  });

  it('spells every column out as soon as one hides its button', () => {
    const table = parseTable(part('<autoFilter ref="A1:C4"/>'))!;
    // ExcelJS reads the list by position, so a sparse one it can only
    // misread is not written (4.4.0, measured 2026-12-16).
    expect(
      serializeTable({ ...table, buttons: [true, false, true] }),
    ).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
    expect(serializeTable(table)).toContain('<autoFilter ref="A1:C4"/>');
    // No filter, no elements: the table draws no buttons at all.
    expect(
      serializeTable({
        ...table,
        autoFilter: false,
        buttons: [false, false, false],
      }),
    ).not.toContain('<autoFilter');
  });

  it('hides a button in a part that says nothing about it', () => {
    const tables = sheet('<autoFilter ref="A1:C4"/>');
    const table = tables.list()[0]!;
    expect(tables.whyFilterButtonIsStuck(table, 1, false)).toBeUndefined();
    tables.setFilterButton(table, 1, false);
    // One column hiding its button makes every column say which it does:
    // a list naming only the hidden one is read by position elsewhere.
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
    expect(filterButtons(tables.list()[0]!)).toEqual([true, false, true]);
  });

  it('gives a part with no filter one when a button is shown', () => {
    const tables = sheet('');
    tables.setFilterButton(tables.list()[0]!, 0, true);
    // The table drew no button at all, so the other two go on saying so.
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
    expect(filterButtons(tables.list()[0]!)).toEqual([true, false, false]);
  });

  it('keeps what a column filters by and puts the columns in order', () => {
    const tables = sheet(
      '<autoFilter ref="A1:C4"><z:other xmlns:z="urn:z"/><filterColumn colId="2">' +
        '<filters><filter val="x"/></filters></filterColumn></autoFilter>',
    );
    // An element this does not read says nothing about any column, so
    // it is no reason to turn the write down.
    expect(tables.whyFilterIsStuck(tables.list()[0]!)).toBeUndefined();
    tables.setFilterButton(tables.list()[0]!, 2, false);
    expect(written(tables)).toContain(
      '<filterColumn colId="2" hiddenButton="1"><filters><filter val="x"/></filters></filterColumn>',
    );
    tables.setFilterButton(tables.list()[0]!, 0, false);
    // The element xcelljs does not read stays where it was written.
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><z:other xmlns:z="urn:z"/>' +
        '<filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="1">',
    );
  });

  it('takes the element away again when the button comes back', () => {
    const tables = sheet(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="1" showButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/></autoFilter>',
    );
    // The second element for the same column is dropped: a part cannot
    // say two things about one button.
    tables.setFilterButton(tables.list()[0]!, 1, true);
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
    // The last one leaves the filter written on itself, as Excel has it.
    tables.setFilterButton(tables.list()[0]!, 0, true);
    expect(written(tables)).toContain('<autoFilter ref="A1:C4"/>');
  });

  it('keeps the columns that stay when one button comes back', () => {
    // The filter is not written on itself just because every element it
    // holds was rewritten: only an element that goes stops counting.
    const tables = sheet(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="1"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
    tables.setFilterButton(tables.list()[0]!, 1, true);
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
    expect(filterButtons(tables.list()[0]!)).toEqual([true, true, false]);
  });

  it('puts a list the part had out of order back in `colId` order', () => {
    // ExcelJS goes by the order the elements stand in, so a list left
    // out of order would have it hiding the wrong columns.
    const tables = sheet(
      '<autoFilter ref="A1:C4"><filterColumn colId="2" hiddenButton="1"/>' +
        '<filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="1"/></autoFilter>',
    );
    tables.setFilterButton(tables.list()[0]!, 1, true);
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="1"/>' +
        '<filterColumn colId="1" hiddenButton="0"/>' +
        '<filterColumn colId="2" hiddenButton="1"/></autoFilter>',
    );
  });

  it('keeps an element carrying markup it does not model', () => {
    // The button is the only thing this takes away; an attribute from
    // another namespace is content, so the element stays for it.
    const tables = sheet(
      '<autoFilter ref="A1:C4"><filterColumn xmlns:z="urn:z" colId="1"' +
        ' hiddenButton="1" z:keep="yes"/></autoFilter>',
    );
    tables.setFilterButton(tables.list()[0]!, 1, true);
    // The element stays for its attribute, so every column spells its
    // button out: a reader going by order would take this one for the
    // first column otherwise.
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn xmlns:z="urn:z" colId="1" hiddenButton="0"' +
        ' z:keep="yes"/><filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
  });

  it('refuses a filter holding a compatibility wrapper', () => {
    // The branch can hold a `<filterColumn>` of its own, which nothing
    // here reads: writing one beside it names the column twice. The
    // prefix is bound on `<table>`, as Excel binds it, so the filter's
    // own markup says nothing about it.
    const tables = sheet(
      '<autoFilter ref="A1:C4"><mc:AlternateContent>' +
        '<mc:Choice Requires="x"><filterColumn colId="1" hiddenButton="1"/>' +
        '</mc:Choice><mc:Fallback/></mc:AlternateContent></autoFilter>',
      'id="1" name="T" ref="A1:C4" xmlns:mc="http://schemas.openxmlformats' +
        '.org/markup-compatibility/2006" mc:Ignorable="mc"',
    );
    const table = tables.list()[0]!;
    expect(tables.whyFilterIsStuck(table)).toMatch(
      /holds a compatibility wrapper/u,
    );
    expect(tables.whyFilterButtonIsStuck(table, 2, false)).toMatch(
      /holds a compatibility wrapper/u,
    );
  });

  it('leaves a column that says more than its button alone', () => {
    const tables = sheet(
      '<autoFilter ref="A1:C4"><filterColumn colId="1" hiddenButton="1">' +
        '<top10 val="3"/></filterColumn></autoFilter>',
    );
    tables.setFilterButton(tables.list()[0]!, 1, true);
    expect(written(tables)).toContain(
      '<autoFilter ref="A1:C4"><filterColumn colId="0" hiddenButton="0"/>' +
        '<filterColumn colId="1" hiddenButton="0"><top10 val="3"/></filterColumn>' +
        '<filterColumn colId="2" hiddenButton="0"/></autoFilter>',
    );
  });

  it('says why a part it cannot write into is stuck', () => {
    const wrapped = sheet(
      '<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice/></mc:AlternateContent>',
    );
    expect(
      wrapped.whyFilterButtonIsStuck(wrapped.list()[0]!, 0, false),
    ).toMatch(/holds markup xcelljs does not model/);
    const strict = new SheetTables(
      '<tableParts count="1"><tablePart r:id="rId2"/></tableParts>',
      NS,
      [
        {
          relationshipId: 'rId2',
          partName: '/xl/tables/table1.xml',
          text:
            '<table xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" id="1" name="T" ref="A1:C4">' +
            '<tableColumns count="3"><tableColumn id="1" name="a"/>' +
            '<tableColumn id="2" name="b"/><tableColumn id="3" name="c"/>' +
            '</tableColumns></table>',
        },
      ],
      new RelationshipIds(['rId1', 'rId2']),
    );
    expect(strict.whyFilterButtonIsStuck(strict.list()[0]!, 0, true)).toMatch(
      /Strict OOXML/,
    );
    // A part written in Strict that already has a filter is written into:
    // nothing new is spelled there.
    const held = sheet('<autoFilter ref="A1:C4"/>');
    expect(
      held.whyFilterButtonIsStuck(held.list()[0]!, 0, false),
    ).toBeUndefined();
  });

  it('draws no button on a table with no header row', () => {
    const tables = sheet('', 'id="1" name="T" ref="A1:C4" headerRowCount="0"');
    expect(tables.whyFilterButtonIsStuck(tables.list()[0]!, 0, true)).toMatch(
      /has no header row/,
    );
    // Hiding one is nothing to refuse: there is none drawn to hide.
    expect(
      tables.whyFilterButtonIsStuck(tables.list()[0]!, 0, false),
    ).toBeUndefined();
  });

  it('writes a part it has not read from the model', () => {
    const tables = new SheetTables(undefined, NS, [], new RelationshipIds([]));
    tables.add(
      { ...model('A', 'A1:B3'), id: 1 },
      '/xl/tables/table1.xml',
      '../tables/table1.xml',
    );
    const table = tables.list()[0]!;
    expect(tables.whyFilterButtonIsStuck(table, 1, false)).toBeUndefined();
    tables.setFilterButton(table, 1, false);
    expect(written(tables)).toContain(
      '<filterColumn colId="1" hiddenButton="1"/>',
    );
  });
});

describe('how a row count is spelled', () => {
  function headerRowOf(spelling: string): boolean {
    return parseTable(
      `<table xmlns="${NS_MAIN}" id="1" name="T" ref="B2:B3" headerRowCount="${spelling}"><tableColumns><tableColumn name="c"/></tableColumns></table>`,
    )!.headerRow;
  }

  // Excel 16.118 (macOS, 2026-12-22), asked what header row it made of
  // each of these, every one of them opened. The schema's own type
  // would make all but `1` zero; Excel reads only the bare digits and
  // otherwise falls back to the default, as it does for an attribute
  // that is not there at all. `&#9;` is written as a character
  // reference on purpose: a raw tab would be turned into a space
  // before any reader saw it.
  const SPELLINGS: [spelling: string, headerRow: boolean][] = [
    ['1', true],
    ['0', false],
    ['00', false],
    [' 0 ', true],
    ['  00  ', true],
    ['&#9;0', true],
    ['+0', true],
  ];

  it.each(SPELLINGS)('reads %j the way Excel does', (spelling, headerRow) => {
    expect(headerRowOf(spelling)).toBe(headerRow);
  });

  it('still falls back where the attribute is missing', () => {
    expect(
      parseTable(
        `<table xmlns="${NS_MAIN}" id="1" name="T" ref="B2:B3"><tableColumns><tableColumn name="c"/></tableColumns></table>`,
      )!.headerRow,
    ).toBe(true);
  });
});
