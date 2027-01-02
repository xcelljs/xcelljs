/** What ExcelJS 4.4.0 did with the same lines was measured 2027-01-02. */
import { describe, expect, it } from 'vitest';

import { type CompatWorksheetModel, Workbook, type Worksheet } from './index';

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const rule = (formula: string, priority = 1) => ({
  type: 'expression',
  priority,
  formulae: [formula],
  style: { font: { bold: true } },
});

/** A sheet with something of everything a model carries. */
function full(): Worksheet {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.columns = [{ header: 'a', key: 'a', width: 20 }, { header: 'b' }];
  ws.getColumn(2).hidden = true;
  ws.getColumn(3).numFmt = '0.0';
  ws.addRow([1, 2]);
  ws.addRow([{ formula: 'A2+1', result: 2 }, new Date(0)]);
  ws.getCell('A2').font = { bold: true };
  ws.getCell('B2').note = 'n';
  ws.getCell('B2').dataValidation = { type: 'list', formulae: ['"a,b"'] };
  ws.getRow(2).height = 30;
  ws.getRow(2).outlineLevel = 1;
  ws.getCell('D1').value = 'm';
  ws.mergeCellsWithoutStyle('D1:E2');
  ws.getCell('E2').border = { right: { style: 'thin' } };
  ws.addTable({
    name: 'T',
    ref: 'G1',
    totalsRow: true,
    style: { theme: 'TableStyleLight3', showRowStripes: true },
    columns: [
      { name: 'x', totalsRowLabel: 'all' },
      { name: 'y', totalsRowFunction: 'sum', totalsRowResult: 7 },
    ],
    rows: [
      ['p', 3],
      ['q', 4],
    ],
  });
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.pageSetup.orientation = 'landscape';
  ws.headerFooter.oddHeader = 'h';
  ws.properties.tabColor = { argb: 'FFFF0000' };
  ws.autoFilter = 'A1:B3';
  ws.addConditionalFormatting({ ref: 'A1:A3', rules: [rule('A1>1')] });
  const image = wb.addImage({ base64: PNG, extension: 'png' });
  ws.addImage(image, { tl: { col: 1, row: 5 }, ext: { width: 9, height: 9 } });
  ws.addBackgroundImage(image);
  ws.getRow(2).addPageBreak();
  ws.getRow(3).addPageBreak(2, 4);
  ws.sheetProtection = { sheet: true, formatCells: true } as never;
  return ws;
}

const renamed = (tables: CompatWorksheetModel['tables']) =>
  tables.map((table) => ({ ...table, name: 'U', displayName: 'U' }));

/** All a model says but what is the sheet's own, as plain data. */
function told(ws: Worksheet) {
  const { id: _id, name: _name, dimensions: _dimensions, ...rest } = ws.model;
  return JSON.parse(
    JSON.stringify(rest, (key, value: unknown) =>
      key === 'displayName' ? undefined : value,
    ),
  ) as Record<string, unknown>;
}

describe('a sheet’s model assigned to a new sheet', () => {
  it('makes it a copy', async () => {
    const ws = full();
    const wb = ws.workbook;
    const copy = wb.addWorksheet('new');
    copy.model = {
      ...ws.model,
      name: 'copy',
      mergeCells: ws.model.merges,
      tables: renamed(ws.model.tables),
    };
    expect(wb.worksheets.map((one) => one.name)).toEqual(['S', 'copy']);
    // Its total is of its own rows, not of the table it was copied from.
    const asU = (one: unknown) =>
      JSON.parse(
        JSON.stringify(one)
          .replace('"name":"T"', '"name":"U"')
          .replace('T[y]', 'U[y]'),
      ) as unknown;
    expect(told(copy)).toEqual(asU(told(ws)));
    // ExcelJS drops the format of the cells a merge covers.
    expect(copy.getCell('E2').border).toEqual({ right: { style: 'thin' } });
    expect(copy.getCell('H4').value).toMatchObject({ result: 7 });

    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const [one, two] = back.worksheets.map(told);
    expect(two).toEqual(asU(one));
    // The two are apart from there.
    copy.getCell('A2').value = 99;
    copy.views[0]!.zoomScale = 50;
    expect(ws.getCell('A2').value).toBe(1);
    expect(ws.views[0]!.zoomScale).toBe(100);
  });

  it('takes the merges by either name, and leaves the state alone', () => {
    const ws = full();
    ws.state = 'hidden';
    const copy = ws.workbook.addWorksheet('copy');
    copy.model = { ...ws.model, name: 'copy', tables: [] };
    expect(copy.model.merges).toEqual(['D1:E2']);
    expect(copy.state).toBe('visible');
  });

  it('takes any part by itself', () => {
    const ws = full();
    const wb = new Workbook();
    const copy = wb.addWorksheet('copy');
    copy.model = {
      rows: ws.model.rows,
      tables: [{ name: 'V', ref: 'K1', columns: [{ name: 'k' }], rows: [[1]] }],
      rowBreaks: [{ id: 5, max: 16383, man: 1 }] as never,
    };
    expect(copy.name).toBe('copy');
    expect(copy.getCell('A3').value).toEqual({ formula: 'A2+1', result: 2 });
    expect(copy.getCell('K2').value).toBe(1);
    expect(copy.rowBreaks).toHaveLength(1);
    expect(copy.views).toEqual([]);
    const other = wb.addWorksheet('other');
    other.model = { cols: ws.model.cols };
    expect(other.getColumn(1).width).toBe(20);
    expect(other.model.rows).toEqual([]);
  });

  it('ranks the rules of conditional formats as they ranked', () => {
    const wb = new Workbook();
    const copy = wb.addWorksheet('copy');
    copy.model = {
      conditionalFormattings: [
        { ref: 'A1', rules: [rule('A1>3', 3), rule('A1>1', 1)] },
        { ref: 'B1', rules: [rule('B1>2', 2)] },
        { ref: 'C1', rules: [rule('C1>4', 4), rule('C1>5', 5)] },
      ],
    };
    expect(
      copy.conditionalFormattings.flatMap(({ ref, rules }) =>
        rules.map((one) => [ref, one.priority, one['formulae']]),
      ),
    ).toEqual([
      ['A1', 1, ['A1>1']],
      ['B1', 2, ['B1>2']],
      ['A1', 3, ['A1>3']],
      ['C1', 4, ['C1>4']],
      ['C1', 5, ['C1>5']],
    ]);
  });
});

describe('a sheet’s model that is refused', () => {
  const model = (ws: Worksheet) => ({ ...ws.model, name: 'copy', tables: [] });

  it('leaves the sheet as it was, whichever part it is', () => {
    const ws = full();
    const copy = ws.workbook.addWorksheet('new');
    const before = told(copy);
    const bad: [object, RegExp][] = [
      [{ views: [{ zoomScale: 5000 }] }, /zoom/],
      [{ rows: [{ number: 1, cells: [{ address: 'B9' }] }] }, /B9/],
      [{ merges: ['A1:B2', 'B2:C3'] }, /./],
      [{ media: [{ type: 'image', imageId: 7, range: 'A1:B2' }] }, /./],
      [{ name: 'S' }, /S/],
      [{ tables: ws.model.tables }, /a table or a name "T" already/],
      [{ foo: 1, bar: 2 }, /does not support `foo`, `bar`/],
    ];
    for (const [part, says] of bad) {
      expect(() => {
        copy.model = { ...model(ws), ...part } as never;
      }).toThrow(says);
      expect(copy.name).toBe('new');
      expect(told(copy)).toEqual(before);
    }
    expect(() => (copy.model = null as never)).toThrow(/must be an object/);
  });

  it('is so for two tables of one name, and for a defined name', () => {
    const ws = full();
    const copy = ws.workbook.addWorksheet('new');
    const table = { name: 'W', columns: [{ name: 'k' }], rows: [[1]] };
    expect(() => {
      copy.model = {
        tables: [
          { ...table, ref: 'A1' },
          { ...table, ref: 'C1' },
        ],
      };
    }).toThrow(/"W" already/);
    ws.workbook.definedNames.add('S!$A$1', 'w');
    expect(() => {
      copy.model = { tables: [{ ...table, ref: 'A1' }] };
    }).toThrow(/"W" already/);
  });

  it('is so for a sheet with something on it', () => {
    const ws = full();
    const wb = ws.workbook;
    const fills: ((sheet: Worksheet) => unknown)[] = [
      (sheet) => (sheet.getCell('A1').value = 1),
      (sheet) => sheet.mergeCells('A1:B1'),
      (sheet) => sheet.dataValidations.add('A1', { type: 'any' } as never),
      (sheet) =>
        sheet.addConditionalFormatting({ ref: 'A1', rules: [rule('A1')] }),
      (sheet) => sheet.addImage(0, 'A1:B2'),
    ];
    for (const put of fills) {
      const copy = wb.addWorksheet();
      put(copy);
      expect(() => (copy.model = model(ws))).toThrow(/has content already/);
    }
    expect(() => (ws.model = { ...ws.model })).toThrow(/has content already/);
  });
});
