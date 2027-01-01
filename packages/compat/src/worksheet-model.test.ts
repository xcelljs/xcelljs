import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('ws.model', () => {
  it('says what a sheet holds, with ExcelJS’s keys in its order', () => {
    // ExcelJS 4.4.0 (2026-12-08): the eighteen keys in this order.
    const ws = sheet();
    expect(Object.keys(ws.model)).toEqual([
      'id',
      'name',
      'dataValidations',
      'properties',
      'state',
      'pageSetup',
      'headerFooter',
      'rowBreaks',
      'views',
      'autoFilter',
      'media',
      'sheetProtection',
      'tables',
      'conditionalFormattings',
      'cols',
      'rows',
      'dimensions',
      'merges',
    ]);
  });

  it('says nothing is there for a sheet nobody has touched', () => {
    // ExcelJS 4.4.0 (2026-12-08): no columns at all is `undefined`, and
    // the empty sheet's dimensions are zeros, which read as `A1:A1`.
    const ws = sheet();
    const model = ws.model;
    expect(model.cols).toBeUndefined();
    expect(model.rows).toEqual([]);
    expect(model.merges).toEqual([]);
    expect(model.dimensions.model).toEqual({
      top: 0,
      left: 0,
      bottom: 0,
      right: 0,
    });
    expect(model.dimensions.range).toBe('A1:A1');
    expect([model.id, model.name, model.state]).toEqual([1, 'S', 'visible']);
  });

  it('hands over a fresh object each time, whose rows reach the cells', () => {
    // ExcelJS 4.4.0 (2026-12-08): the model is built on the spot, so
    // `model.name = 'X'` is lost — but the cells inside the rows are the
    // cells' own handles, as `row.model` hands them over.
    const ws = sheet();
    ws.getCell('A1').value = 1;
    const model = ws.model;
    expect(ws.model).not.toBe(model);
    model.name = 'X';
    expect(ws.name).toBe('S');
    model.rows[0]!.cells[0]!.value = 2;
    expect(ws.getCell('A1').value).toBe(2);
  });

  it('measures the sheet by the rows, and lists the merges', () => {
    // ExcelJS 4.4.0 (2026-12-08) says the same of this sheet, and of a
    // merge whose own cell holds nothing (`A1` filled, `B1:C1` merged):
    // the same dimensions, the same row ends and the same cell types.
    const ws = sheet();
    ws.getCell('B2').value = 'b';
    ws.getCell('D5').value = 'd';
    ws.mergeCells('D5:E6');
    const model = ws.model;
    expect(model.dimensions.model).toEqual({
      top: 2,
      left: 2,
      bottom: 6,
      right: 5,
    });
    expect(model.merges).toEqual(['D5:E6']);
    // Rows holding nothing at all are left out, as ExcelJS leaves them
    // out — `row.model` is `null` for those.
    expect(model.rows.map((row) => row.number)).toEqual([2, 5, 6]);
    // A row the sheet stores only to hide it is one of those: it has no
    // cells and no height, so ExcelJS's model is `null` there too and
    // the sheet's model passes over it (4.4.0 measured, 2026-12-08).
    ws.getRow(3).hidden = true;
    expect(ws.model.rows.map((row) => row.number)).toEqual([2, 5, 6]);
  });

  it('lists the columns in ranges, leaving the bare ones out', () => {
    // ExcelJS 4.4.0 (2026-12-08): columns carrying nothing of their own
    // are skipped and break the range, and the ones beside each other
    // that would be drawn alike are one entry.
    const ws = sheet();
    ws.getColumn(1).width = 10;
    ws.getColumn(2).width = 10;
    ws.getColumn(4).width = 10;
    ws.getColumn(5).outlineLevel = 1;
    const cols = ws.model.cols!;
    expect(cols.map((col) => [col.min, col.max, col.width])).toEqual([
      [1, 2, 10],
      [4, 4, 10],
      [5, 5, undefined],
    ]);
    expect(cols[0]).toEqual({
      min: 1,
      max: 2,
      width: 10,
      style: {},
      isCustomWidth: true,
      hidden: false,
      outlineLevel: 0,
      collapsed: false,
    });
    expect([cols[2]!.outlineLevel, cols[2]!.collapsed]).toEqual([1, true]);
  });

  it('keeps columns with no width of their own in one range', () => {
    // ExcelJS 4.4.0 (2026-12-08) splits these: it writes its default
    // width (9) into the entry and then compares the next column's
    // `undefined` against that 9, so each gets an entry of its own.
    // compat says what the columns say, so they are one range.
    const ws = sheet();
    ws.getColumn(3).style = { font: { bold: true } };
    ws.getColumn(4).style = { font: { bold: true } };
    const cols = ws.model.cols!;
    expect(cols.map((col) => [col.min, col.max, col.width])).toEqual([
      [3, 4, undefined],
    ]);
    expect(cols[0]!.isCustomWidth).toBe(false);
  });

  it('breaks a range where the columns are drawn differently', () => {
    const ws = sheet();
    ws.getColumn(1).width = 10;
    ws.getColumn(2).width = 12;
    ws.getColumn(3).width = 12;
    ws.getColumn(3).style = { font: { bold: true } };
    ws.getColumn(4).hidden = true;
    const cols = ws.model.cols!;
    expect(cols.map((col) => [col.min, col.max])).toEqual([
      [1, 1],
      [2, 2],
      [3, 3],
      [4, 4],
    ]);
    expect(cols[3]!.hidden).toBe(true);
  });

  it('lists the pictures, and the one behind the cells last', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const id = wb.addImage({ base64: PNG, extension: 'png' });
    ws.addImage(id, { tl: { col: 1, row: 1 }, ext: { width: 10, height: 10 } });
    expect(ws.model.media).toEqual([
      {
        type: 'image',
        imageId: id,
        range: {
          tl: {
            col: 1,
            row: 1,
            nativeCol: 1,
            nativeColOff: 0,
            nativeRow: 1,
            nativeRowOff: 0,
          },
          ext: { width: 10, height: 10 },
          editAs: 'oneCell',
          hyperlinks: undefined,
        },
      },
    ]);
    ws.addBackgroundImage(id);
    expect(ws.model.media.map((medium) => medium.type)).toEqual([
      'image',
      'background',
    ]);
    expect(ws.model.media[1]).toEqual({ type: 'background', imageId: id });
  });

  it('carries the sheet’s own answers through', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S', {
      properties: { tabColor: { argb: 'FFFF0000' } },
    });
    ws.getCell('A1').value = 1;
    ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 1 }];
    ws.autoFilter = 'A1:A1';
    ws.getCell('A1').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    };
    ws.addTable({
      name: 'T',
      ref: 'D1',
      headerRow: true,
      columns: [{ name: 'H' }],
      rows: [[1]],
    });
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        { type: 'expression', formulae: ['TRUE()'], style: {}, priority: 1 },
      ],
    });
    const model = ws.model;
    expect(model.properties.tabColor).toEqual({ argb: 'FFFF0000' });
    expect(model.views[0]!.state).toBe('frozen');
    expect(model.autoFilter).toBe('A1:A1');
    expect(Object.keys(model.dataValidations)).toEqual(['A1']);
    expect(model.tables.map((table) => table.name)).toEqual(['T']);
    expect(model.conditionalFormattings[0]!.ref).toBe('A1:A3');
    expect(model.rowBreaks).toEqual([]);
    expect(model.headerFooter.differentFirst).toBe(false);
    expect(model.pageSetup.orientation).toBe('portrait');
    // ExcelJS says `null` for a sheet nobody has protected; compat says
    // what `ws.sheetProtection` says, which is `undefined`.
    expect(model.sheetProtection).toBeUndefined();
  });

  it('does not count the rows it reads as reached', () => {
    // Reading is reading: ExcelJS's model walks the rows it holds and
    // makes none, so where the next `addRow` lands must not move.
    const ws = sheet();
    ws.core.cell(10, 1).value = 'x';
    expect(ws.model.rows).toHaveLength(1);
    // With the one cell gone the sheet ends where it began, which the
    // row the model read would otherwise have kept alive.
    ws.core.cell(10, 1).clear();
    expect(ws.addRow(['new']).number).toBe(1);
  });

  it('leaves a rule too big to lay out to its own field', () => {
    // The rules are held cell by cell, and a sheet-wide one is more
    // than compat writes down — but that is this field's own answer,
    // and the rows beside it still read (the picture rule, again).
    const ws = sheet();
    ws.getCell('A1').value = 'x';
    ws.dataValidations.add('A1:A250001', {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    });
    const model = ws.model;
    expect(model.rows).toHaveLength(1);
    expect(model.merges).toEqual([]);
    expect(() => model.dataValidations).toThrow(/250000/);
  });

  it('costs what the sheet holds, not how far down it reaches', () => {
    // A sheet with one cell far down and a merge on each of 200 rows:
    // the rows walked are the ones the sheet holds, and the merges are
    // spelled out once for the walk rather than once for every row.
    const ws = sheet();
    ws.core.cell(10_000, 1).value = 'x';
    for (let row = 1; row <= 200; row++) ws.mergeCells(row, 3, row, 4);
    const core = ws.core as unknown as Record<string, unknown>;
    const held = Object.getOwnPropertyDescriptor(
      Object.getPrototypeOf(ws.core) as object,
      'merges',
    )!;
    let reads = 0;
    Object.defineProperty(core, 'merges', {
      get: () => {
        reads += 1;
        return (held.get as () => string[]).call(ws.core);
      },
      configurable: true,
    });
    expect(ws.model.rows).toHaveLength(201);
    expect(reads).toBeLessThan(10);
  });

  it('lays the rules out once, on the read that asks for them', () => {
    const ws = sheet();
    ws.getCell('A1').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    };
    const model = ws.model;
    expect(Object.keys(model.dataValidations)).toEqual(['A1']);
    expect(model.dataValidations).toBe(model.dataValidations);
    // The sheet's own answer is a fresh map each time, as ExcelJS's is.
    expect(ws.dataValidations.model).not.toBe(model.dataValidations);
  });

  it('counts no row as reached on a sheet carrying a table', () => {
    // Every part the model reads goes the same way as the cells do.
    const ws = sheet();
    ws.addTable({
      name: 'T',
      ref: 'D1',
      headerRow: true,
      columns: [{ name: 'H' }],
      rows: [[1]],
    });
    const reached = () => (ws as unknown as { touched: number }).touched;
    const before = reached();
    void ws.model;
    expect(reached()).toBe(before);
  });

  it('refuses a whole sheet written at once', () => {
    const ws = sheet();
    const model = ws.model;
    expect(() => {
      ws.model = model;
    }).toThrow(/cannot take a whole sheet’s model/);
  });
});
