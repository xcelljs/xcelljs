/**
 * The cases a review of `749d9e8` found, each measured against ExcelJS
 * 4.4.0 before it was fixed (2026-11-26). They sit together because every
 * one of them spans the sheet, the cells and the bytes.
 */
import { describe, expect, it } from 'vitest';

import { ValueType, Workbook } from './index';
import { cpuMillis } from './testing/cpu';
import { partOf } from './testing/package';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('an array formula', () => {
  it('keeps the range it fills through the file', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = {
      formula: 'B1:B2*2',
      result: 2,
      shareType: 'array',
      ref: 'A1:A2',
    };
    // ExcelJS 4.4.0 read exactly this back from its own file.
    expect((await reread(wb)).getWorksheet('S')?.getCell('A1').value).toEqual({
      formula: 'B1:B2*2',
      result: 2,
      ref: 'A1:A2',
      shareType: 'array',
    });
  });

  it('refuses what it cannot write, rather than writing a plain formula', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(() => {
      ws.getCell('A1').value = { formula: 'B1', shareType: 'array' };
    }).toThrow(/needs the `ref`/);
    expect(() => {
      ws.getCell('A1').value = {
        formula: 'B1',
        shareType: 'tall' as never,
        ref: 'A1:A2',
      };
    }).toThrow(/`shareType` is 'array' or 'shared'/);
    expect(ws.getCell('A1').value).toBeNull();
    // A shared one writes its own cell: those of the `ref` say for
    // themselves that they read it (ExcelJS 4.4.0 measured, 2027-01-02).
    ws.getCell('A2').value = 5;
    ws.getCell('A1').value = {
      formula: 'B1',
      shareType: 'shared',
      ref: 'A1:A2',
    };
    expect(ws.getCell('A2').value).toBe(5);
    ws.getCell('A2').value = { sharedFormula: 'A1' };
    expect(ws.getCell('A2').formula).toBe('B2');
  });
});

describe('a `ref` with no `shareType`', () => {
  it('leaves a formula of its own, which others can share', () => {
    // As ExcelJS 4.4.0 wrote it (2027-01-02): the cells of the range stay
    // as they were.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = { formula: 'B1', ref: 'A1:A3', result: 1 };
    ws.getCell('A2').value = { sharedFormula: 'A1' };
    expect(ws.getCell('A1').value).toEqual({
      formula: 'B1',
      result: 1,
      shareType: 'shared',
      ref: 'A1:A2',
    });
    expect(ws.getCell('A2').formula).toBe('B2');
    expect(ws.getCell('A3').value).toBeNull();
  });
});

describe('the cells an array formula fills', () => {
  it('cannot be written one by one, as Excel has it', () => {
    // ExcelJS writes such a cell; Excel refuses the edit ("You cannot
    // change part of an array"), and so does the core (P3).
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = {
      formula: 'B1:B2*2',
      shareType: 'array',
      ref: 'A1:A2',
    };
    expect(() => {
      ws.getCell('A2').value = 'inside';
    }).toThrow(/inside the array formula A1:A2/);
    // Written the other way round, both stand: the range takes in a cell
    // that already held something.
    const other = new Workbook().addWorksheet('S');
    other.getCell('A2').value = 'inside';
    other.getCell('A1').value = {
      formula: 'B1:B2*2',
      shareType: 'array',
      ref: 'A1:A2',
    };
    expect(other.getCell('A2').value).toBe('inside');
  });
});

describe('a shared formula written through compat', () => {
  it('puts the anchor back where the row it is written with is refused', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = { formula: 'A1*2' };
    expect(() => {
      ws.getRow(2).values = [
        undefined,
        { sharedFormula: 'B1' },
        { sharedFormula: 'Z1' },
      ];
    }).toThrow(/Z1 holds no formula to share/);
    // The anchor is in another row, and growing its group is part of the
    // row's write: the file must not keep a group the row never made.
    const bytes = await wb.xlsx.writeBuffer();
    expect(
      partOf(
        new Uint8Array(bytes as unknown as ArrayBuffer),
        'xl/worksheets/sheet1.xml',
      ),
    ).toContain('<f>A1*2</f>');
    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect(back.getWorksheet('S')!.getCell('B2').value).toBeNull();
  });

  it('takes the link off the cell it is written into', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = { formula: 'A1*2' };
    ws.getCell('B2').value = { text: 'site', hyperlink: 'https://e.com' };
    ws.getCell('B2').value = { sharedFormula: 'B1' };
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('B2').value).toEqual({
      sharedFormula: 'B1',
    });
  });

  it('stays what it was where a link written over it is refused', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = { formula: 'A1*2' };
    ws.getCell('B2').value = { sharedFormula: 'B1', result: 4 };
    expect(() => {
      ws.getCell('B2').value = {
        text: 'nope',
        hyperlink: `https://e.com/${'x'.repeat(3000)}`,
      };
    }).toThrow();
    expect(ws.getCell('B2').value).toEqual({ sharedFormula: 'B1', result: 4 });
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('B2').value).toEqual({
      sharedFormula: 'B1',
      result: 4,
    });
  });
});

describe('a refused value', () => {
  it('leaves the cell as it was', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { text: 'site', hyperlink: 'https://example.com' };
    expect(() => {
      ws.getCell('A1').value = { sharedFormula: 'B1' };
    }).toThrow(/B1 holds no formula to share/);
    const link = {
      text: 'site',
      hyperlink: 'https://example.com',
    };
    expect(ws.getCell('A1').value).toEqual(link);
    expect((await reread(wb)).getWorksheet('S')?.getCell('A1').value).toEqual(
      link,
    );
  });

  it('leaves the whole row as it was', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getRow(1).values = ['a', 'b'];
    expect(() => {
      ws.getRow(1).values = ['c', { sharedFormula: 'B1' }];
    }).toThrow(/B1 holds no formula to share/);
    expect(ws.getRow(1).values).toEqual([undefined, 'a', 'b']);
  });

  it('puts the row back when the core turns a value down', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = { text: 'site', hyperlink: 'https://example.com' };
    ws.getCell('B1').value = 'b';
    // The core allows 32,767 characters in a cell, as Excel does.
    expect(() => {
      ws.getRow(1).values = ['c', 'x'.repeat(40_000)];
    }).toThrow(/32767/);
    expect(ws.getRow(1).values).toEqual([
      undefined,
      { text: 'site', hyperlink: 'https://example.com' },
      'b',
    ]);
    expect(ws.actualRowCount).toBe(1);
  });

  it('puts a merged block back, wherever the write was aimed', () => {
    // A1:A2 is one block, so writing A2 writes A1 — and putting the row
    // back has to put that cell back, though it is on another row.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'kept';
    ws.getCell('B2').value = 'b';
    ws.core.merge('A1:A2');
    expect(() => {
      ws.getRow(2).values = ['changed', 'x'.repeat(40_000)];
    }).toThrow(/32767/);
    expect(ws.getCell('A1').value).toBe('kept');
    expect(ws.getCell('B2').value).toBe('b');
  });

  it('takes off a link the refused write had already put on', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'original';
    ws.core.merge('A1:A2');
    expect(() => {
      ws.getRow(2).values = [
        { text: 'changed', hyperlink: 'https://example.com' },
        'x'.repeat(40_000),
      ];
    }).toThrow(/32767/);
    expect(ws.getCell('A1').value).toBe('original');
    expect(ws.getCell('A1').isHyperlink).toBe(false);
  });

  it('puts the cell back when the core turns its link down', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'kept';
    expect(() => {
      ws.getCell('A1').value = { text: 'new', hyperlink: 'https://e\u0001x' };
    }).toThrow();
    expect(ws.getCell('A1').value).toBe('kept');
  });
});

describe('a merged block', () => {
  it('is written and read through its top-left cell', async () => {
    // ExcelJS 4.4.0: writing B1 of A1:B1 changes A1, and B1 reads the
    // same value with type Merge.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'master';
    ws.core.merge('A1:B1');
    expect(ws.getCell('B1').value).toBe('master');
    expect(ws.getCell('B1').type).toBe(ValueType.Merge);
    expect(ws.getCell('B1').isMerged).toBe(true);
    expect(ws.getCell('B1').master.address).toBe('A1');
    // ExcelJS shows the block's text on every cell of it.
    expect(ws.getCell('B1').text).toBe('master');
    expect(ws.getCell('A1').master.address).toBe('A1');

    // A link on the block is the block's, wherever it is read from.
    ws.getCell('B1').value = { text: 'site', hyperlink: 'https://example.com' };
    expect(ws.getCell('B1').value).toEqual({
      text: 'site',
      hyperlink: 'https://example.com',
    });
    expect(ws.getCell('A1').hyperlink).toBe('https://example.com');
    expect(ws.getCell('B1').isHyperlink).toBe(true);

    ws.getCell('B1').value = 'slave';
    expect(ws.getCell('A1').value).toBe('slave');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([back.getCell('A1').value, back.getCell('B1').value]).toEqual([
      'slave',
      'slave',
    ]);
  });
});

describe('rows and columns that only carry formatting', () => {
  it('are part of the sheet, as they are in ExcelJS', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getRow(10).height = 40;
    ws.getColumn(5).width = 20;

    const back = (await reread(wb)).getWorksheet('S')!;
    // ExcelJS 4.4.0 gave rowCount 10, columnCount 1, five columns, and put
    // the added row at 11.
    expect([back.rowCount, back.columnCount, back.columns.length]).toEqual([
      10, 1, 5,
    ]);
    expect(back.addRow(['y']).number).toBe(11);
    expect(back.actualRowCount).toBe(2);
  });
});

describe('defining the columns again', () => {
  it('takes the old columns’ formatting off, as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(1).hidden = true;
    ws.getColumn(1).outlineLevel = 2;
    ws.getColumn(1).numFmt = '0.00';
    ws.getColumn(2).width = 30;
    ws.columns = [{ header: 'A' }];

    const back = (await reread(wb)).getWorksheet('S')!;
    expect([
      back.getColumn(1).hidden,
      back.getColumn(1).outlineLevel,
      back.getColumn(2).width,
      back.getColumn(1).numFmt,
    ]).toEqual([false, 0, undefined, undefined]);
    expect(back.getCell('A1').value).toBe('A');
  });
});

describe('walking a sparse sheet', () => {
  it('goes over what is there, not over what could be', () => {
    const ws = new Workbook().addWorksheet('S');
    // Far enough out that reading every cell of the range — sixteen
    // thousand million of them — would never finish.
    ws.getCell(1_000_000, 16_000).value = 'only';
    let seen = 0;
    const start = cpuMillis();
    ws.eachRow((row) => {
      row.eachCell(() => seen++);
    });
    const took = cpuMillis() - start;
    expect([seen, ws.actualRowCount]).toEqual([1, 1]);
    // ExcelJS takes under a millisecond on this; so does a walk that goes
    // over the one cell that is there. The budget is CPU milliseconds
    // (`cpuMillis`): a walk over all 1,048,576 rows would burn seconds of
    // them.
    expect(took).toBeLessThan(1_000);
  });
});
