/**
 * The second round of review findings on the compat styles, each against
 * what ExcelJS 4.4.0 gave for the same code (measured 2026-11-26).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { cpuMillis } from './testing/cpu';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('a format put on a row or a column as a whole', () => {
  // ExcelJS keeps a row's and a column's `style` as a plain property, so
  // assigning it reaches only the cells made afterwards. A1's border came
  // back untouched in all three cases, and its font was the default.
  it('leaves the cells that are there as they were', async () => {
    for (const put of [
      (ws: ReturnType<Workbook['addWorksheet']>) => {
        ws.getRow(1).style = { font: { bold: true } };
      },
      (ws: ReturnType<Workbook['addWorksheet']>) => {
        ws.getColumn(1).style = { font: { bold: true } };
      },
      (ws: ReturnType<Workbook['addWorksheet']>) => {
        ws.columns = [{ width: 10, style: { font: { bold: true } } }];
      },
    ]) {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      ws.getCell('A1').border = { top: { style: 'thin' } };
      put(ws);
      const back = (await reread(wb)).getWorksheet('S')!;
      expect(back.getCell('A1').border).toEqual({ top: { style: 'thin' } });
      expect(back.getCell('A1').font).toBeUndefined();
    }
  });

  it('still reaches the cells typed in afterwards', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getRow(1).style = { font: { bold: true } };
    expect(ws.getCell('B1').font).toEqual({ bold: true });
    ws.getColumn(3).style = { numFmt: '0.0' };
    expect(ws.getCell('C9').numFmt).toBe('0.0');
  });

  it('is read back one part at a time, as a part setter is', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getRow(1).style = { font: { bold: true }, numFmt: '0.0' };
    expect(ws.getRow(1).font).toEqual({ bold: true });
    expect(ws.getRow(1).numFmt).toBe('0.0');
  });
});

describe('a cell under both a row format and a column format', () => {
  // ExcelJS puts the two together part by part, with the row's part
  // winning; Excel, and so the core, takes one of the two whole.
  it('takes the parts of both', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    ws.getCell('A1').value = 0.25;
    expect(ws.getCell('A1').style).toEqual({
      numFmt: '0.00%',
      font: { bold: true },
    });
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').numFmt).toBe('0.00%');
    expect(back.getCell('A1').font).toEqual({ bold: true });
  });

  it('shows them before anything is written into it', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    expect(ws.getCell('A1').numFmt).toBe('0.00%');
    expect(ws.getCell('A1').font).toEqual({ bold: true });
  });

  it('lets the row’s part win, as ExcelJS has it', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).numFmt = '0.000';
    ws.getCell('A1').value = 1;
    expect(ws.getCell('A1').numFmt).toBe('0.000');
  });

  it('lets the row’s part win even when it is the plain one', async () => {
    // ExcelJS keeps the row's style as the object it was handed, so a row
    // told to use `General` beats the column's percentage: it saved A1 as
    // a plain number (4.4.0, 2026-11-26).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).numFmt = 'General';
    ws.getRow(1).font = { bold: true };
    ws.getCell('A1').value = 0.25;
    expect(ws.getCell('A1').numFmt).toBeUndefined();
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').numFmt).toBeUndefined();
    expect(back.getCell('A1').font).toEqual({ bold: true });
    // Read back from a file, `General` is no longer a part the row names —
    // the file cannot say it — so a new cell takes the column's again,
    // which is what ExcelJS gave for the same reload.
    back.getCell('A5').value = 0.5;
    expect(back.getCell('A5').numFmt).toBe('0.00%');
  });

  it('names the parts a whole-style assignment gives, and no others', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).style = { numFmt: 'General', font: { bold: true } };
    ws.getCell('A1').value = 0.25;
    expect(ws.getCell('A1').numFmt).toBeUndefined();
    const other = new Workbook().addWorksheet('S');
    other.getColumn(1).numFmt = '0.00%';
    other.getRow(1).style = { font: { bold: true } };
    other.getCell('A1').value = 0.25;
    expect(other.getCell('A1').numFmt).toBe('0.00%');
  });

  it('gives the column’s part back when the row’s comes off', () => {
    const ws = new Workbook().addWorksheet('S');
    // Taking a part off a row that was never given one changes nothing.
    ws.getRow(1).numFmt = null;
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).numFmt = '0.000';
    ws.getRow(1).numFmt = null;
    ws.getRow(1).font = { bold: true };
    ws.getCell('A1').value = 0.25;
    expect(ws.getCell('A1').numFmt).toBe('0.00%');
  });

  it('names nothing when the format it was given is refused', () => {
    const ws = new Workbook().addWorksheet('S');
    const fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF00FF00' },
    } as const;
    ws.getColumn(1).fill = fill;
    ws.getRow(1).font = { bold: true };
    expect(() => {
      ws.getRow(1).fill = { type: 'gradient' } as never;
    }).toThrow();
    ws.getCell('A1').value = 0.25;
    // The row never got a fill, so the column's is what shows.
    expect(ws.getCell('A1').fill).toEqual(fill);
  });

  it('counts a part given as null as not given at all', () => {
    // ExcelJS weighs each part of the style object by truthiness, so a
    // part spelled out as nothing names nothing. The types here do not
    // allow it, but untyped ExcelJS code writes it.
    for (const numFmt of [null, undefined]) {
      const ws = new Workbook().addWorksheet('S');
      ws.getColumn(1).numFmt = '0.00%';
      ws.getRow(1).style = { numFmt, font: { bold: true } } as never;
      ws.getCell('A1').value = 0.25;
      expect(ws.getCell('A1').numFmt).toBe('0.00%');
    }
  });

  it('leaves no cell behind when the format is turned down', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    expect(() => {
      ws.getCell('A1').alignment = { textRotation: 91 };
    }).toThrow();
    expect(ws.core.hasCell(1, 1)).toBe(false);
    expect((await reread(wb)).getWorksheet('S')!.core.hasCell(1, 1)).toBe(
      false,
    );
  });

  it('puts a cell that already had one back as it was', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    ws.getCell('A1').value = 0.25;
    ws.getCell('A1').border = { top: { style: 'thin' } };
    const before = ws.getCell('A1').style;
    expect(() => {
      ws.getCell('A1').alignment = { textRotation: 91 };
    }).toThrow();
    expect(ws.getCell('A1').style).toEqual(before);
  });

  it('puts the cell back when the core turns the format down', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    // A colour the core cannot read is refused while it is being applied,
    // after the cell has been given what it was showing.
    const bad = { color: { argb: 'not a colour' } };
    expect(() => {
      ws.getCell('A1').font = bad;
    }).toThrow();
    expect(ws.core.hasCell(1, 1)).toBe(false);

    ws.getCell('A1').value = 0.25;
    ws.getCell('A1').border = { top: { style: 'thin' } };
    const before = ws.getCell('A1').style;
    expect(() => {
      ws.getCell('A1').font = bad;
    }).toThrow();
    expect(ws.getCell('A1').style).toEqual(before);
    expect(ws.getCell('A1').value).toBe(0.25);
  });

  it('takes the row’s and the column’s parts from a file as it finds them', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    // Nothing is written into A1, so the file holds no cell there and the
    // reloaded sheet knows only what the row and the column say.
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').style).toEqual({
      numFmt: '0.00%',
      font: { bold: true },
    });
  });

  it('keeps the column’s part when it is given one of its own', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    ws.getCell('A1').border = { top: { style: 'thin' } };
    expect(ws.getCell('A1').style).toEqual({
      numFmt: '0.00%',
      font: { bold: true },
      border: { top: { style: 'thin' } },
    });
  });

  it('leaves no format behind when a row of values is turned down', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getColumn(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF00FF00' },
    };
    ws.getRow(1).font = { bold: true };
    expect(() => {
      ws.getRow(1).values = [0.25, 'x'.repeat(32_768)];
    }).toThrow();
    // A1 was never stored before the write, so it must not be stored now:
    // the format the write put on it is a change of its own.
    expect(ws.core.hasCell(1, 1)).toBe(false);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.hasCell(1, 1)).toBe(false);
  });

  it('leaves no format behind when the value is turned down', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    ws.getRow(1).font = { bold: true };
    expect(() => {
      ws.getCell('A1').value = 'x'.repeat(32_768);
    }).toThrow();
    expect(ws.core.hasCell(1, 1)).toBe(false);
  });
});

describe('a rotated text', () => {
  it('writes a negative angle the way the file holds it', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').alignment = { textRotation: -45 };
    // The file holds 135; ExcelJS reads it back as -45.
    expect(ws.core.cell('A1').style.alignment?.textRotation).toBe(135);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').alignment).toEqual({ textRotation: -45 });
  });

  it('reads the file’s own angles as ExcelJS does', () => {
    const ws = new Workbook().addWorksheet('S');
    for (const [stored, read] of [
      [0, 0],
      [45, 45],
      [90, 90],
      [135, -45],
      [180, -90],
      [255, 'vertical'],
    ] as const) {
      ws.core.cell('A1').style = { alignment: { textRotation: stored } };
      expect(ws.getCell('A1').alignment).toEqual({ textRotation: read });
    }
  });

  it('cuts a fraction off, as ExcelJS’s parseInt does', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').alignment = { textRotation: -45.6 };
    expect(ws.getCell('A1').alignment).toEqual({ textRotation: -45 });
    ws.getCell('A1').alignment = { textRotation: 45.6 };
    expect(ws.getCell('A1').alignment).toEqual({ textRotation: 45 });
  });

  it('refuses an angle ExcelJS would drop without a word', () => {
    const ws = new Workbook().addWorksheet('S');
    for (const textRotation of [-91, 91, 200]) {
      expect(() => {
        ws.getCell('A1').alignment = { textRotation };
      }).toThrow(/between -90 and 90/);
    }
  });
});

describe('a set of column definitions that is turned down', () => {
  it('leaves the columns, the keys and the headers as they were', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.columns = [{ header: 'One', key: 'one', width: 20, hidden: true }];
    ws.getCell('A2').value = 'kept';
    for (const bad of [
      [{ header: 'Two', width: 20, style: { fill: { type: 'gradient' } } }],
      [{ header: 'Two', width: 20 }, { outlineLevel: 9 }],
      [{ header: 'Two', width: 1e6 }],
    ] as never[]) {
      expect(() => {
        ws.columns = bad;
      }).toThrow();
      const column = ws.getColumn(1);
      expect([column.width, column.hidden, column.key]).toEqual([
        20,
        true,
        'one',
      ]);
      expect(ws.getCell('A1').value).toBe('One');
      expect(ws.getCell('A2').value).toBe('kept');
      expect(ws.getColumnKey('one')?.number).toBe(1);
      // A column the refused set got as far as giving a width to must not
      // be left behind either.
      expect(ws.columns.length).toBe(1);
    }
  });

  it('leaves no column behind in the file it writes', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.columns = [{ header: 'One', key: 'one', width: 20 }];
    expect(() => {
      ws.columns = [{ width: 20 }, { outlineLevel: 9 }] as never;
    }).toThrow();
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getColumn(1).width).toBe(20);
    expect(back.getColumn(2).width).toBeUndefined();
    expect(back.columns.length).toBe(1);
  });

  it('puts the old columns’ own format back', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(1).numFmt = '0.00%';
    expect(() => {
      ws.columns = [
        { width: 20, style: { numFmt: 'General' } },
        { outlineLevel: 9 },
      ] as never;
    }).toThrow();
    expect(ws.getColumn(1).numFmt).toBe('0.00%');
    ws.getRow(1).font = { bold: true };
    ws.getCell('A1').value = 0.25;
    expect(ws.getCell('A1').numFmt).toBe('0.00%');
  });

  it('does not move where the next row goes when a row is refused', () => {
    // ExcelJS writes these values, so there is no oracle; the rule is the
    // one the refused header follows — a refused write leaves no trace.
    for (const values of [
      [{ sharedFormula: 'A1' }],
      ['x'.repeat(32_768)],
    ] as never[]) {
      const ws = new Workbook().addWorksheet('S');
      expect(() => ws.addRow(values)).toThrow();
      expect(ws.rowCount).toBe(0);
      expect(ws.addRow(['ok']).number).toBe(1);
    }
  });

  it('does not move where the next row goes', () => {
    // Writing a header hands out the rows it goes in, which is where
    // ExcelJS's `addRow` writes next; a refused set must not move that.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'one';
    expect(() => {
      ws.columns = [
        { header: ['a', 'b', 'c'], style: { fill: { type: 'gradient' } } },
      ] as never;
    }).toThrow();
    expect(ws.rowCount).toBe(1);
    expect(ws.addRow(['new']).number).toBe(2);
  });

  it('puts a header cell back as it was, format and all', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getRow(1).font = { bold: true };
    expect(() => {
      ws.columns = [
        { header: 'One', style: { numFmt: '0.0' } },
        { width: 1e6 },
      ] as never;
    }).toThrow();
    expect(ws.core.hasCell(1, 1)).toBe(false);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.hasCell(1, 1)).toBe(false);
  });
});

describe('putting a format on many rows', () => {
  it('costs no more than the cells of each row', () => {
    const ws = new Workbook().addWorksheet('S');
    for (let r = 1; r <= 2000; r++)
      for (let c = 1; c <= 5; c++) ws.getCell(r, c).value = r * c;
    const started = cpuMillis();
    for (let r = 1; r <= 2000; r++) ws.getRow(r).font = { bold: true };
    const took = cpuMillis() - started;
    expect(ws.getCell('A2000').font).toEqual({ bold: true });
    // Walking the whole sheet per row burned about 1.73s of CPU here; this
    // is well under a tenth of that, with room for a slower machine. The
    // budget is CPU milliseconds (`cpuMillis`).
    expect(took).toBeLessThan(500);
  });
});

describe('a column that is given a format and nothing else', () => {
  it('is in the sheet’s columns at once', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(ws.columns.length).toBe(0);
    ws.getColumn(5).font = { bold: true };
    expect(ws.columns.length).toBe(5);
    const other = new Workbook().addWorksheet('S');
    expect(other.columns.length).toBe(0);
    other.getColumn(5).style = { font: { bold: true } };
    expect(other.columns.length).toBe(5);
  });

  it('drops out again when the format comes off', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(5).font = { bold: true };
    ws.getColumn(5).font = null;
    expect(ws.columns.length).toBe(0);
  });
});
