/**
 * Formatting through the compat surface, against what ExcelJS 4.4.0 gave
 * for the same code (measured 2026-11-26).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf } from './testing/package';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('a cell with no format of its own', () => {
  it('reads as nothing, as ExcelJS has it', () => {
    const cell = new Workbook().addWorksheet('S').getCell('A1');
    cell.value = 'x';
    // ExcelJS gave `{}` for the style and null for every part.
    expect(cell.style).toEqual({});
    expect([
      cell.font,
      cell.fill,
      cell.border,
      cell.numFmt,
      cell.alignment,
      cell.protection,
    ]).toEqual([null, null, null, null, null, null]);
  });
});

describe('formatting a cell', () => {
  it('keeps what was set and nothing else', () => {
    const cell = new Workbook().addWorksheet('S').getCell('A1');
    cell.value = 'x';
    cell.font = { bold: true, size: 14 };
    cell.numFmt = '0.00';
    cell.alignment = {
      vertical: 'middle',
      horizontal: 'center',
      wrapText: true,
    };
    cell.border = { top: { style: 'thin', color: { argb: 'FFFF0000' } } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF00FF00' },
    };
    cell.protection = { locked: false };
    expect(cell.style).toEqual({
      font: { bold: true, size: 14 },
      numFmt: '0.00',
      alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
      border: { top: { style: 'thin', color: { argb: 'FFFF0000' } } },
      fill: {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF00FF00' },
      },
      protection: { locked: false },
    });
    // A font assigned again replaces the one before it, as in ExcelJS.
    cell.font = { italic: true };
    expect(cell.font).toEqual({ italic: true });
  });

  it('takes a format off again', () => {
    const cell = new Workbook().addWorksheet('S').getCell('A1');
    cell.value = 'x';
    cell.style = {
      font: { bold: true },
      numFmt: '0.00',
      alignment: { horizontal: 'center' },
      protection: { locked: false },
      border: { top: { style: 'thin' } },
      fill: {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF00FF00' },
      },
    };
    cell.style = {};
    expect(cell.style).toEqual({});
  });

  it('carries the format through the file', async () => {
    const wb = new Workbook();
    const cell = wb.addWorksheet('S').getCell('A1');
    cell.value = 'x';
    cell.numFmt = '0.00';
    cell.font = { italic: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFFF0000' } },
      diagonal: { style: 'dotted', up: true },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF00FF00' },
    };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.protection = { locked: false };

    const back = (await reread(wb)).getWorksheet('S')!.getCell('A1');
    expect(back.numFmt).toBe('0.00');
    expect(back.font).toEqual({ italic: true });
    expect(back.fill).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF00FF00' },
    });
    expect(back.alignment).toEqual({
      horizontal: 'center',
      vertical: 'middle',
    });
    expect(back.protection).toEqual({ locked: false });
    expect(back.border?.top).toEqual({
      style: 'thin',
      color: { argb: 'FFFF0000' },
    });
    expect(back.border?.diagonal?.up).toBe(true);
  });

  it('reads a border ExcelJS has no place for as no border', () => {
    // `outline` and the inner edges belong to a `<dxf>`, not to a cell's
    // four sides, so a border holding only those is nothing to ExcelJS.
    const ws = new Workbook().addWorksheet('S');
    ws.core.cell('A1').style = { border: { outline: true } };
    expect(ws.getCell('A1').border).toBeNull();
    expect(ws.getCell('A1').style).toEqual({});
  });

  it('writes a gradient fill and reads it back as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const fill = {
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.2, top: 0.3, right: 0.8, bottom: 0.9 },
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    } as const;
    ws.getCell('A1').fill = fill;
    ws.getCell('A2').fill = {
      type: 'gradient',
      gradient: 'angle',
      degree: 45,
      stops: [
        { position: 0, color: { theme: 1 } },
        { position: 1, color: { theme: 4 } },
      ],
    };
    const again = new Workbook();
    await again.xlsx.load(await wb.xlsx.writeBuffer());
    const back = again.getWorksheet('S')!;
    expect(back.getCell('A1').fill).toEqual(fill);
    expect(back.getCell('A2').fill).toEqual({
      type: 'gradient',
      gradient: 'angle',
      degree: 45,
      stops: [
        { position: 0, color: { theme: 1 } },
        { position: 1, color: { theme: 4 } },
      ],
    });
  });

  it('refuses a stop with no colour, which Excel will not open', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(() => {
      ws.getCell('A1').fill = {
        type: 'gradient',
        stops: [{ position: 0 }, { position: 1, color: { argb: 'FF0000FF' } }],
      };
    }).toThrow(/fill.stops\[0\].color/);
  });

  it('gives a stop its automatic colour back only through the core', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'x';
    const fill = {
      type: 'gradient',
      stops: [
        { position: 0, color: { auto: true } },
        { position: 1, color: { rgb: 'FF0000FF' } },
      ],
    } as const;
    ws.core.cell('A1').style = { fill };
    // ExcelJS has no automatic colour, so reading gives the stop bare.
    expect(ws.getCell('A1').fill).toEqual({
      type: 'gradient',
      stops: [{ position: 0 }, { position: 1, color: { argb: 'FF0000FF' } }],
    });
    // Putting that back would write a file Excel cannot open, so it is
    // refused rather than written.
    expect(() => {
      ws.getCell('B1').style = ws.getCell('A1').style;
    }).toThrow(/fill.stops\[0\].color/);
    // Duplicating hands the core's own style over, so the colour stays.
    ws.duplicateRow(1, 1, true);
    expect(ws.core.cell('A2').style.fill).toEqual(fill);
  });

  it('writes the gradient markup the file wants', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').fill = {
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.5, top: 0.5 },
      stops: [{ position: 0, color: { argb: 'FFFFFFFF' } }],
    };
    const styles = partOf(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      'xl/styles.xml',
    );
    expect(styles).toContain(
      '<gradientFill type="path" left="0.5" right="0.5" top="0.5" bottom="0.5">' +
        '<stop position="0"><color rgb="FFFFFFFF"/></stop></gradientFill>',
    );
  });

  it('hands the format back frozen, so a change has to be assigned', () => {
    // ExcelJS keeps `cell.font.bold = true`; here that would reach a copy
    // and be lost, so it throws instead (apps/docs/migration.md).
    const cell = new Workbook().addWorksheet('S').getCell('A1');
    cell.font = { italic: true };
    expect(() => {
      (cell.font as { bold?: boolean }).bold = true;
    }).toThrow(TypeError);
    expect(() => {
      (cell.style as { numFmt?: string }).numFmt = '0.00';
    }).toThrow(TypeError);
    cell.font = { ...cell.font, bold: true };
    expect(cell.font).toEqual({ italic: true, bold: true });
  });
});

describe('formatting a row or a column', () => {
  it('reaches the cells that are there and the ones typed later', () => {
    // ExcelJS gave `{bold: true}` for the cell after the row was made bold,
    // and '0.0' for a cell written into a column after its numFmt was set.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'r';
    ws.getRow(1).font = { bold: true };
    expect(ws.getCell('A1').font).toEqual({ bold: true });
    expect(ws.getRow(1).font).toEqual({ bold: true });

    ws.getColumn(2).numFmt = '0.0';
    ws.getCell('B5').value = 1;
    expect(ws.getCell('B5').numFmt).toBe('0.0');
    expect(ws.getColumn(2).numFmt).toBe('0.0');
  });

  it('carries every part, on a cell, a row and a column alike', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 'x';
    const holders = [ws.getCell('A1'), ws.getRow(1), ws.getColumn(1)];
    for (const holder of holders) {
      holder.numFmt = '0.00';
      holder.font = { bold: true };
      holder.alignment = { horizontal: 'right' };
      holder.border = { left: { style: 'thick' } };
      holder.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF0000FF' },
      };
      holder.protection = { hidden: true };
      expect(holder.style).toEqual({
        numFmt: '0.00',
        font: { bold: true },
        alignment: { horizontal: 'right' },
        border: { left: { style: 'thick' } },
        fill: {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FF0000FF' },
        },
        protection: { hidden: true },
      });

      // Each part comes off on its own, with null or nothing at all.
      holder.numFmt = null;
      holder.font = null;
      holder.alignment = null;
      holder.border = undefined;
      holder.fill = null;
      holder.protection = undefined;
      expect(holder.style).toEqual({});
      expect([
        holder.numFmt,
        holder.font,
        holder.alignment,
        holder.border,
        holder.fill,
        holder.protection,
      ]).toEqual([null, null, null, null, null, null]);
      holder.style = null;
      expect(holder.style).toEqual({});
    }
  });

  it('reaches a cell that is empty but formatted', () => {
    // ExcelJS put the row's font on a cell holding only a border
    // (measured with ExcelJS 4.4.0, 2026-11-26).
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('C1').border = { top: { style: 'thin' } };
    ws.getRow(1).font = { bold: true };
    expect(ws.getCell('C1').font).toEqual({ bold: true });
    expect(ws.getCell('C1').border).toEqual({ top: { style: 'thin' } });
  });

  it('reads as nothing when the row or column has none', () => {
    const ws = new Workbook().addWorksheet('S');
    expect([ws.getRow(1).style, ws.getColumn(1).style]).toEqual([{}, {}]);
    expect([ws.getRow(1).font, ws.getColumn(1).numFmt]).toEqual([null, null]);
  });
});
