import { describe, expect, it } from 'vitest';

import { partOf, repack } from './testing/package';
import { Workbook } from './workbook';

/** A sheet with a column that carries a width, a group and a format. */
function made(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  const column = ws.getColumn(2);
  column.defn = {
    header: ['Amount', 'KRW'],
    key: 'amount',
    width: 22,
    style: { font: { bold: true } },
    outlineLevel: 1,
  };
  // A width of `0` is how a column is hidden, and the core reads
  // `hidden` off it — so putting the definition back must not write a
  // `hidden="1"` beside it.
  ws.getColumn(4).defn = { width: 0 };
  ws.getCell('A1').value = 'a';
  return wb;
}

const sheetXml = async (wb: Workbook) =>
  partOf(
    new Uint8Array(await wb.xlsx.writeBuffer()),
    'xl/worksheets/sheet1.xml',
  );

describe('column.defn written back', () => {
  it('leaves the file exactly as it was', async () => {
    const before = await sheetXml(made());
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    for (const number of [2, 4]) {
      const column = ws.getColumn(number);
      const defn = column.defn;
      column.defn = defn;
    }
    expect(await sheetXml(wb)).toBe(before);
  });

  it('says through a file what a definition with no width says', async () => {
    // ExcelJS 4.4.0 (2026-12-07): a definition that gives no width
    // leaves `width = 9` in memory but writes no `<col>`, so the file
    // says nothing and reads back as no width. compat says so in
    // memory too.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(2).defn = { header: 'H', key: 'h' };
    expect(ws.getColumn(2).width).toBeUndefined();
    const read = new Workbook();
    await read.xlsx.load(new Uint8Array(await wb.xlsx.writeBuffer()));
    const column = read.getWorksheet('S')!.getColumn(2);
    expect(column.width).toBeUndefined();
    // The header's text is in the file; the header and the key are not.
    expect(read.getWorksheet('S')!.getCell('B1').value).toBe('H');
    expect([column.header, column.key]).toEqual([undefined, undefined]);
  });

  it('writes no width of its own for a column that carries a format', async () => {
    // ExcelJS 4.4.0 (2026-12-07): a definition with no width puts 9 on
    // a column that carries something else too, and writes
    // `<col width="9" … customWidth="1"/>`, so the column reads back as
    // 9 — and `<col width="9" outlineLevel="1" collapsed="1"
    // customWidth="1"/>` for a grouped one. compat says nothing of a
    // width nobody asked for: the `<col>` carries the sheet's own
    // default and no `customWidth`, and reads back as having none.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(2).defn = { style: { font: { bold: true } } };
    ws.getColumn(3).defn = { outlineLevel: 1 };
    const xml = await sheetXml(wb);
    expect(xml).not.toContain('customWidth');
    const read = new Workbook();
    await read.xlsx.load(new Uint8Array(await wb.xlsx.writeBuffer()));
    const sheetBack = read.getWorksheet('S')!;
    expect(sheetBack.getColumn(2).width).toBeUndefined();
    expect(sheetBack.getColumn(3).width).toBeUndefined();
    expect(sheetBack.getColumn(2).font).toEqual({ bold: true });
    expect(sheetBack.getColumn(3).outlineLevel).toBe(1);
  });

  it('leaves a column the file says more about than compat models', async () => {
    // `bestFit` is the file's, not compat's; writing the column's parts
    // back one by one would not keep it, so only what the definition
    // says differently is written.
    const first = new Workbook();
    const sheet = first.addWorksheet('S');
    sheet.getColumn(2).defn = { width: 14, style: { font: { bold: true } } };
    sheet.getCell('A1').value = 'a';
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder().decode(part).replace('<col ', '<col bestFit="1" '),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const before = await sheetXml(wb);
    expect(before).toContain('bestFit="1"');
    const column = wb.getWorksheet('S')!.getColumn(2);
    const defn = column.defn;
    column.defn = defn;
    expect(await sheetXml(wb)).toBe(before);
  });

  it('keeps through a file what a refused definition did not change', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'master';
    ws.mergeCells('A1:B1');
    ws.getCell('A2').value = {
      formula: 'ROW()',
      ref: 'A2:B2',
      shareType: 'array',
      result: 2,
    };
    ws.getColumn(1).key = 'id';
    expect(() => {
      ws.getColumn(2).defn = { key: 'id', header: ['One', 'Two'] };
    }).toThrow(/inside the array formula/);
    ws.addRow({ id: 42 });
    const read = new Workbook();
    await read.xlsx.load(new Uint8Array(await wb.xlsx.writeBuffer()));
    const back = read.getWorksheet('S')!;
    expect(back.getCell('A1').value).toBe('master');
    expect(back.getCell('A3').value).toBe(42);
  });

  it('keeps a hiding asked for beside a width of 0 through a file', async () => {
    // ExcelJS 4.4.0 (2026-12-08): `{width: 0, hidden: true}` writes
    // `hidden="1"`, and `defn = null` afterwards keeps it, so the
    // column stays hidden once the width is gone.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(2).defn = { width: 0, hidden: true };
    expect(await sheetXml(wb)).toContain('hidden="1"');
    const read = new Workbook();
    await read.xlsx.load(new Uint8Array(await wb.xlsx.writeBuffer()));
    const column = read.getWorksheet('S')!.getColumn(2);
    expect([column.width, column.hidden]).toEqual([0, true]);
    column.defn = null;
    const last = new Workbook();
    await last.xlsx.load(new Uint8Array(await read.xlsx.writeBuffer()));
    const back = last.getWorksheet('S')!.getColumn(2);
    expect([back.width, back.hidden]).toEqual([undefined, true]);
  });

  it('leaves the file as it was when a definition is refused', async () => {
    const before = await sheetXml(made());
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('A2').value = {
      formula: 'ROW()',
      ref: 'A2:B2',
      shareType: 'array',
      result: 2,
    };
    const after = await sheetXml(wb);
    expect(() => {
      ws.getColumn(2).defn = {
        header: ['Other', 'Second'],
        width: 44,
        style: { font: { italic: true } },
      };
    }).toThrow(/inside the array formula/);
    expect(await sheetXml(wb)).toBe(after);
    expect(after).not.toBe(before);
  });
});
