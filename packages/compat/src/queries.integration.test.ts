/**
 * Asking a loaded sheet about itself. Every one of these reads: none may
 * make a row, a cell or a column definition, because a sheet that answers
 * a question by writing would rewrite a file it was only asked about.
 * Against what ExcelJS 4.4.0 gave for the same sheet (2026-12-06).
 */
import type { Worksheet } from './worksheet';

import { inflateRawSync } from 'node:zlib';
import { describe, expect, it, vi } from 'vitest';

import { Workbook } from './index';

/** One part out of a written package, by name. */
function partOf(bytes: Uint8Array, name: string): string | undefined {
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

/** A written package, as bytes. */
async function bytesOf(wb: Workbook): Promise<Uint8Array> {
  return new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
}

/** A sheet with rows, a merge, a styled cell, a tall row and `<cols>`. */
async function written(): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.columns = [{ header: 'a', width: 12 }, {}, { width: 30 }];
  ws.getCell('A2').value = 1;
  ws.getCell('C2').value = 3;
  ws.getCell('B4').value = 'b4';
  ws.getCell('E6').font = { bold: true };
  ws.getRow(8).height = 40;
  ws.mergeCells('A10:C10');
  return bytesOf(wb);
}

async function loaded(bytes: Uint8Array): Promise<Workbook> {
  const wb = new Workbook();
  await wb.xlsx.load(bytes);
  return wb;
}

describe('a sheet asked about itself', () => {
  it('finds what a written sheet holds, once it is read back', async () => {
    const wb = await loaded(await written());
    const ws = wb.getWorksheet('S')!;
    // Row 6 holds only a styled cell and row 8 only a height; both are in
    // the file, so both are found, as they were in ExcelJS.
    expect([1, 2, 4, 6, 8, 10, 11].map((r) => ws.findRow(r)?.number)).toEqual([
      1,
      2,
      4,
      6,
      8,
      10,
      undefined,
    ]);
    expect(ws.findCell('A2')?.value).toBe(1);
    expect(ws.findCell('E6')?.font).toEqual({ bold: true });
    expect(ws.findCell('B10')?.address).toBe('B10');
    expect(ws.findCell('D4')).toBeUndefined();
    // ExcelJS gave rowCount 10, columnCount 3, actualColumnCount 3 and
    // column C last: the styled cell in column E is in a row holding no
    // value, so none of the three reaches it.
    expect([
      ws.rowCount,
      ws.columnCount,
      ws.actualColumnCount,
      ws.lastColumn?.letter,
    ]).toEqual([10, 3, 3, 'C']);
    expect(ws.getColumn(3).width).toBe(30);
    expect(ws.getColumn(3).isDefault).toBe(false);
    expect(ws.getColumn(4).isDefault).toBe(true);
  });

  it('writes nothing, whether it finds something or not', async () => {
    const bytes = await written();
    const before = partOf(
      await bytesOf(await loaded(bytes)),
      'xl/worksheets/sheet1.xml',
    );
    const wb = await loaded(bytes);
    const ws = wb.getWorksheet('S')!;
    const counts = [ws.rowCount, ws.columnCount, ws.columns.length];
    // Hits and misses alike: a miss is where a sheet that answers by
    // making a row would make one. Row 9 is inside the sheet and holds
    // nothing; `getRow` past the last row is a write in ExcelJS too, so
    // that is not one of these.
    const asked: unknown[] = [
      ws.findRow(2),
      ws.findRow(99),
      ws.findRows(1, 4),
      ws.findRows(50, 5),
      ws.findCell('A2'),
      ws.findCell('ZZ999'),
      ws.findCell(99, 99),
      ws.lastColumn,
      ws.actualColumnCount,
      ws.getRow(2).dimensions,
      ws.getRow(9).dimensions,
      ws.getRow(9).collapsed,
      ws.getColumn(50).headerCount,
      ws.getColumn(50).isDefault,
      ws.getColumn(50).collapsed,
      ws.getColumn(50).equivalentTo(ws.getColumn(60)),
    ];
    expect(asked).toHaveLength(16);
    expect([ws.rowCount, ws.columnCount, ws.columns.length]).toEqual(counts);
    const after = partOf(await bytesOf(wb), 'xl/worksheets/sheet1.xml');
    expect(after).toBe(before);
    // Nothing moved where the next row goes, either.
    expect(ws.addRow([1]).number).toBe(counts[0]! + 1);
  });

  it('finds a row or a cell without walking the sheet', async () => {
    const wb = await loaded(await written());
    const ws = wb.getWorksheet('S')!;
    // The cells are walked to index them, which is what counting them
    // needs; a question about one row or one cell is answered from the
    // core, which holds them by number.
    const walked = vi.spyOn(ws.core, 'cells');
    // `findRows` needs to know how far the sheet reaches, which is the
    // last row it stores — the number alone, not a list of them in
    // order, which is as long as the sheet is.
    const listed = vi.spyOn(ws.core, 'rowNumbers');
    const asked = [
      ws.findRows(1, 1).length,
      ws.findRow(500),
      ws.findRow(4)?.number,
      ws.findCell('Z9'),
      ws.findCell('B4')?.value,
    ];
    expect(asked).toEqual([1, undefined, 4, undefined, 'b4']);
    expect(walked).not.toHaveBeenCalled();
    expect(listed).not.toHaveBeenCalled();
    // Counting does walk them.
    expect(ws.columnCount).toBe(3);
    expect(walked).toHaveBeenCalled();
  });

  it('answers for the sheet as the core holds it, not as it was', async () => {
    const wb = await loaded(await written());
    const ws = wb.getWorksheet('S')!;
    const asked = (): unknown[] => [
      ws.findRow(4)?.number,
      ws.findCell('B4')?.value,
      ws.rowCount,
      ws.columnCount,
      ws.actualColumnCount,
      ws.lastColumn?.letter,
      ws.columns.length,
      ws.getRow(4).cellCount,
      ws.actualRowCount,
    ];
    // Read everything first, so what compat keeps is built and in use.
    expect(asked()).toHaveLength(9);
    // Written through the core, which says nothing to compat.
    ws.core.cell('B4').value = null;
    ws.core.cell('G20').value = 'far';
    ws.core.row(30).height = 40;
    ws.core.column(20).width = 5;
    ws.core.unmerge('A10:C10');
    const live = asked();
    // The same sheet, written out and read back, is the oracle: what it
    // says is what the core holds.
    const again = await loaded(await bytesOf(wb));
    const was = again.getWorksheet('S')!;
    expect(live).toEqual([
      undefined,
      undefined,
      was.rowCount,
      was.columnCount,
      was.actualColumnCount,
      was.lastColumn?.letter,
      was.columns.length,
      was.getRow(4).cellCount,
      was.actualRowCount,
    ]);
  });

  it('keeps answering for the core when compat writes next', async () => {
    const wb = await loaded(await written());
    const ws = wb.getWorksheet('S')!;
    expect(ws.rowCount).toBe(10);
    // A core write and then a compat one, with no reading in between: the
    // compat write must not pass off what was kept as still true.
    ws.core.cell('G20').value = 'far';
    ws.getCell('A1').value = 'a1';
    expect([ws.rowCount, ws.columnCount, ws.findCell('G20')?.value]).toEqual([
      20,
      7,
      'far',
    ]);
    // The same again for a write of the sheet's own, not a cell's.
    ws.core.cell('H30').value = 'lower';
    ws.mergeCells('B1:C1');
    expect([ws.rowCount, ws.columnCount, !!ws.findRow(30)]).toEqual([
      30,
      8,
      true,
    ]);
    // And for a column's, which goes through the core column.
    ws.core.cell('I40').value = 'lower still';
    ws.getColumn(2).width = 11;
    expect([ws.rowCount, ws.columnCount]).toEqual([40, 9]);
  });

  it('sees a core write before any way of writing of its own', async () => {
    const bytes = await written();
    const ways: [string, (ws: Worksheet) => void][] = [
      ['a value', (ws) => void (ws.getCell('A1').value = 'z')],
      ['a format', (ws) => void (ws.getCell('A1').font = { bold: true })],
      ['a height', (ws) => void (ws.getRow(2).height = 25)],
      ['a width', (ws) => void (ws.getColumn(2).width = 14)],
      ['a merge', (ws) => ws.mergeCells('B1:C1')],
      ['an unmerge', (ws) => ws.unMergeCells('A10:C10')],
      ['rows out', (ws) => ws.spliceRows(1, 2)],
      ['a row in', (ws) => void ws.insertRow(1, [1, 2])],
      ['a row again', (ws) => ws.duplicateRow(2, 1, true)],
      ['the columns', (ws) => void (ws.columns = [{ width: 5 }, { width: 6 }])],
      ['a row of values', (ws) => void (ws.getRow(3).values = [1, 2, 3])],
      ['a column of values', (ws) => void (ws.getColumn(3).values = [1, 2])],
      ['a spliced row', (ws) => void ws.getRow(2).splice(1, 1, 'x')],
      [
        'a table',
        (ws) =>
          void ws.addTable({
            name: 'T',
            ref: 'E15',
            columns: [{ name: 'c' }],
            rows: [[1]],
          }),
      ],
    ];
    const told = (ws: Worksheet): unknown[] => [
      ws.rowCount,
      ws.columnCount,
      ws.actualRowCount,
      ws.actualColumnCount,
      ws.columns.length,
      ws.findRow(30)?.number,
      ws.findCell('J30')?.value,
    ];
    const wrong: string[] = [];
    for (const [what, write] of ways) {
      const wb = await loaded(bytes);
      const ws = wb.getWorksheet('S')!;
      // Read first, so there is something kept to go stale, then write
      // through the core, which says nothing, and then write compat's
      // own way: that write must not pass the stale answers on.
      expect(told(ws)).toHaveLength(7);
      ws.core.cell('J30').value = 'far';
      write(ws);
      const live = told(ws);
      const again = await loaded(await bytesOf(wb));
      const was = told(again.getWorksheet('S')!);
      if (JSON.stringify(live) !== JSON.stringify(was))
        wrong.push(
          `${what}: ${JSON.stringify(live)} not ${JSON.stringify(was)}`,
        );
    }
    expect(wrong).toEqual([]);
  });

  it('counts a merge the same, kept open or read back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').value = 1;
    // Read first, so the merge goes into what is already kept rather
    // than into a fresh walk of the cells.
    expect(ws.columnCount).toBe(2);
    ws.mergeCells('A1:A3');
    const live = [
      ws.getRow(1).dimensions,
      ws.getRow(1).actualCellCount,
      ws.actualRowCount,
      ws.rowCount,
    ];
    const again = await loaded(await bytesOf(wb));
    const was = again.getWorksheet('S')!;
    expect(live).toEqual([
      was.getRow(1).dimensions,
      was.getRow(1).actualCellCount,
      was.actualRowCount,
      was.rowCount,
    ]);
    expect(live[0]).toEqual({ min: 1, max: 1 });
  });

  it('moves the merges it holds when the rows move under them', async () => {
    const wb = await loaded(await written());
    const ws = wb.getWorksheet('S')!;
    // Read first, so what is kept is the ranges from before the splice.
    expect([ws.rowCount, !!ws.findRow(7), !!ws.findCell('B7')]).toEqual([
      10,
      false,
      false,
    ]);
    ws.spliceRows(1, 3);
    const again = await loaded(await bytesOf(wb));
    const was = again.getWorksheet('S')!;
    expect([ws.rowCount, !!ws.findRow(7), ws.findCell('B7')?.address]).toEqual([
      was.rowCount,
      !!was.findRow(7),
      was.findCell('B7')?.address,
    ]);
    expect(ws.rowCount).toBe(7);
  });
});
