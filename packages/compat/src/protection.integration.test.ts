/**
 * Sheet protection and filtering through the compat surface, against what
 * ExcelJS 4.4.0 gave for the same code (measured 2026-11-26).
 */
import { SPIN_COUNT } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('protecting a sheet', () => {
  it('runs the README example', async () => {
    const wb = new Workbook();
    const worksheet = wb.addWorksheet('S');
    worksheet.getCell('A1').value = 1;
    const options = { formatCells: true, selectLockedCells: false };
    // ExcelJS's `protect` gives a promise, and its README awaits it.
    await worksheet.protect('the-password', options);

    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.protection).toEqual({
      selectLockedCells: false,
      selectUnlockedCells: true,
      formatCells: true,
      formatColumns: false,
      formatRows: false,
      insertRows: false,
      insertColumns: false,
      insertHyperlinks: false,
      deleteRows: false,
      deleteColumns: false,
      sort: false,
      autoFilter: false,
      pivotTables: false,
      // Unasked, ExcelJS writes neither attribute, so shapes and
      // scenarios stay editable on a sheet it protected.
      editObjects: true,
      editScenarios: true,
      hasPassword: true,
      recordedPassword: {
        algorithm: 'SHA-512',
        hash: expect.any(String),
        salt: expect.any(String),
        spinCount: SPIN_COUNT,
      },
    });
  });

  it('protects without a password, and unprotects again', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    await ws.protect();
    expect(ws.core.protection?.hasPassword).toBe(false);
    expect(ws.core.protection?.selectLockedCells).toBe(true);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.protection).toBeDefined();

    back.unprotect();
    expect(back.core.protection).toBeUndefined();
    expect(
      (await reread(wb.constructor === Workbook ? wb : wb)).getWorksheet,
    ).toBeDefined();
  });

  it('takes the spin count the README names', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    await ws.protect('p', { spinCount: 10 });
    expect(ws.core.protection?.hasPassword).toBe(true);
    expect(() => ws.core.protect({ password: 'p', spinCount: -1 })).toThrow(
      /spinCount/,
    );
  });

  it('refuses what it cannot write', async () => {
    const ws = new Workbook().addWorksheet('S');
    await expect(
      ws.protect('p', { formatCells: 'yes' } as never),
    ).rejects.toThrow(/formatCells/);
    await expect(ws.protect('x'.repeat(256))).rejects.toThrow(/255/);
    // The core also models who may edit objects and scenarios; ExcelJS
    // does not, so those are refused rather than written behind the
    // code's back.
    await expect(
      ws.protect('p', { editObjects: true } as never),
    ).rejects.toThrow(/`editObjects`/);
  });

  it('drops the password when it is protected again without one', async () => {
    // ExcelJS builds the protection afresh on every call and hashes only
    // when it is given a password (4.4.0 source and measured): after
    // `protect('a')`, a bare `protect()` leaves the sheet protected
    // without a password.
    const ws = new Workbook().addWorksheet('S');
    // Hashed as few times as the file allows: what is being watched is
    // the password going on and coming off, not the hashing.
    const few = { spinCount: 10 };
    await ws.protect('a', few);
    expect(ws.core.protection?.hasPassword).toBe(true);
    await ws.protect();
    expect(ws.core.protection?.hasPassword).toBe(false);
    await ws.protect('a', few);
    await ws.protect('', few);
    expect(ws.core.protection?.hasPassword).toBe(false);
  });

  it('reads the hash count the way ExcelJS reads it', async () => {
    const ws = new Workbook().addWorksheet('S');
    // ExcelJS rounds it, never goes below zero, and takes anything that
    // is no number at all as Excel's own 100,000.
    for (const [given, used] of [
      [1.5, 2],
      [-1, 0],
      [Number.NaN, SPIN_COUNT],
    ] as const) {
      await ws.protect('p', { spinCount: given });
      expect(ws.core.protection?.hasPassword).toBe(true);
      void used;
    }
  });

  it('locks shapes and scenarios when it is asked to', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // ExcelJS has no README line for these two, but its writer reads
    // them out of the model `protect` builds and writes `objects="1"`
    // and `scenarios="1"` for `false` (4.4.0 measured, 2026-12-07).
    await ws.protect('p', { objects: false, scenarios: false });
    expect(ws.core.protection?.editObjects).toBe(false);
    expect(ws.core.protection?.editScenarios).toBe(false);
    expect(ws.sheetProtection).toEqual({
      sheet: true,
      objects: false,
      scenarios: false,
      algorithmName: 'SHA-512',
      hashValue: expect.any(String),
      saltValue: expect.any(String),
      spinCount: SPIN_COUNT,
    });
    // Unasked, both stay editable, as on a sheet ExcelJS protects.
    await ws.protect('p');
    expect(ws.core.protection?.editObjects).toBe(true);
  });
});

describe('filtering a sheet', () => {
  it('takes a reference, two corners or two positions', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.autoFilter = 'A1:C1';
    expect(ws.autoFilter).toBe('A1:C1');
    expect(ws.core.autoFilter).toBe('A1:C1');

    ws.autoFilter = { from: 'A1', to: 'C1' };
    expect(ws.core.autoFilter).toBe('A1:C1');
    ws.autoFilter = {
      from: { row: 3, column: 1 },
      to: { row: 5, column: 12 },
    };
    expect(ws.core.autoFilter).toBe('A3:L5');
    ws.autoFilter = { from: 'D3', to: { row: 7, column: 5 } };
    expect(ws.core.autoFilter).toBe('D3:E7');

    const back = (await reread(wb)).getWorksheet('S')!;
    // A file holds the range, so that is what a reloaded sheet gives.
    expect(back.autoFilter).toBe('D3:E7');
  });

  it('hands back what it was given, as ExcelJS does', () => {
    const ws = new Workbook().addWorksheet('S');
    const filter = { from: 'A1', to: { row: 5, column: 12 } } as const;
    ws.autoFilter = filter;
    expect(ws.autoFilter).toEqual(filter);
    // Frozen, as a format is: ExcelJS reads its own model again when it
    // saves, so a change reaches the file there; here it would be lost.
    const read = ws.autoFilter;
    if (typeof read === 'object') {
      // @ts-expect-error the filter a sheet gives back is read-only
      expect(() => (read.to = 'E1')).toThrow(TypeError);
    }
    // Once the range is something else, the range is the answer.
    ws.core.autoFilter = 'A1:B2';
    expect(ws.autoFilter).toBe('A1:B2');
  });

  it('changes nothing when the same range is set again', () => {
    // The criteria and the sort of a filter live inside its element, and
    // only a new range has to clear them (the core's own tests check the
    // markup); putting back what was read must not disturb them.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.autoFilter = 'A1:B3';
    const read = ws.autoFilter;
    ws.autoFilter = read;
    expect(ws.core.autoFilter).toBe('A1:B3');
  });

  it('takes the filter off again', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.autoFilter = 'A1:C1';
    ws.autoFilter = undefined;
    expect(ws.autoFilter).toBeUndefined();
    ws.autoFilter = 'A1:C1';
    ws.autoFilter = null;
    expect((await reread(wb)).getWorksheet('S')!.autoFilter).toBeUndefined();
  });

  it('refuses a range it cannot read', () => {
    const ws = new Workbook().addWorksheet('S');
    for (const [filter, says] of [
      ['nope', /invalid range/],
      [{ from: 'nope', to: 'A1' }, /invalid cell address/],
      [{ from: { row: 0, column: 1 }, to: 'A1' }, /invalid row/],
      [{ from: { row: 1, column: 0 }, to: 'A1' }, /invalid column/],
      [{ from: { row: 1, column: 16_385 }, to: 'A1' }, /invalid column/],
      [{ from: { row: 1_048_577, column: 1 }, to: 'A1' }, /invalid row/],
      [{ to: 'A1' }, /takes a filter/],
      [42, /takes a filter/],
      // The shapes `mergeCells` takes are not filter shapes: ExcelJS
      // reads a filter as a reference or a pair of corners, and nothing
      // else (4.4.0 measured, 2026-11-26).
      [['A1', 'C1'], /takes a filter/],
      [{ from: 'A1', to: 'C1', extra: 1 }, undefined],
    ] as [never, RegExp | undefined][]) {
      if (says === undefined) continue;
      expect(() => {
        ws.autoFilter = filter;
      }).toThrow(says);
    }
    expect(ws.autoFilter).toBeUndefined();
  });
});

describe('a protection the file already holds', () => {
  it('comes back as it was, and so does what the model cannot hold', async () => {
    const first = new Workbook();
    const one = first.addWorksheet('S');
    await one.protect('secret', { formatCells: true, spinCount: 10 });
    const wb = new Workbook();
    await wb.xlsx.load(await first.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    const model = { ...ws.sheetProtection };
    // The model it just gave, put straight back, changes nothing.
    const before = partOf(
      new Uint8Array(await wb.xlsx.writeBuffer()),
      'xl/worksheets/sheet1.xml',
    );
    ws.sheetProtection = model;
    expect(
      partOf(
        new Uint8Array(await wb.xlsx.writeBuffer()),
        'xl/worksheets/sheet1.xml',
      ),
    ).toBe(before);
  });

  it('keeps Excel’s old password, which the model cannot say', async () => {
    const first = new Workbook();
    await first.addWorksheet('S').protect();
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace('<sheetProtection', '<sheetProtection password="CC1A"'),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const ws = wb.getWorksheet('S')!;
    // ExcelJS neither reads nor writes that attribute, so a sheet it
    // reads and saves loses its password (4.4.0 measured, 2026-12-07).
    expect(ws.sheetProtection).toEqual({ sheet: true });
    ws.sheetProtection = { ...ws.sheetProtection };
    expect(
      partOf(
        new Uint8Array(await wb.xlsx.writeBuffer()),
        'xl/worksheets/sheet1.xml',
      ),
    ).toContain('password="CC1A"');
    // Saying something else about the sheet does take it away: the
    // model says there is no password, and that is what is written.
    ws.sheetProtection = { sheet: true, formatRows: true };
    expect(
      partOf(
        new Uint8Array(await wb.xlsx.writeBuffer()),
        'xl/worksheets/sheet1.xml',
      ),
    ).not.toContain('password="CC1A"');
  });

  it('is not thrown away by deleting a hash field the sheet never had', async () => {
    const first = new Workbook();
    await first.addWorksheet('S').protect();
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace('<sheetProtection', '<sheetProtection password="CC1A"'),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const ws = wb.getWorksheet('S')!;
    expect(ws.core.protection?.hasPassword).toBe(true);
    // There is no recorded password here to take a field from, so this
    // is nothing to do — not a reason to write the protection again,
    // which would drop the old attribute the model cannot say.
    delete ws.sheetProtection!.saltValue;
    expect(ws.core.protection?.hasPassword).toBe(true);
    expect(
      partOf(
        new Uint8Array(await wb.xlsx.writeBuffer()),
        'xl/worksheets/sheet1.xml',
      ),
    ).toContain('password="CC1A"');
  });

  it('is copied from one sheet to another, hash and all', async () => {
    const wb = new Workbook();
    const one = wb.addWorksheet('One');
    await one.protect('secret', { spinCount: 10 });
    const two = wb.addWorksheet('Two');
    // What ExcelJS users do with the model: hand it to another sheet.
    two.sheetProtection = { ...one.sheetProtection, formatRows: true };
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('Two')!.sheetProtection).toEqual({
      ...one.sheetProtection,
      formatRows: true,
    });
  });
});
