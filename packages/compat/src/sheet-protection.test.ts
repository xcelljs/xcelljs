/**
 * A sheet's protection through ExcelJS's own `ws.sheetProtection`,
 * against what ExcelJS 4.4.0 answered for the same calls (measured
 * 2026-12-07).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('a sheet’s protection', () => {
  it('is nothing until the sheet is protected', async () => {
    const ws = sheet();
    // ExcelJS says `null` here; compat says `undefined`, as it does
    // everywhere it has nothing to give (apps/docs/migration.md).
    expect(ws.sheetProtection).toBeUndefined();
    await ws.protect();
    expect(ws.sheetProtection).toEqual({ sheet: true });
    ws.unprotect();
    expect(ws.sheetProtection).toBeUndefined();
  });

  it('says only what the file does not say by itself', async () => {
    const ws = sheet();
    await ws.protect('secret', { formatCells: true, spinCount: 10 });
    // What ExcelJS gives for the same calls once the file is read
    // again: the permissions that differ from the file's own default,
    // and the hash, in this order.
    expect(JSON.stringify(ws.sheetProtection)).toBe(
      JSON.stringify({
        sheet: true,
        formatCells: true,
        algorithmName: 'SHA-512',
        hashValue: ws.sheetProtection!.hashValue,
        saltValue: ws.sheetProtection!.saltValue,
        spinCount: 10,
      }),
    );
    // Spread, the keys are the ones ExcelJS's **reloaded** model has,
    // in its order — the ones it leaves out of the model are there
    // holding nothing, as they are there. Nothing of the handle itself
    // shows: ExcelJS hands over a plain model, and code spreads it.
    expect(Object.keys({ ...ws.sheetProtection }).join(',')).toBe(
      'sheet,objects,scenarios,selectLockedCells,selectUnlockedCells,' +
        'formatCells,formatColumns,formatRows,insertColumns,insertRows,' +
        'insertHyperlinks,deleteColumns,deleteRows,sort,autoFilter,' +
        'pivotTables,algorithmName,hashValue,saltValue,spinCount',
    );
  });

  it('is a handle on the sheet, as ExcelJS’s model is', async () => {
    const ws = sheet();
    await ws.protect('p', { spinCount: 10 });
    const hash = ws.sheetProtection!.hashValue;
    ws.sheetProtection!.formatColumns = true;
    expect(ws.core.protection?.formatColumns).toBe(true);
    // Changing one thing keeps the rest, the password included.
    expect(ws.sheetProtection!.hashValue).toBe(hash);
    ws.sheetProtection!.objects = false;
    expect(ws.core.protection?.editObjects).toBe(false);
    // A password may be copied field by field, as ExcelJS allows.
    ws.sheetProtection!.hashValue = 'AAAA';
    expect(ws.core.protection?.recordedPassword?.hash).toBe('AAAA');
    expect(ws.core.protection?.recordedPassword?.algorithm).toBe('SHA-512');
    // The hash is base64 in the file, so nothing else goes in it.
    expect(() => {
      ws.sheetProtection!.hashValue = 'not base64';
    }).toThrow(/base64/);
    // `sheet` turns it off and on.
    ws.sheetProtection!.sheet = false;
    expect(ws.sheetProtection).toBeUndefined();
    expect(() => {
      (ws as unknown as { sheetProtection: unknown }).sheetProtection = {
        sheet: true,
      };
    }).not.toThrow();
    expect(ws.sheetProtection).toEqual({ sheet: true });
    ws.sheetProtection!.sheet = true;
    expect(ws.sheetProtection).toEqual({ sheet: true });
  });

  it('refuses what is not a permission', async () => {
    const ws = sheet();
    await ws.protect('p');
    const assign = (value: unknown): void => {
      (ws as unknown as { sheetProtection: unknown }).sheetProtection = value;
    };
    // ExcelJS keeps whatever it is handed and makes sense of it when it
    // writes, so `true` and `'x'` go in and unknown keys are dropped.
    expect(() => assign(true)).toThrow(/must be an object/);
    expect(() => assign({ sheet: true, nonsense: 1 })).toThrow(/no `nonsense`/);
    expect(() => assign({ sheet: true, sort: 'yes' })).toThrow(/true or false/);
    expect(() => assign({ sheet: true, hashValue: 5 })).toThrow(
      /must be a string/,
    );
    expect(() => {
      ws.sheetProtection!.sort = 'yes' as never;
    }).toThrow(/true or false/);
    // None of that reached the sheet.
    expect(ws.sheetProtection!.sort).toBeUndefined();
    expect(ws.sheetProtection!.hashValue).toEqual(expect.any(String));
  });

  it('takes a whole model, and what it leaves out goes', async () => {
    const ws = sheet();
    await ws.protect('p', { formatCells: true });
    ws.sheetProtection = { sheet: true, formatRows: true };
    // The password goes with everything else the model does not say —
    // ExcelJS writes the model it is handed and nothing more.
    expect(ws.sheetProtection).toEqual({ sheet: true, formatRows: true });
    expect(ws.core.protection?.hasPassword).toBe(false);
    // Anything but a protected sheet is no protection at all.
    for (const value of [null, undefined, {}, { sheet: false }] as const) {
      ws.sheetProtection = { sheet: true };
      ws.sheetProtection = value;
      expect(ws.sheetProtection).toBeUndefined();
    }
  });

  it('is refused once a streaming sheet is committed', async () => {
    const ws = sheet();
    await ws.protect('p');
    (ws as unknown as { streamedDone: boolean }).streamedDone = true;
    expect(() => {
      ws.sheetProtection = { sheet: true };
    }).toThrow(/already committed/);
    expect(() => {
      ws.sheetProtection!.sort = true;
    }).toThrow(/already committed/);
  });
});

describe('a handle kept from before', () => {
  it('still says what the sheet says now', async () => {
    const ws = sheet();
    await ws.protect('p');
    const handle = ws.sheetProtection!;
    ws.unprotect();
    // ExcelJS has no handle to keep here — its model is gone — so this
    // answers for the sheet as it is now, not as it was.
    expect(handle.sheet).toBeUndefined();
    expect(handle.formatRows).toBeUndefined();
    // Writing through it protects the sheet again, from the file's own
    // defaults, as assigning a model would.
    handle.sort = true;
    expect(ws.sheetProtection).toEqual({ sheet: true, sort: true });
  });

  it('takes a whole password onto a sheet without one, not a field of it', async () => {
    const ws = sheet();
    await ws.protect();
    expect(ws.core.protection?.hasPassword).toBe(false);
    // ExcelJS lets a model be built up a field at a time and writes
    // whatever it ends up with. Excel drops a `<sheetProtection>` that
    // names only some of algorithm, hash and spinCount, so the first
    // field alone has nowhere to go (16.115.2 measured, 2026-12-07).
    expect(() => {
      ws.sheetProtection!.hashValue = 'AAAA';
    }).toThrow(/no algorithm/);
    expect(ws.core.protection?.hasPassword).toBe(false);
    // The whole thing at once is the way, and the salt may be left out.
    ws.sheetProtection = {
      sheet: true,
      algorithmName: 'SHA-512',
      hashValue: 'AAAA',
      spinCount: 10,
    };
    expect(ws.sheetProtection).toEqual({
      sheet: true,
      algorithmName: 'SHA-512',
      hashValue: 'AAAA',
      saltValue: undefined,
      spinCount: 10,
    });
    // With all three there, the salt may be set on its own.
    ws.sheetProtection!.saltValue = 'BBBB';
    expect(ws.sheetProtection!.saltValue).toBe('BBBB');
  });
});

describe('a field deleted from the model', () => {
  it('goes from the file too, not just from the answer', async () => {
    const ws = sheet();
    await ws.protect('p', { formatRows: true });
    delete ws.sheetProtection!.formatRows;
    // ExcelJS writes the model it is handed, so a deleted key leaves
    // the attribute out and the file no longer allows it (4.4.0).
    expect(ws.core.protection?.formatRows).toBe(false);
    expect(ws.sheetProtection!.formatRows).toBeUndefined();
    // The password is not touched by that.
    expect(ws.core.protection?.hasPassword).toBe(true);
  });

  it('takes nothing away from a sheet that has no password', async () => {
    const ws = sheet();
    await ws.protect();
    delete ws.sheetProtection!.saltValue;
    expect(ws.sheetProtection).toEqual({ sheet: true });
    expect(ws.core.protection?.hasPassword).toBe(false);
  });

  it('leaves the salt out but keeps the rest of the password whole', async () => {
    const ws = sheet();
    await ws.protect('p', { spinCount: 10 });
    // Excel opens a hash with no salt, so that field may go on its own.
    delete ws.sheetProtection!.saltValue;
    expect(ws.sheetProtection!.saltValue).toBeUndefined();
    expect(ws.core.protection?.hasPassword).toBe(true);
    // The other three it needs together, so none of them goes alone.
    for (const name of ['algorithmName', 'hashValue', 'spinCount'] as const)
      expect(() => {
        delete ws.sheetProtection![name];
      }).toThrow(/together/);
    expect(ws.core.protection?.hasPassword).toBe(true);
    // Assigning a model without them is how a password is taken away.
    ws.sheetProtection = { sheet: true };
    expect(ws.sheetProtection).toEqual({ sheet: true });
    expect(ws.core.protection?.hasPassword).toBe(false);
  });

  it('is the protection itself for `sheet`, and nothing for a name', async () => {
    const ws = sheet();
    await ws.protect('p');
    delete (ws.sheetProtection as unknown as Record<string, unknown>).nonsense;
    expect(ws.sheetProtection).toBeDefined();
    // A symbol was never a field of ExcelJS's model either.
    delete (ws.sheetProtection as unknown as Record<symbol, unknown>)[
      Symbol.iterator
    ];
    expect(ws.sheetProtection).toBeDefined();
    delete ws.sheetProtection!.sheet;
    expect(ws.sheetProtection).toBeUndefined();
  });
});

describe('a password the model says only half of', () => {
  it('is refused rather than half written', async () => {
    const wb = new Workbook();
    const one = wb.addWorksheet('One');
    await one.protect('p', { spinCount: 10 });
    const half = { ...one.sheetProtection };
    delete half.hashValue;
    const two = wb.addWorksheet('Two');
    // Filling the gap in with `hashValue=""` would make this sheet say
    // it has a password when the model names none; writing the gap out
    // as it stands would give Excel a protection it drops. So neither.
    expect(() => {
      two.sheetProtection = half;
    }).toThrow(/no hash/);
    expect(two.sheetProtection).toBeUndefined();
    // The whole hash copies over, as it did before.
    two.sheetProtection = { ...one.sheetProtection };
    expect(two.sheetProtection).toEqual(one.sheetProtection);
    expect(two.core.protection?.hasPassword).toBe(true);
  });
});
