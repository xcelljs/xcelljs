import { describe, expect, it } from 'vitest';

import { DEFAULT_PERMISSIONS } from '../codec/protection';
import { OpcPackage } from '../opc';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { XcellError } from '../util/errors';
import { MAX_SPIN_COUNT, SPIN_COUNT } from './protection';
import { Workbook } from './workbook';

describe('sheet protection API', () => {
  it('protects, reads back and unprotects', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(ws.protection).toBeUndefined();
    ws.unprotect(); // nothing to remove
    ws.cell('A1').value = 'locked';
    ws.cell('B1').style = { protection: { locked: false } };
    // Hashed as few times as the file allows: what is watched here is
    // what the protection says, not the hashing (which has its own test).
    ws.protect({ password: 'secret', formatColumns: true, spinCount: 10 });
    const expected = {
      ...DEFAULT_PERMISSIONS,
      formatColumns: true,
      hasPassword: true,
      recordedPassword: {
        algorithm: 'SHA-512',
        hash: expect.any(String),
        salt: expect.any(String),
        spinCount: 10,
      },
    };
    expect(ws.protection).toEqual(expected);
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.protection).toEqual(expected);
    expect(back.cell('B1').style.protection).toEqual({ locked: false });
    // New permissions keep the password unless a new one is given.
    back.protect({ insertRows: true });
    expect(back.protection).toEqual({
      ...DEFAULT_PERMISSIONS,
      insertRows: true,
      hasPassword: true,
      recordedPassword: ws.protection!.recordedPassword,
    });
    back.protect({ password: '' });
    expect(back.protection!.hasPassword).toBe(false);
    back.unprotect();
    expect(back.protection).toBeUndefined();
  });

  it('refuses invalid options', () => {
    const ws = new Workbook().addSheet('S');
    expect(() => ws.protect({ sort: 'yes' as never })).toThrow(TypeError);
    expect(() => ws.protect({ password: 5 as never })).toThrow(TypeError);
    expect(() => ws.protect({ password: 'x'.repeat(256) })).toThrow(XcellError);
    expect(() => ws.protect(null as never)).toThrow(TypeError);
    expect(ws.protection).toBeUndefined();
  });
});

describe('the number of times a password is hashed', () => {
  it('is Excel’s own unless another is given', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const written = async (): Promise<string> =>
      utf8Decode(
        await (
          await OpcPackage.open(await wb.write())
        ).read('/xl/worksheets/sheet1.xml'),
      );
    ws.protect({ password: 'p' });
    expect(await written()).toContain(`spinCount="${SPIN_COUNT}"`);
    ws.protect({ password: 'p', spinCount: 10 });
    expect(await written()).toContain('spinCount="10"');
    // The file's own type is an unsigned 32-bit number.
    ws.protect({ password: 'p', spinCount: 0 });
    expect(await written()).toContain('spinCount="0"');
    for (const spinCount of [-1, 1.5, '10', MAX_SPIN_COUNT + 1])
      expect(() =>
        ws.protect({ password: 'p', spinCount: spinCount as never }),
      ).toThrow(XcellError);
  });
});

describe('a password hash a file already records', () => {
  it('protects another sheet with the same password', async () => {
    const wb = new Workbook();
    const one = wb.addSheet('One');
    one.protect({ password: 'secret', spinCount: 10 });
    const recorded = one.protection!.recordedPassword!;
    const two = wb.addSheet('Two');
    // Nothing is hashed here, so the count costs nothing.
    two.protect({ recordedPassword: recorded, formatRows: true });
    const back = await Workbook.read(await wb.write());
    expect(back.sheet('Two')!.protection).toEqual({
      ...DEFAULT_PERMISSIONS,
      formatRows: true,
      hasPassword: true,
      recordedPassword: recorded,
    });
    // Excel opens a hash it cannot have made, and one with no salt
    // (16.115.2, 2026-12-07), so neither is refused here.
    const three = wb.addSheet('Three');
    three.protect({
      recordedPassword: {
        algorithm: 'NONSENSE',
        hash: 'AAAA',
        salt: undefined,
        spinCount: 10,
      },
    });
    expect(three.protection!.recordedPassword).toEqual({
      algorithm: 'NONSENSE',
      hash: 'AAAA',
      salt: undefined,
      spinCount: 10,
    });
  });

  it('is refused when the file would say only half of it', () => {
    const ws = new Workbook().addSheet('S');
    const good = {
      algorithm: 'SHA-512',
      hash: 'AAAA',
      salt: 'BBBB',
      spinCount: 10,
    };
    // Excel drops a `<sheetProtection>` that holds only some of the
    // three and opens the sheet unprotected, rewriting the workbook as
    // it goes (16.115.2 measured, 2026-12-07: of the fifteen subsets
    // only these two kept it).
    for (const name of ['algorithm', 'hash', 'spinCount'] as const)
      expect(() =>
        ws.protect({ recordedPassword: { ...good, [name]: undefined } }),
      ).toThrow(new RegExp(`no ${name}`));
    expect(ws.protection).toBeUndefined();
  });

  it('is refused when it is not one', () => {
    const ws = new Workbook().addSheet('S');
    const good = {
      algorithm: 'SHA-512',
      hash: 'AAAA',
      salt: 'BBBB',
      spinCount: 1,
    };
    expect(() => ws.protect({ password: 'p', recordedPassword: good })).toThrow(
      /not both/,
    );
    expect(() =>
      ws.protect({ recordedPassword: { ...good, hash: 5 as never } }),
    ).toThrow(TypeError);
    expect(() =>
      ws.protect({ recordedPassword: { ...good, spinCount: -1 } }),
    ).toThrow(XcellError);
    // `hashValue` and `saltValue` are `xsd:base64Binary` in the file,
    // and that is the whole of what is asked of them: a space may
    // follow any character, and the character before the padding
    // carries only the bits that are left (XML Schema Part 2, 3.2.16).
    for (const salt of ['not base64', 'A===', 'AB==', ' AAAA'])
      expect(() => ws.protect({ recordedPassword: { ...good, salt } })).toThrow(
        /base64/,
      );
    expect(ws.protection).toBeUndefined();
  });

  it('takes every shape the schema does allow', () => {
    const good = {
      algorithm: 'SHA-512',
      hash: 'AAAA',
      salt: 'BBBB',
      spinCount: 1,
    };
    for (const salt of ['', 'QU JD', 'AQ==', 'AAE=', 'AAAA', 'AAA=']) {
      const ws = new Workbook().addSheet('S');
      ws.protect({ recordedPassword: { ...good, salt } });
      expect(ws.protection!.recordedPassword!.salt).toBe(salt);
    }
  });
});

/** A sheet protected with Excel's old 16-bit password records no hash. */
describe('the legacy password attribute', () => {
  it('says a password is set without one to copy', async () => {
    const wb = new Workbook();
    wb.addSheet('S').protect({});
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part)).replace(
          '<sheetProtection',
          '<sheetProtection password="CC1A"',
        ),
      ),
      pkg.contentTypeOf(part)!,
    );
    const back = (await Workbook.read(await pkg.write())).sheet('S')!;
    expect(back.protection!.hasPassword).toBe(true);
    expect(back.protection!.recordedPassword).toBeUndefined();
  });

  it('reads a hash the file only half writes', async () => {
    const wb = new Workbook();
    wb.addSheet('S').protect({});
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    // Excel opens this and shows the sheet protected (16.115.2
    // measured, 2026-12-07), so it is read rather than refused.
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part)).replace(
          '<sheetProtection',
          '<sheetProtection algorithmName="SHA-512"',
        ),
      ),
      pkg.contentTypeOf(part)!,
    );
    const back = (await Workbook.read(await pkg.write())).sheet('S')!;
    // What the file does not say, the recorded password does not say
    // either: a `hashValue=""` nobody wrote would make a copy of this
    // sheet look password-protected when this one is not.
    expect(back.protection!.hasPassword).toBe(false);
    expect(back.protection!.recordedPassword).toEqual({
      algorithm: 'SHA-512',
      hash: undefined,
      salt: undefined,
      spinCount: undefined,
    });
  });
});
