import { describe, expect, it } from 'vitest';

import { Spelling } from './namespace';
import {
  DEFAULT_PERMISSIONS,
  base64,
  hashPassword,
  passwordAttributes,
  readSheetProtection,
  writeSheetProtection,
} from './protection';

const ns = Spelling.DEFAULT;
const salt = Uint8Array.from({ length: 16 }, (_, i) => i);

describe('password hash', () => {
  // Known answers computed with exceljs 4.4.0 (apps/bench), which follows
  // the same ISO/IEC 29500 algorithm through Node's crypto.
  it('matches exceljs', () => {
    expect(base64(salt)).toBe('AAECAwQFBgcICQoLDA0ODw==');
    expect(base64(hashPassword('secret', salt, 100_000))).toBe(
      'M5SOVnbQG4SHyBnRVAYzAx8mPtxyyzMuWxcMv7tkyFO3MBXX9OJjklwPglNHdoHVkKPm4MPfUblqHmAsXfF5HA==',
    );
    expect(base64(hashPassword('비밀 pw', salt, 1000))).toBe(
      'XhLH2VlpAHizxATPRXXqcLAdQmwUbmwpEeQN0h6P4gmD1rRujeD9kNkxLnwafQSL5uuB+WjZHjT/wAj3MQXPiA==',
    );
    expect(base64(hashPassword('', salt, 1))).toBe(
      'NAzGLnqfyKT+ZLT0ABJLK34FhxkUdnYIKTHP3Xki/QgMWlCmyCVQ1q2MNGTRsXljyZn8Q3hwiwagmMgjW0VABQ==',
    );
  });

  it('encodes base64 with padding', () => {
    const bytes = new TextEncoder().encode('Man');
    expect(base64(bytes)).toBe('TWFu');
    expect(base64(bytes.subarray(0, 2))).toBe('TWE=');
    expect(base64(bytes.subarray(0, 1))).toBe('TQ==');
    expect(base64(new Uint8Array([0xff, 0xfe, 0xfd]))).toBe('//79');
  });

  it('records a new password with a fresh salt', () => {
    const a = new Map(passwordAttributes('pw', 10));
    const b = new Map(passwordAttributes('pw', 10));
    expect(a.get('algorithmName')).toBe('SHA-512');
    expect(a.get('spinCount')).toBe('10');
    expect(a.get('saltValue')).not.toBe(b.get('saltValue'));
    expect(a.get('hashValue')).toHaveLength(88);
  });
});

describe('sheet protection', () => {
  it('reads permissions with the schema defaults', () => {
    expect(readSheetProtection(undefined)).toBeUndefined();
    expect(
      readSheetProtection('<sheetProtection objects="1"/>'),
    ).toBeUndefined();
    expect(
      readSheetProtection(
        '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0" selectLockedCells="1"/>',
      ),
    ).toEqual({
      permissions: {
        ...DEFAULT_PERMISSIONS,
        formatCells: true,
        selectLockedCells: false,
      },
      hasPassword: false,
    });
    // With no attributes, objects and scenarios stay editable.
    expect(
      readSheetProtection('<sheetProtection sheet="true"/>'),
    ).toMatchObject({
      permissions: { editObjects: true, editScenarios: true, sort: false },
    });
    expect(
      readSheetProtection('<sheetProtection sheet="1" password="CC3D"/>')!
        .hasPassword,
    ).toBe(true);
  });

  it('writes what Excel writes for its defaults', () => {
    expect(
      writeSheetProtection(undefined, ns, DEFAULT_PERMISSIONS, undefined),
    ).toBe('<sheetProtection sheet="1" objects="1" scenarios="1"/>');
    expect(
      writeSheetProtection(
        undefined,
        new Spelling('x', false, 'r'),
        {
          ...DEFAULT_PERMISSIONS,
          selectLockedCells: false,
          sort: true,
          editObjects: true,
        },
        undefined,
      ),
    ).toBe(
      '<x:sheetProtection sheet="1" selectLockedCells="1" sort="0" scenarios="1"/>',
    );
  });

  it('keeps or replaces the password and other attributes', () => {
    const legacy =
      '<sheetProtection password="CC3D" sheet="1" z:k="v" formatRows="0"/>';
    // Changing only permissions keeps the recorded password.
    const kept = writeSheetProtection(
      legacy,
      ns,
      DEFAULT_PERMISSIONS,
      undefined,
    );
    expect(kept).toBe(
      '<sheetProtection password="CC3D" sheet="1" z:k="v" objects="1" scenarios="1"/>',
    );
    const replaced = writeSheetProtection(
      legacy,
      ns,
      DEFAULT_PERMISSIONS,
      'new',
      5,
    );
    expect(replaced).not.toContain('password=');
    expect(replaced).toMatch(
      /algorithmName="SHA-512" hashValue="[^"]+" saltValue="[^"]+" spinCount="5"/,
    );
    expect(replaced).toContain('z:k="v"');
    const removed = writeSheetProtection(replaced, ns, DEFAULT_PERMISSIONS, '');
    expect(removed).toBe(
      '<sheetProtection sheet="1" z:k="v" objects="1" scenarios="1"/>',
    );
  });
});
