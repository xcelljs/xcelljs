import { describe, expect, it } from 'vitest';

import {
  DOS_EPOCH,
  DOS_MAX,
  SIG_CENTRAL_DIR,
  SIG_DATA_DESCRIPTOR,
  SIG_END_OF_CENTRAL_DIR,
  SIG_LOCAL_FILE,
  SIG_ZIP64_END_OF_CENTRAL_DIR,
  SIG_ZIP64_LOCATOR,
  fromDosDateTime,
  toDosDateTime,
} from './format';

function ascii(signature: number): string {
  const bytes = new Uint8Array(4);
  new DataView(bytes.buffer).setUint32(0, signature, true);
  return String.fromCharCode(...bytes);
}

describe('signatures', () => {
  it('spell the APPNOTE magic numbers in little-endian order', () => {
    expect(ascii(SIG_LOCAL_FILE)).toBe('PK\x03\x04');
    expect(ascii(SIG_CENTRAL_DIR)).toBe('PK\x01\x02');
    expect(ascii(SIG_END_OF_CENTRAL_DIR)).toBe('PK\x05\x06');
    expect(ascii(SIG_ZIP64_END_OF_CENTRAL_DIR)).toBe('PK\x06\x06');
    expect(ascii(SIG_ZIP64_LOCATOR)).toBe('PK\x06\x07');
    expect(ascii(SIG_DATA_DESCRIPTOR)).toBe('PK\x07\x08');
  });
});

describe('DOS timestamps', () => {
  // Local-time constructors: DOS timestamps carry no time zone.
  it('round-trips a local date with even seconds', () => {
    const date = new Date(2024, 1, 29, 13, 45, 58);
    const dos = toDosDateTime(date);
    expect(dos.date).toBe((44 << 9) | (2 << 5) | 29);
    expect(dos.time).toBe((13 << 11) | (45 << 5) | 29);
    expect(fromDosDateTime(dos.date, dos.time)).toEqual(date);
  });

  it('rounds odd seconds down to two-second precision', () => {
    const dos = toDosDateTime(new Date(2000, 0, 1, 0, 0, 59));
    expect(fromDosDateTime(dos.date, dos.time)).toEqual(
      new Date(2000, 0, 1, 0, 0, 58),
    );
  });

  it('decodes the epoch as 1980-01-01 00:00:00', () => {
    expect(DOS_EPOCH).toEqual({ date: 0x21, time: 0 });
    expect(fromDosDateTime(DOS_EPOCH.date, DOS_EPOCH.time)).toEqual(
      new Date(1980, 0, 1, 0, 0, 0),
    );
  });

  it('clamps dates before 1980 to the epoch', () => {
    expect(toDosDateTime(new Date(1979, 11, 31, 23, 59, 59))).toBe(DOS_EPOCH);
    expect(toDosDateTime(new Date(1980, 0, 1))).toEqual(DOS_EPOCH);
  });

  it('clamps dates after 2107 instead of wrapping the 7-bit year', () => {
    const last = new Date(2107, 11, 31, 23, 59, 58);
    expect(toDosDateTime(last)).toEqual(DOS_MAX);
    expect(toDosDateTime(new Date(2108, 0, 1))).toBe(DOS_MAX);
    expect(fromDosDateTime(DOS_MAX.date, DOS_MAX.time)).toEqual(last);
    // Every field fits the u16 written to the header.
    expect(DOS_MAX.date).toBeLessThanOrEqual(0xffff);
    expect(DOS_MAX.time).toBeLessThanOrEqual(0xffff);
  });
});
