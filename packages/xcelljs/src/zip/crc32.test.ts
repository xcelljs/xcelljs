import { describe, expect, it } from 'vitest';

import { utf8Encode } from '../util/bytes';
import { Crc32, crc32 } from './crc32';

describe('crc32', () => {
  it('matches the standard CRC-32 check value', () => {
    expect(crc32(utf8Encode('123456789'))).toBe(0xcbf43926);
  });

  it('returns 0 for empty input', () => {
    expect(crc32(new Uint8Array(0))).toBe(0);
  });

  it('returns an unsigned value for bytes that set the high bit', () => {
    const value = crc32(new Uint8Array([0xff, 0xff, 0xff, 0xff]));
    expect(value).toBe(0xffffffff);
    expect(
      crc32(utf8Encode('The quick brown fox jumps over the lazy dog')),
    ).toBe(0x414fa339);
  });

  it('gives the same result when fed incrementally', () => {
    const bytes = utf8Encode('hello, incremental world');
    const crc = new Crc32();
    expect(crc.update(bytes.subarray(0, 7))).toBe(crc);
    crc.update(new Uint8Array(0)).update(bytes.subarray(7));
    expect(crc.digest()).toBe(crc32(bytes));
    // digest() does not reset or alter the running state.
    expect(crc.digest()).toBe(crc32(bytes));
  });

  it('matches a bytewise reference at every length and split', () => {
    const reference = (bytes: Uint8Array): number => {
      let crc = 0xffffffff;
      for (const b of bytes) {
        crc ^= b;
        for (let k = 0; k < 8; k++)
          crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
      }
      return (crc ^ 0xffffffff) >>> 0;
    };
    const bytes = new Uint8Array(67).map((_, i) => (i * 151 + 7) & 0xff);
    for (let n = 0; n <= bytes.length; n++) {
      const part = bytes.subarray(0, n);
      expect(crc32(part)).toBe(reference(part));
      const split = new Crc32()
        .update(part.subarray(0, n >> 1))
        .update(part.subarray(n >> 1));
      expect(split.digest()).toBe(reference(part));
    }
  });
});
