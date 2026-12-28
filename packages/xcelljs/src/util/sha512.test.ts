import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';

import { sha512 } from './sha512';

const hex = (bytes: Uint8Array) => Buffer.from(bytes).toString('hex');

describe('sha512', () => {
  it('matches the FIPS 180-4 examples', () => {
    expect(hex(sha512(new TextEncoder().encode('abc')))).toBe(
      'ddaf35a193617abacc417349ae20413112e6fa4e89a97ea20a9eeee64b55d39a' +
        '2192992a274fc1a836ba3c23a3feebbd454d4423643ce80e2a9ac94fa54ca49f',
    );
    expect(hex(sha512(new Uint8Array()))).toBe(
      'cf83e1357eefb8bdf1542850d66d8007d620e4050b5715dc83f4a921d36ce9ce' +
        '47d0d13c5d85f2b0ff8318d2877eec2f63b931bd47417a81a538327af927da3e',
    );
  });

  it('matches Node’s implementation across block boundaries', () => {
    for (const length of [1, 55, 111, 112, 127, 128, 129, 255, 256, 1000]) {
      const data = new Uint8Array(length);
      for (let i = 0; i < length; i++) data[i] = (i * 31 + length) & 0xff;
      expect(hex(sha512(data))).toBe(
        createHash('sha512').update(data).digest('hex'),
      );
    }
  });
});
