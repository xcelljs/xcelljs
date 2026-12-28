/**
 * Slicing-by-8 tables: `TABLE[k * 256 + n]` is the CRC of byte `n` followed by
 * `k` zero bytes, so eight input bytes are folded in per step.
 */
const TABLE = (() => {
  const table = new Uint32Array(8 * 256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  for (let n = 0; n < 256; n++) {
    let c = table[n]!;
    for (let k = 1; k < 8; k++) {
      c = table[c & 0xff]! ^ (c >>> 8);
      table[k * 256 + n] = c;
    }
  }
  return table;
})();

/** Incremental CRC-32 (IEEE 802.3), as used by ZIP. */
export class Crc32 {
  private crc = 0xffffffff;

  update(bytes: Uint8Array): this {
    const t = TABLE;
    let crc = this.crc;
    let i = 0;
    for (const end = bytes.length - 7; i < end; i += 8) {
      const a =
        crc ^
        (bytes[i]! |
          (bytes[i + 1]! << 8) |
          (bytes[i + 2]! << 16) |
          (bytes[i + 3]! << 24));
      crc =
        t[1792 + (a & 0xff)]! ^
        t[1536 + ((a >>> 8) & 0xff)]! ^
        t[1280 + ((a >>> 16) & 0xff)]! ^
        t[1024 + (a >>> 24)]! ^
        t[768 + bytes[i + 4]!]! ^
        t[512 + bytes[i + 5]!]! ^
        t[256 + bytes[i + 6]!]! ^
        t[bytes[i + 7]!]!;
    }
    for (; i < bytes.length; i++)
      crc = t[(crc ^ bytes[i]!) & 0xff]! ^ (crc >>> 8);
    this.crc = crc;
    return this;
  }

  digest(): number {
    return (this.crc ^ 0xffffffff) >>> 0;
  }
}

export function crc32(bytes: Uint8Array): number {
  return new Crc32().update(bytes).digest();
}
