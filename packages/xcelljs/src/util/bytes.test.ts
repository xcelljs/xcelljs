import { describe, expect, it } from 'vitest';

import {
  ByteReader,
  ByteWriter,
  Utf8Decoder,
  bytesEqual,
  collectStream,
  concatBytes,
  streamFromBytes,
  utf8Decode,
  utf8Encode,
} from './bytes';
import { XmlError } from './errors';

async function chunksOf(
  stream: ReadableStream<Uint8Array>,
): Promise<Uint8Array[]> {
  const chunks: Uint8Array[] = [];
  const reader = stream.getReader();
  for (let r = await reader.read(); !r.done; r = await reader.read())
    chunks.push(r.value);
  return chunks;
}

describe('utf8', () => {
  it('encodes and decodes non-ASCII text', () => {
    const bytes = utf8Encode('héllo 시트');
    expect(bytes).toEqual(
      new Uint8Array([
        0x68, 0xc3, 0xa9, 0x6c, 0x6c, 0x6f, 0x20, 0xec, 0x8b, 0x9c, 0xed, 0x8a,
        0xb8,
      ]),
    );
    expect(utf8Decode(bytes)).toBe('héllo 시트');
  });

  it('strips a leading BOM only', () => {
    expect(utf8Decode(new Uint8Array([0xef, 0xbb, 0xbf, 0x41]))).toBe('A');
    expect(utf8Decode(new Uint8Array([0x41, 0xef, 0xbb, 0xbf]))).toBe('A﻿');
    expect(utf8Decode(new Uint8Array(0))).toBe('');
  });

  it('removes one BOM and keeps any further U+FEFF as content', () => {
    const bom = [0xef, 0xbb, 0xbf];
    expect(utf8Decode(new Uint8Array([...bom, ...bom, 0x41]))).toBe('\ufeffA');
  });

  it('throws on invalid sequences', () => {
    expect(() => utf8Decode(new Uint8Array([0xc3, 0x28]))).toThrow(XmlError);
  });
});

describe('Utf8Decoder', () => {
  it('reads a character cut between two pieces', () => {
    const decoder = new Utf8Decoder();
    const [a, ...rest] = utf8Encode('시');
    expect(decoder.write(new Uint8Array([a!]))).toBe('');
    expect(decoder.write(new Uint8Array(rest))).toBe('시');
    expect(decoder.end()).toBe('');
  });

  it('refuses one that never ends', () => {
    const decoder = new Utf8Decoder();
    decoder.write(new Uint8Array([0xec]));
    expect(() => decoder.end()).toThrow(XmlError);
  });
});

describe('concatBytes / bytesEqual', () => {
  it('concatenates in order, including empty chunks', () => {
    expect(
      concatBytes([
        new Uint8Array([1, 2]),
        new Uint8Array(0),
        new Uint8Array([3]),
      ]),
    ).toEqual(new Uint8Array([1, 2, 3]));
    expect(concatBytes([])).toEqual(new Uint8Array(0));
  });

  it('compares length and content', () => {
    expect(bytesEqual(new Uint8Array([1, 2]), new Uint8Array([1, 2]))).toBe(
      true,
    );
    expect(bytesEqual(new Uint8Array(0), new Uint8Array(0))).toBe(true);
    expect(bytesEqual(new Uint8Array([1, 2]), new Uint8Array([1]))).toBe(false);
    expect(bytesEqual(new Uint8Array([1, 2]), new Uint8Array([1, 3]))).toBe(
      false,
    );
  });
});

describe('streams', () => {
  it('collects every chunk of a stream', async () => {
    const stream = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array([1]));
        controller.enqueue(new Uint8Array([2, 3]));
        controller.close();
      },
    });
    expect(await collectStream(stream)).toEqual(new Uint8Array([1, 2, 3]));
  });

  it('streams bytes as a single chunk and nothing for empty input', async () => {
    expect(await chunksOf(streamFromBytes(new Uint8Array([7, 8])))).toEqual([
      new Uint8Array([7, 8]),
    ]);
    expect(await chunksOf(streamFromBytes(new Uint8Array(0)))).toEqual([]);
  });
});

describe('ByteReader', () => {
  it('reads little-endian integers relative to the view', () => {
    const backing = new Uint8Array([
      0xaa, 0x34, 0x12, 0x78, 0x56, 0x34, 0x12, 1, 0, 0, 0, 1, 0, 0, 0,
    ]);
    const reader = new ByteReader(backing.subarray(1));
    expect(reader.bytes.byteLength).toBe(14);
    expect(reader.u16(0)).toBe(0x1234);
    expect(reader.u32(2)).toBe(0x12345678);
    expect(reader.u64(6)).toBe(2 ** 32 + 1);
  });

  it('rejects u64 values above Number.MAX_SAFE_INTEGER', () => {
    const bytes = new Uint8Array(8);
    const view = new DataView(bytes.buffer);
    view.setBigUint64(0, BigInt(Number.MAX_SAFE_INTEGER), true);
    expect(new ByteReader(bytes).u64(0)).toBe(Number.MAX_SAFE_INTEGER);
    view.setBigUint64(0, BigInt(Number.MAX_SAFE_INTEGER) + 1n, true);
    expect(() => new ByteReader(bytes).u64(0)).toThrow(
      /exceeds Number.MAX_SAFE_INTEGER/,
    );
  });

  it('throws RangeError when reading past the end', () => {
    expect(() => new ByteReader(new Uint8Array(3)).u32(0)).toThrow(RangeError);
  });
});

describe('ByteWriter', () => {
  it('writes little-endian integers and bytes', () => {
    const writer = new ByteWriter()
      .u16(0x1234)
      .u32(-1)
      .u64(2 ** 32 + 2)
      .bytes(new Uint8Array([9]));
    expect(writer.length).toBe(15);
    expect(writer.toBytes()).toEqual(
      new Uint8Array([
        0x34, 0x12, 0xff, 0xff, 0xff, 0xff, 2, 0, 0, 0, 1, 0, 0, 0, 9,
      ]),
    );
  });

  it('grows past its initial capacity, doubling as often as needed', () => {
    const writer = new ByteWriter();
    for (let i = 0; i < 20; i++) writer.u32(i); // 80 bytes: one doubling
    const big = new Uint8Array(1000).map((_, i) => i & 0xff);
    writer.bytes(big); // needs several doublings at once
    const out = writer.toBytes();
    expect(out.byteLength).toBe(1080);
    expect(new ByteReader(out).u32(76)).toBe(19);
    expect(out.subarray(80)).toEqual(big);
  });

  it('returns a copy that later writes do not change', () => {
    const writer = new ByteWriter().u16(1);
    const first = writer.toBytes();
    writer.u16(2);
    expect(first).toEqual(new Uint8Array([1, 0]));
    expect(writer.toBytes()).toEqual(new Uint8Array([1, 0, 2, 0]));
  });
});
