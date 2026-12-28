import type { RandomAccessSource } from './source';

import { describe, expect, it } from 'vitest';

import { U16_ENTRIES, manyEntries } from '../testing/zip';
import {
  collectStream,
  concatBytes,
  streamFromBytes,
  utf8Decode,
  utf8Encode,
} from '../util/bytes';
import { ZipError } from '../util/errors';
import { ZipReader, ZipWriter, zipToBytes } from './index';

function text(value: string): Uint8Array {
  return utf8Encode(value);
}

async function writeWith(
  build: (writer: ZipWriter) => Promise<void>,
): Promise<Uint8Array> {
  const writer = new ZipWriter();
  const result = collectStream(writer.readable);
  await build(writer);
  await writer.close();
  return result;
}

describe('ZipWriter + ZipReader', () => {
  it('round-trips in-memory entries in order', async () => {
    const big = text('<row>'.repeat(10_000));
    const bytes = await zipToBytes([
      ['[Content_Types].xml', text('<Types/>')],
      ['xl/workbook.xml', big],
      ['empty.bin', new Uint8Array(0)],
    ]);
    const zip = await ZipReader.open(bytes);
    expect(zip.entries.map((e) => e.name)).toEqual([
      '[Content_Types].xml',
      'xl/workbook.xml',
      'empty.bin',
    ]);
    expect(utf8Decode(await zip.get('xl/workbook.xml')!.bytes())).toBe(
      '<row>'.repeat(10_000),
    );
    expect(zip.get('xl/workbook.xml')!.method).toBe(8);
    expect(zip.get('[Content_Types].xml')!.method).toBe(0); // too small to benefit from deflate
    expect(await zip.get('empty.bin')!.bytes()).toEqual(new Uint8Array(0));
  });

  it('round-trips streamed entries using data descriptors', async () => {
    const chunks = Array.from({ length: 50 }, (_, i) => text(`<c r="A${i}"/>`));
    const bytes = await writeWith(async (writer) => {
      await writer.addStream(
        'xl/worksheets/sheet1.xml',
        new ReadableStream({
          start(controller) {
            for (const chunk of chunks) controller.enqueue(chunk);
            controller.close();
          },
        }),
      );
      await writer.addStream('stored.bin', streamFromBytes(text('stored')), {
        compress: false,
      });
      await writer.addStream(
        'big.bin',
        streamFromBytes(text('x'.repeat(1000))),
        { zip64: true },
      );
    });
    const zip = await ZipReader.open(bytes);
    expect(await zip.get('xl/worksheets/sheet1.xml')!.bytes()).toEqual(
      concatBytes(chunks),
    );
    expect(utf8Decode(await zip.get('stored.bin')!.bytes())).toBe('stored');
    expect(utf8Decode(await zip.get('big.bin')!.bytes())).toBe(
      'x'.repeat(1000),
    );
  });

  it('copies raw entries byte-for-byte', async () => {
    const source = await ZipReader.open(
      await zipToBytes([['a.xml', text('<a>' + 'z'.repeat(500) + '</a>')]]),
    );
    const raw = await source.get('a.xml')!.raw();
    const copy = await ZipReader.open(
      await writeWith((w) => w.addRaw('a.xml', raw)),
    );
    const copiedRaw = await copy.get('a.xml')!.raw();
    expect(copiedRaw.data).toEqual(raw.data);
    expect(await copy.get('a.xml')!.bytes()).toEqual(
      await source.get('a.xml')!.bytes(),
    );
  });

  it('produces identical bytes for identical input (deterministic)', async () => {
    const entries: [string, Uint8Array][] = [
      ['a.xml', text('<a/>'.repeat(100))],
      ['b.xml', text('<b/>')],
    ];
    expect(await zipToBytes(entries)).toEqual(await zipToBytes(entries));
  });

  it('flags non-ASCII names as UTF-8', async () => {
    const zip = await ZipReader.open(
      await zipToBytes([['xl/media/이미지.png', text('png')]]),
    );
    expect(zip.entries[0]!.name).toBe('xl/media/이미지.png');
    expect(zip.entries[0]!.flags & (1 << 11)).not.toBe(0);
  });

  it('reads from a Blob', async () => {
    const bytes = await zipToBytes([['a.txt', text('hello')]]);
    const zip = await ZipReader.open(new Blob([bytes as BlobPart]));
    expect(utf8Decode(await zip.get('a.txt')!.bytes())).toBe('hello');
  });

  it('rejects duplicate names and concurrent adds', async () => {
    const writer = new ZipWriter();
    void collectStream(writer.readable);
    await writer.add('a', text('1'));
    await expect(writer.add('a', text('2'))).rejects.toThrow(ZipError);
    const first = writer.add('b', text('1'));
    await expect(writer.add('c', text('2'))).rejects.toThrow(
      /await the previous add/,
    );
    await first;
    await writer.close();
  });
});

describe('ZIP64 writing', () => {
  it('writes ZIP64 extra fields for entries over 4 GiB', async () => {
    const size = 5e9;
    const bytes = await writeWith((w) =>
      w.addRaw('huge.xml', {
        method: 8,
        crc32: 0,
        compressedSize: 3,
        uncompressedSize: size,
        data: new Uint8Array([3, 0, 0]),
      }),
    );
    const zip = await ZipReader.open(bytes, {
      maxEntrySize: 1e10,
      maxCompressionRatio: 1e10,
    });
    expect(zip.entries[0]!.uncompressedSize).toBe(size);
    expect(zip.entries[0]!.compressedSize).toBe(3);
  });

  it('writes a ZIP64 end of central directory for 65,535+ entries', async () => {
    const bytes = await zipToBytes(manyEntries(U16_ENTRIES));
    const zip = await ZipReader.open(bytes);
    expect(zip.entries.length).toBe(U16_ENTRIES);
    expect(zip.entries.at(-1)!.name).toBe(`e${U16_ENTRIES - 1}`);
  });
});

/**
 * A chunk that reports `size` bytes but holds none, so paths past 4 GiB can be
 * exercised without allocating them. Such chunks must never reach
 * collectStream/concatBytes.
 */
function fakeChunk(size: number): Uint8Array {
  const chunk = new Uint8Array(0);
  Object.defineProperty(chunk, 'byteLength', { value: size });
  return chunk;
}

function streamOf(chunks: Uint8Array[]): ReadableStream<Uint8Array> {
  return new ReadableStream({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(chunk);
      controller.close();
    },
  });
}

/**
 * Consumes the writer output into a random-access source. Fake chunks become
 * zero-filled holes; real chunks are kept at their offsets.
 */
async function sparseOutput(
  readable: ReadableStream<Uint8Array>,
): Promise<RandomAccessSource> {
  const pieces: { offset: number; bytes: Uint8Array }[] = [];
  let size = 0;
  for await (const chunk of readable as unknown as AsyncIterable<Uint8Array>) {
    if (chunk.length === chunk.byteLength)
      pieces.push({ offset: size, bytes: chunk.slice() });
    size += chunk.byteLength;
  }
  return {
    size,
    read: async (offset, length) => {
      if (offset < 0 || offset + length > size) throw new RangeError('range');
      const out = new Uint8Array(length);
      for (const piece of pieces) {
        const start = Math.max(offset, piece.offset);
        const end = Math.min(
          offset + length,
          piece.offset + piece.bytes.length,
        );
        if (start < end) {
          out.set(
            piece.bytes.subarray(start - piece.offset, end - piece.offset),
            start - offset,
          );
        }
      }
      return out;
    },
  };
}

async function drain(readable: ReadableStream<Uint8Array>): Promise<void> {
  const reader = readable.getReader();
  while (!(await reader.read()).done);
}

describe('ZipWriter options', () => {
  it('writes the given lastModified timestamp', async () => {
    const when = new Date(2024, 5, 7, 8, 9, 10);
    const zip = await ZipReader.open(
      await zipToBytes([['a', text('a')]], { lastModified: when }),
    );
    expect(zip.entries[0]!.lastModified).toEqual(when);
  });

  it('defaults to the DOS epoch', async () => {
    const zip = await ZipReader.open(await zipToBytes([['a', text('a')]]));
    expect(zip.entries[0]!.lastModified).toEqual(new Date(1980, 0, 1));
  });

  it('stores compressible data when compress is false', async () => {
    const data = text('z'.repeat(1000));
    const zip = await ZipReader.open(
      await writeWith((w) => w.add('a', data, { compress: false })),
    );
    const entry = zip.get('a')!;
    expect(entry.method).toBe(0);
    expect(entry.compressedSize).toBe(1000);
    expect(await entry.bytes()).toEqual(data);
  });

  it('accepts a 65,535-byte name and rejects a longer one', async () => {
    const longest = 'n'.repeat(0xffff);
    const zip = await ZipReader.open(await zipToBytes([[longest, text('x')]]));
    expect(zip.entries[0]!.name).toBe(longest);

    const writer = new ZipWriter();
    void drain(writer.readable);
    // Two-byte characters: 32,768 of them encode to 65,536 bytes.
    const tooLong = 'é'.repeat(0x8000);
    await expect(writer.add(tooLong, text('x'))).rejects.toThrow(
      new ZipError('entry name is 65536 bytes (limit 65535)'),
    );
    // The rejected name is not reserved.
    await expect(writer.addStream(tooLong, streamOf([]))).rejects.toThrow(
      /limit 65535/,
    );
    await writer.close();
  });
});

describe('ZipWriter lifecycle', () => {
  it('refuses to close while an entry is being written', async () => {
    const writer = new ZipWriter();
    const result = collectStream(writer.readable);
    const pending = writer.add('a', text('a'.repeat(100)));
    await expect(writer.close()).rejects.toThrow(
      new ZipError('cannot close while an entry is being written'),
    );
    await pending;
    await writer.close();
    const zip = await ZipReader.open(await result);
    expect(zip.entries.map((e) => e.name)).toEqual(['a']);
  });

  it('refuses to close twice or add after closing', async () => {
    const writer = new ZipWriter();
    void collectStream(writer.readable);
    await writer.close();
    await expect(writer.close()).rejects.toThrow('writer is already closed');
    await expect(writer.add('a', text('a'))).rejects.toThrow(
      new ZipError('writer is closed'),
    );
  });

  it('writes a valid empty archive', async () => {
    const bytes = await zipToBytes([]);
    expect(bytes.byteLength).toBe(22);
    expect((await ZipReader.open(bytes)).entries).toEqual([]);
  });

  it('abort() errors the output and closes the writer', async () => {
    const writer = new ZipWriter();
    const result = collectStream(writer.readable);
    await writer.add('a', text('a'));
    const reason = new Error('cancelled by caller');
    await writer.abort(reason);
    await expect(result).rejects.toBe(reason);
    await expect(writer.add('b', text('b'))).rejects.toThrow(
      'writer is closed',
    );
    await expect(writer.close()).rejects.toThrow('writer is already closed');
  });
});

describe('ZIP64 offsets and streamed sizes', () => {
  it('writes ZIP64 sizes, offsets and end records past 4 GiB of output', async () => {
    const huge = 5e9;
    const writer = new ZipWriter();
    const output = sparseOutput(writer.readable);
    await writer.addRaw('huge.bin', {
      method: 0,
      crc32: 0,
      compressedSize: huge,
      uncompressedSize: huge,
      data: fakeChunk(huge),
    });
    await writer.add('after.txt', text('after the gap'));
    await writer.close();
    const source = await output;

    // The classic EOCD saturates the directory offset and defers to ZIP64.
    const eocd = new DataView((await source.read(source.size - 22, 22)).buffer);
    expect(eocd.getUint32(16, true)).toBe(0xffffffff);
    expect(eocd.getUint16(10, true)).toBe(2);

    const zip = await ZipReader.open(source, { maxEntrySize: 1e10 });
    const [first, second] = zip.entries;
    expect(first!.compressedSize).toBe(huge);
    expect(first!.uncompressedSize).toBe(huge);
    // 30-byte header + 8-byte name + 20-byte ZIP64 extra + data
    expect(second!.localHeaderOffset).toBe(30 + 8 + 20 + huge);
    expect(utf8Decode(await second!.bytes())).toBe('after the gap');
  });

  it('writes ZIP64 data descriptors for streamed entries over 4 GiB', async () => {
    const huge = 2 ** 32 + 10;
    const writer = new ZipWriter();
    const output = sparseOutput(writer.readable);
    await writer.addStream('big.bin', streamOf([fakeChunk(huge)]), {
      compress: false,
      zip64: true,
    });
    await writer.add('next.txt', text('next'));
    await writer.close();
    const source = await output;

    // Data descriptor: signature, CRC, then u64 sizes.
    const descriptorAt = 30 + 7 + 20 + huge;
    const descriptor = new DataView(
      (await source.read(descriptorAt, 24)).buffer,
    );
    expect(descriptor.getUint32(0, true)).toBe(0x08074b50);
    expect(descriptor.getBigUint64(8, true)).toBe(BigInt(huge));
    expect(descriptor.getBigUint64(16, true)).toBe(BigInt(huge));

    const zip = await ZipReader.open(source, { maxEntrySize: 1e10 });
    expect(zip.entries[0]!.uncompressedSize).toBe(huge);
    expect(zip.entries[0]!.flags & (1 << 3)).not.toBe(0);
    expect(zip.entries[1]!.localHeaderOffset).toBe(descriptorAt + 24);
    expect(utf8Decode(await zip.entries[1]!.bytes())).toBe('next');
  });

  it('rejects a streamed entry over 4 GiB without zip64', async () => {
    const writer = new ZipWriter();
    const drained = drain(writer.readable);
    await expect(
      writer.addStream('큰.bin', streamOf([fakeChunk(2 ** 32)]), {
        compress: false,
      }),
    ).rejects.toThrow(
      new ZipError('큰.bin: entry exceeds 4 GiB; pass { zip64: true }'),
    );
    await writer.abort(new Error('stop'));
    await expect(drained).rejects.toThrow('stop');
  });
});
