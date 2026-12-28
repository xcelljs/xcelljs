import type { RandomAccessSource } from './source';

import { describe, expect, it } from 'vitest';

import { ByteWriter, concatBytes, utf8Decode, utf8Encode } from '../util/bytes';
import { ZipError } from '../util/errors';
import { crc32 } from './crc32';
import { DEFAULT_ZIP_READ_LIMITS, ZipReader, zipToBytes } from './index';

function text(value: string): Uint8Array {
  return utf8Encode(value);
}

const U32 = 0xffffffff;
const EMPTY = new Uint8Array(0);

// ---------------------------------------------------------------------------
// A tiny ZIP builder for malformed archives (APPNOTE.TXT 4.3).

interface EntryFields {
  name?: string | Uint8Array;
  flags?: number;
  method?: number;
  crc?: number;
  compressedSize?: number;
  uncompressedSize?: number;
  offset?: number;
  extra?: Uint8Array;
  comment?: Uint8Array;
}

function nameBytes(name: string | Uint8Array = 'a'): Uint8Array {
  return typeof name === 'string' ? text(name) : name;
}

function localHeader(f: EntryFields): Uint8Array {
  const name = nameBytes(f.name);
  return new ByteWriter()
    .u32(0x04034b50)
    .u16(20)
    .u16(f.flags ?? 0)
    .u16(f.method ?? 0)
    .u16(0)
    .u16(0x21)
    .u32(f.crc ?? 0)
    .u32(f.compressedSize ?? 0)
    .u32(f.uncompressedSize ?? 0)
    .u16(name.byteLength)
    .u16(0)
    .bytes(name)
    .toBytes();
}

function centralHeader(f: EntryFields): Uint8Array {
  const name = nameBytes(f.name);
  const extra = f.extra ?? EMPTY;
  const comment = f.comment ?? EMPTY;
  return new ByteWriter()
    .u32(0x02014b50)
    .u16(45)
    .u16(20)
    .u16(f.flags ?? 0)
    .u16(f.method ?? 0)
    .u16(0)
    .u16(0x21)
    .u32(f.crc ?? 0)
    .u32(f.compressedSize ?? 0)
    .u32(f.uncompressedSize ?? 0)
    .u16(name.byteLength)
    .u16(extra.byteLength)
    .u16(comment.byteLength)
    .u16(0)
    .u16(0)
    .u32(0)
    .u32(f.offset ?? 0)
    .bytes(name)
    .bytes(extra)
    .bytes(comment)
    .toBytes();
}

interface EocdFields {
  count: number;
  size: number;
  offset: number;
  disk?: number;
  directoryDisk?: number;
  comment?: Uint8Array;
}

function eocd(f: EocdFields): Uint8Array {
  const comment = f.comment ?? EMPTY;
  return new ByteWriter()
    .u32(0x06054b50)
    .u16(f.disk ?? 0)
    .u16(f.directoryDisk ?? 0)
    .u16(f.count)
    .u16(f.count)
    .u32(f.size)
    .u32(f.offset)
    .u16(comment.byteLength)
    .bytes(comment)
    .toBytes();
}

function zip64Record(
  count: number | bigint,
  size: number,
  offset: number,
  signature = 0x06064b50,
): Uint8Array {
  return new ByteWriter()
    .u32(signature)
    .u64(44)
    .u16(45)
    .u16(45)
    .u32(0)
    .u32(0)
    .u64(Number(count))
    .u64(Number(count))
    .u64(size)
    .u64(offset)
    .toBytes();
}

function zip64Locator(recordOffset: number | bigint): Uint8Array {
  const bytes = new ByteWriter().u32(0x07064b50).u32(0).u64(0).u32(1).toBytes();
  new DataView(bytes.buffer).setBigUint64(8, BigInt(recordOffset), true);
  return bytes;
}

function zip64Extra(
  values: (number | bigint)[],
  declared?: number,
): Uint8Array {
  const bytes = new ByteWriter().u16(0x0001).u16(declared ?? values.length * 8);
  for (const _ of values) bytes.u64(0);
  const out = bytes.toBytes();
  const view = new DataView(out.buffer);
  values.forEach((v, i) => view.setBigUint64(4 + i * 8, BigInt(v), true));
  return out;
}

/** One stored entry "a" holding `data`, with the given central-directory overrides. */
function storedArchive(
  data: Uint8Array,
  central: EntryFields = {},
  end: Partial<EocdFields> = {},
): Uint8Array {
  const fields: EntryFields = {
    crc: crc32(data),
    compressedSize: data.byteLength,
    uncompressedSize: data.byteLength,
    ...central,
  };
  const local = concatBytes([localHeader(fields), data]);
  const directory = centralHeader(fields);
  return concatBytes([
    local,
    directory,
    eocd({
      count: 1,
      size: directory.byteLength,
      offset: local.byteLength,
      ...end,
    }),
  ]);
}

/** An archive holding only a central directory (no entry data). */
function directoryOnly(
  headers: Uint8Array[],
  end: Partial<EocdFields> = {},
): Uint8Array {
  const directory = concatBytes(headers);
  return concatBytes([
    directory,
    eocd({
      count: headers.length,
      size: directory.byteLength,
      offset: 0,
      ...end,
    }),
  ]);
}

function patch(bytes: Uint8Array, apply: (view: DataView) => void): Uint8Array {
  const copy = bytes.slice();
  apply(new DataView(copy.buffer));
  return copy;
}

/** Offset of the central directory, read from the classic EOCD at the very end. */
function directoryOffset(bytes: Uint8Array): number {
  return new DataView(bytes.buffer, bytes.byteOffset).getUint32(
    bytes.byteLength - 22 + 16,
    true,
  );
}

// ---------------------------------------------------------------------------

describe('ZipReader.open', () => {
  it('reads entry metadata in central-directory order', async () => {
    const bytes = await zipToBytes(
      [
        ['xl/', EMPTY],
        ['xl/a.xml', text('<a/>'.repeat(50))],
      ],
      { lastModified: new Date(2020, 2, 3, 4, 5, 6) },
    );
    const zip = await ZipReader.open(bytes);
    const [dir, file] = zip.entries;
    expect(dir!.name).toBe('xl/');
    expect(dir!.isDirectory).toBe(true);
    expect(file!.isDirectory).toBe(false);
    expect(file!.method).toBe(8);
    expect(file!.uncompressedSize).toBe(200);
    expect(file!.crc32).toBe(crc32(text('<a/>'.repeat(50))));
    expect(file!.lastModified).toEqual(new Date(2020, 2, 3, 4, 5, 6));
    expect(zip.get('xl/a.xml')).toBe(file);
    expect(zip.get('missing')).toBeUndefined();
  });

  it('accepts an ArrayBuffer and a custom RandomAccessSource', async () => {
    const bytes = await zipToBytes([['a', text('hi')]]);
    const fromBuffer = await ZipReader.open(bytes.slice().buffer);
    expect(utf8Decode(await fromBuffer.get('a')!.bytes())).toBe('hi');

    const reads: [number, number][] = [];
    const custom: RandomAccessSource = {
      size: bytes.byteLength,
      read: async (offset, length) => {
        reads.push([offset, length]);
        return bytes.slice(offset, offset + length);
      },
    };
    const zip = await ZipReader.open(custom);
    expect(utf8Decode(await zip.get('a')!.bytes())).toBe('hi');
    expect(reads.length).toBeGreaterThan(0);
  });

  it('opens an empty archive', async () => {
    const zip = await ZipReader.open(eocd({ count: 0, size: 0, offset: 0 }));
    expect(zip.entries).toEqual([]);
  });

  it('exposes the default limits', () => {
    expect(DEFAULT_ZIP_READ_LIMITS).toEqual({
      maxEntries: 100_000,
      maxEntrySize: 2 * 1024 ** 3,
      maxTotalSize: 8 * 1024 ** 3,
      maxCompressionRatio: 1000,
      maxStreamSize: 1024 ** 3,
    });
  });

  it('counts the entries together', async () => {
    const bytes = await zipToBytes([
      ['a.txt', new Uint8Array(60)],
      ['b.txt', new Uint8Array(60)],
    ]);
    await expect(ZipReader.open(bytes, { maxTotalSize: 100 })).rejects.toThrow(
      'archive holds more than 100 bytes uncompressed',
    );
    const zip = await ZipReader.open(bytes, { maxTotalSize: 120 });
    expect(zip.entries).toHaveLength(2);
  });

  it('reads a stream input, within maxStreamSize', async () => {
    const bytes = await zipToBytes([['a.txt', new Uint8Array([1, 2, 3])]]);
    const stream = () =>
      new ReadableStream<Uint8Array>({
        start(controller) {
          controller.enqueue(bytes);
          controller.close();
        },
      });
    const zip = await ZipReader.open(stream());
    expect(await zip.get('a.txt')!.bytes()).toEqual(new Uint8Array([1, 2, 3]));
    await expect(
      ZipReader.open(stream(), { maxStreamSize: bytes.length - 1 }),
    ).rejects.toThrow(/stream input exceeds/);
  });
});

describe('end of central directory', () => {
  it('rejects input that is too small or has no EOCD', async () => {
    await expect(ZipReader.open(new Uint8Array(4))).rejects.toThrow(
      new ZipError('not a ZIP archive: too small'),
    );
    await expect(
      ZipReader.open(text('not a zip file at all, just text')),
    ).rejects.toThrow(
      new ZipError('not a ZIP archive: end of central directory not found'),
    );
  });

  it('reads an archive comment that contains a fake EOCD signature', async () => {
    const base = await zipToBytes([['a', text('real')]]);
    // A comment that itself looks like an EOCD pointing nowhere.
    const fake = eocd({ count: 9, size: 999, offset: 999 });
    const comment = concatBytes([fake, text('tail')]);
    const bytes = concatBytes([
      base.subarray(0, base.byteLength - 22),
      eocd({
        count: 1,
        size: base.byteLength - 22 - directoryOffset(base),
        offset: directoryOffset(base),
        comment,
      }),
    ]);
    const zip = await ZipReader.open(bytes);
    expect(zip.entries.map((e) => e.name)).toEqual(['a']);
  });

  it('falls back to the last EOCD when trailing bytes follow it', async () => {
    const base = await zipToBytes([['a', text('real')]]);
    const zip = await ZipReader.open(
      concatBytes([base, text('garbage appended by a downloader')]),
    );
    expect(utf8Decode(await zip.get('a')!.bytes())).toBe('real');
  });

  it.each([
    ['disk number', { disk: 1 }],
    ['central directory disk', { directoryDisk: 1 }],
  ])('rejects multi-disk archives (%s)', async (_, end) => {
    await expect(
      ZipReader.open(storedArchive(text('x'), {}, end)),
    ).rejects.toThrow(new ZipError('multi-disk archives are not supported'));
  });

  it('rejects a central directory that extends past the end', async () => {
    const bytes = storedArchive(text('x'), {}, { size: 1000 });
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('central directory extends past the end of the archive'),
    );
  });

  it('enforces the entry count limit', async () => {
    const bytes = await zipToBytes([
      ['a', text('1')],
      ['b', text('2')],
    ]);
    await expect(ZipReader.open(bytes, { maxEntries: 1 })).rejects.toThrow(
      new ZipError('archive has 2 entries (limit 1)'),
    );
  });
});

describe('ZIP64 end of central directory', () => {
  const data = text('hello zip64');

  /** Entry + central directory + ZIP64 record + locator + saturated EOCD. */
  function zip64Archive(
    record?: (count: number, size: number, offset: number) => Uint8Array,
  ): Uint8Array {
    const fields: EntryFields = {
      crc: crc32(data),
      compressedSize: data.byteLength,
      uncompressedSize: data.byteLength,
    };
    const local = concatBytes([localHeader(fields), data]);
    const directory = centralHeader(fields);
    const recordOffset = local.byteLength + directory.byteLength;
    return concatBytes([
      local,
      directory,
      (record ?? zip64Record)(1, directory.byteLength, local.byteLength),
      zip64Locator(recordOffset),
      eocd({ count: 0xffff, size: U32, offset: U32 }),
    ]);
  }

  it('reads counts, size and offset from the ZIP64 record', async () => {
    const zip = await ZipReader.open(zip64Archive());
    expect(zip.entries.length).toBe(1);
    expect(await zip.get('a')!.bytes()).toEqual(data);
  });

  it.each([
    ['entry count', { count: 0xffff, size: 0, offset: 0 }],
    ['directory size', { count: 0, size: U32, offset: 0 }],
    ['directory offset', { count: 0, size: 0, offset: U32 }],
  ])(
    'requires a locator when the %s is saturated and nothing precedes the EOCD',
    async (_, end) => {
      await expect(ZipReader.open(eocd(end))).rejects.toThrow(
        new ZipError('ZIP64 end of central directory locator not found'),
      );
    },
  );

  it('requires a locator when a saturated EOCD follows other data', async () => {
    const bytes = storedArchive(text('x'), {}, { count: 0xffff });
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      'ZIP64 end of central directory locator not found',
    );
  });

  it('rejects a locator pointing past the end', async () => {
    const bytes = concatBytes([
      zip64Locator(1000),
      eocd({ count: 0xffff, size: U32, offset: U32 }),
    ]);
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('ZIP64 end of central directory record is out of range'),
    );
  });

  it('rejects a locator offset beyond Number.MAX_SAFE_INTEGER', async () => {
    const bytes = concatBytes([
      zip64Locator(2n ** 63n),
      eocd({ count: 0xffff, size: U32, offset: U32 }),
    ]);
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError(
        'ZIP64 end of central directory offset exceeds the supported range',
      ),
    );
  });

  it('rejects a record with the wrong signature', async () => {
    const bytes = zip64Archive((c, s, o) => zip64Record(c, s, o, 0x12345678));
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('ZIP64 end of central directory record signature not found'),
    );
  });

  it('rejects a record count beyond Number.MAX_SAFE_INTEGER', async () => {
    const bytes = zip64Archive((_, s, o) =>
      patch(zip64Record(0, s, o), (view) =>
        view.setBigUint64(32, 2n ** 60n, true),
      ),
    );
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('ZIP64 entry count exceeds the supported range'),
    );
  });
});

describe('central directory entries', () => {
  it('rejects an entry missing from a short directory', async () => {
    const bytes = directoryOnly([centralHeader({})], { count: 2 });
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('central directory entry 1 is malformed'),
    );
  });

  it('rejects an entry with a bad signature', async () => {
    const bytes = patch(directoryOnly([centralHeader({})]), (view) =>
      view.setUint32(0, 0x04034b50, true),
    );
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      'central directory entry 0 is malformed',
    );
  });

  it('rejects an entry whose name runs past the directory', async () => {
    const bytes = patch(directoryOnly([centralHeader({})]), (view) =>
      view.setUint16(28, 500, true),
    );
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('central directory entry 0 is truncated'),
    );
  });

  it('rejects duplicate names', async () => {
    const bytes = directoryOnly([
      centralHeader({ name: 'same' }),
      centralHeader({ name: 'same' }),
    ]);
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('duplicate entry name: same'),
    );
  });

  it('rejects encrypted entries', async () => {
    const bytes = directoryOnly([centralHeader({ name: 'secret', flags: 1 })]);
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('secret: encrypted entries are not supported'),
    );
  });

  it('rejects unsupported compression methods', async () => {
    const bytes = directoryOnly([centralHeader({ method: 12 })]); // bzip2
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('a: unsupported compression method 12'),
    );
  });

  it('rejects stored entries whose sizes differ', async () => {
    const bytes = directoryOnly([
      centralHeader({ compressedSize: 3, uncompressedSize: 4 }),
    ]);
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('a: stored entry has mismatched sizes'),
    );
  });

  it('enforces the entry size limit', async () => {
    const bytes = await zipToBytes([['a', text('x'.repeat(100))]]);
    await expect(ZipReader.open(bytes, { maxEntrySize: 10 })).rejects.toThrow(
      new ZipError('a: uncompressed size 100 exceeds limit 10'),
    );
    await expect(
      ZipReader.open(bytes, { maxEntrySize: 100 }),
    ).resolves.toBeInstanceOf(ZipReader);
  });

  it('enforces the compression ratio limit above 1 MiB', async () => {
    const big = 2 * 1024 * 1024;
    const bomb = directoryOnly([
      centralHeader({ method: 8, compressedSize: 1000, uncompressedSize: big }),
    ]);
    await expect(ZipReader.open(bomb)).rejects.toThrow(
      new ZipError('a: compression ratio exceeds limit 1000'),
    );
    // A zero compressed size counts as one byte rather than dividing by zero.
    const empty = directoryOnly([
      centralHeader({ method: 8, compressedSize: 0, uncompressedSize: big }),
    ]);
    await expect(
      ZipReader.open(empty, { maxCompressionRatio: big }),
    ).resolves.toBeInstanceOf(ZipReader);
    await expect(
      ZipReader.open(empty, { maxCompressionRatio: big - 1 }),
    ).rejects.toThrow('compression ratio exceeds limit');
    // Within the ratio: accepted.
    await expect(
      ZipReader.open(bomb, { maxCompressionRatio: big / 1000 }),
    ).resolves.toBeInstanceOf(ZipReader);
  });

  it('does not apply the ratio limit to entries up to 1 MiB', async () => {
    const bytes = directoryOnly([
      centralHeader({
        method: 8,
        compressedSize: 1,
        uncompressedSize: 1024 * 1024,
      }),
    ]);
    await expect(ZipReader.open(bytes)).resolves.toBeInstanceOf(ZipReader);
  });
});

describe('entry names', () => {
  it('decodes UTF-8 names with and without the UTF-8 flag', async () => {
    const zip = await ZipReader.open(
      directoryOnly([
        centralHeader({ name: '시트.xml', flags: 1 << 11 }),
        centralHeader({ name: 'café.xml' }),
      ]),
    );
    expect(zip.entries.map((e) => e.name)).toEqual(['시트.xml', 'café.xml']);
  });

  it('falls back to a single-byte decoding for non-UTF-8 names', async () => {
    const zip = await ZipReader.open(
      directoryOnly([centralHeader({ name: new Uint8Array([0x63, 0xe9]) })]),
    );
    expect(zip.entries[0]!.name).toBe('cé');
  });

  it('rejects names flagged UTF-8 that are not valid UTF-8', async () => {
    const bytes = directoryOnly([
      centralHeader({ name: new Uint8Array([0x63, 0xe9]), flags: 1 << 11 }),
    ]);
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError(
        'central directory entry 0: name is flagged UTF-8 but is not valid UTF-8',
      ),
    );
  });
});

describe('ZIP64 extra field', () => {
  const data = text('hello extra');

  it('reads saturated sizes and offset after skipping other extra fields', async () => {
    const unknown = new ByteWriter()
      .u16(0x5455)
      .u16(5)
      .bytes(new Uint8Array(5))
      .toBytes();
    const extra = concatBytes([
      unknown,
      zip64Extra([data.byteLength, data.byteLength, 0]),
    ]);
    const zip = await ZipReader.open(
      storedArchive(data, {
        compressedSize: U32,
        uncompressedSize: U32,
        offset: U32,
        extra,
      }),
    );
    const entry = zip.get('a')!;
    expect(entry.uncompressedSize).toBe(data.byteLength);
    expect(entry.compressedSize).toBe(data.byteLength);
    expect(entry.localHeaderOffset).toBe(0);
    expect(await entry.bytes()).toEqual(data);
  });

  it('ignores ZIP64 values for fields that are not saturated', async () => {
    const zip = await ZipReader.open(
      storedArchive(data, { extra: zip64Extra([999, 999, 999]) }),
    );
    expect(zip.get('a')!.uncompressedSize).toBe(data.byteLength);
    expect(await zip.get('a')!.bytes()).toEqual(data);
  });

  it('reads only the saturated offset when sizes fit', async () => {
    const zip = await ZipReader.open(
      storedArchive(data, { offset: U32, extra: zip64Extra([0]) }),
    );
    expect(zip.get('a')!.localHeaderOffset).toBe(0);
    expect(await zip.get('a')!.bytes()).toEqual(data);
  });

  it('rejects a ZIP64 field too short for the saturated values', async () => {
    const bytes = storedArchive(data, {
      compressedSize: U32,
      uncompressedSize: U32,
      extra: zip64Extra([data.byteLength]),
    });
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('a: ZIP64 extra field is truncated'),
    );
  });

  it('does not read ZIP64 values from the comment that follows the extra', async () => {
    // The field claims 16 bytes but the extra block only holds 8 of them;
    // the next 8 bytes belong to the entry comment.
    const bytes = storedArchive(data, {
      compressedSize: U32,
      uncompressedSize: U32,
      extra: zip64Extra([data.byteLength], 16),
      comment: new Uint8Array(8),
    });
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      'a: ZIP64 extra field is truncated',
    );
  });

  it('rejects ZIP64 values beyond Number.MAX_SAFE_INTEGER', async () => {
    const bytes = storedArchive(data, {
      compressedSize: U32,
      uncompressedSize: U32,
      extra: zip64Extra([2n ** 60n, 2n ** 60n]),
    });
    await expect(ZipReader.open(bytes)).rejects.toThrow(
      new ZipError('a: ZIP64 size exceeds the supported range'),
    );
  });
});

describe('ZipEntry data', () => {
  it('reads raw compressed bytes without inflating', async () => {
    const content = text('<x/>'.repeat(200));
    const zip = await ZipReader.open(await zipToBytes([['a', content]]));
    const raw = await zip.get('a')!.raw();
    expect(raw.method).toBe(8);
    expect(raw.uncompressedSize).toBe(content.byteLength);
    expect(raw.compressedSize).toBe(raw.data.byteLength);
    expect(raw.crc32).toBe(crc32(content));
    expect(raw.data.byteLength).toBeLessThan(content.byteLength);
  });

  it('streams a stored entry', async () => {
    const zip = await ZipReader.open(storedArchive(text('plain')));
    const chunks: Uint8Array[] = [];
    for await (const chunk of (await zip
      .get('a')!
      .stream()) as unknown as AsyncIterable<Uint8Array>)
      chunks.push(chunk);
    expect(utf8Decode(concatBytes(chunks))).toBe('plain');
  });

  it('rejects a local header offset outside the archive', async () => {
    const zip = await ZipReader.open(
      directoryOnly([centralHeader({ offset: 10_000 })]),
    );
    await expect(zip.get('a')!.raw()).rejects.toThrow(
      new ZipError('a: local file header is outside the archive'),
    );
  });

  it('rejects a missing local header signature', async () => {
    const bytes = patch(storedArchive(text('x')), (view) =>
      view.setUint32(0, 0, true),
    );
    const zip = await ZipReader.open(bytes);
    await expect(zip.get('a')!.bytes()).rejects.toThrow(
      new ZipError('a: local file header signature not found'),
    );
  });

  it('rejects entry data that extends past the end', async () => {
    // Inflate the local header's extra length so the data starts too late.
    const bytes = patch(storedArchive(text('x')), (view) =>
      view.setUint16(28, 0xffff, true),
    );
    const zip = await ZipReader.open(bytes);
    await expect(zip.get('a')!.raw()).rejects.toThrow(
      new ZipError('a: entry data extends past the end of the archive'),
    );
  });

  it('detects CRC corruption', async () => {
    const bytes = await zipToBytes([['a.txt', text('hello world')]]);
    // stored entry: data starts after the 30-byte header and 5-byte name
    const corrupted = patch(bytes, (view) => view.setUint8(35, 0));
    const zip = await ZipReader.open(corrupted);
    await expect(zip.get('a.txt')!.bytes()).rejects.toThrow(
      new ZipError('a.txt: CRC-32 mismatch'),
    );
  });

  it('says what it was reading when the data is not deflated', async () => {
    const bytes = await zipToBytes([['a', text('x'.repeat(5000))]]);
    const zip = await ZipReader.open(
      patch(bytes, (view) => view.setUint32(31, 0xffffffff)),
    );
    await expect(zip.get('a')!.bytes()).rejects.toThrow(
      new ZipError('a: the compressed data is damaged'),
    );
  });

  it('keeps the error of what the archive is read from', async () => {
    const bytes = await zipToBytes([['a', text('x'.repeat(5000))]]);
    const gone = new Error('the disk is gone');
    let broken = false;
    const zip = await ZipReader.open({
      size: bytes.length,
      read: (offset, length) =>
        broken && offset > 30
          ? Promise.reject(gone)
          : Promise.resolve(bytes.slice(offset, offset + length)),
    });
    broken = true;
    await expect(zip.get('a')!.bytes()).rejects.toBe(gone);
  });

  it('stops reading an entry nobody wants the rest of', async () => {
    const zip = await ZipReader.open(
      await zipToBytes([['a', text('x'.repeat(5000))]]),
    );
    const stream = await zip.get('a')!.stream();
    await expect(stream.cancel()).resolves.toBeUndefined();
  });

  it('stops inflation that exceeds the declared size', async () => {
    const bytes = await zipToBytes([['a', text('x'.repeat(5000))]]);
    // Patch the central directory's uncompressed size down to 100 bytes.
    const lying = patch(bytes, (view) =>
      view.setUint32(directoryOffset(bytes) + 24, 100, true),
    );
    const zip = await ZipReader.open(lying);
    await expect(zip.get('a')!.bytes()).rejects.toThrow(
      new ZipError('a: decompressed data exceeds 100 bytes'),
    );
  });

  it('detects inflated data shorter than the declared size', async () => {
    const bytes = await zipToBytes([['a', text('x'.repeat(5000))]]);
    const lying = patch(bytes, (view) =>
      view.setUint32(directoryOffset(bytes) + 24, 6000, true),
    );
    const zip = await ZipReader.open(lying);
    await expect(zip.get('a')!.bytes()).rejects.toThrow(
      new ZipError('a: size mismatch (expected 6000, got 5000)'),
    );
  });
});
