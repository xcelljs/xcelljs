import type { RandomAccessSource, ZipInput } from './source';

import { ByteReader, collectStream } from '../util/bytes';
import { ZipError } from '../util/errors';
import { createInflateRaw, createSizeLimit } from './compression';
import { Crc32 } from './crc32';
import {
  CENTRAL_HEADER_SIZE,
  EOCD_SIZE,
  FLAG_ENCRYPTED,
  FLAG_UTF8,
  LOCAL_HEADER_SIZE,
  MAX_COMMENT_SIZE,
  METHOD_DEFLATE,
  METHOD_STORE,
  SIG_CENTRAL_DIR,
  SIG_END_OF_CENTRAL_DIR,
  SIG_LOCAL_FILE,
  SIG_ZIP64_END_OF_CENTRAL_DIR,
  SIG_ZIP64_LOCATOR,
  U16_MAX,
  U32_MAX,
  ZIP64_EOCD_SIZE,
  ZIP64_EXTRA_ID,
  ZIP64_LOCATOR_SIZE,
  fromDosDateTime,
} from './format';
import { openSource } from './source';

/** Safety limits applied while reading untrusted archives. */
export interface ZipReadLimits {
  /** Maximum number of entries in the central directory. */
  maxEntries: number;
  /** Maximum uncompressed size of a single entry, in bytes. */
  maxEntrySize: number;
  /**
   * Maximum uncompressed size of all entries together, in bytes. Entries
   * may point at the same compressed bytes, so a small archive can hold
   * very many that are each within {@link maxEntrySize}.
   */
  maxTotalSize: number;
  /**
   * Maximum ratio of uncompressed to compressed size. Only checked for entries
   * larger than 1 MiB, since tiny highly repetitive XML parts legitimately
   * compress very well.
   */
  maxCompressionRatio: number;
  /**
   * Maximum size of a `ReadableStream` input, which is held in memory (as
   * the chunks it arrived in) while it is read.
   */
  maxStreamSize: number;
}

export const DEFAULT_ZIP_READ_LIMITS: ZipReadLimits = {
  maxEntries: 100_000,
  maxEntrySize: 2 * 1024 ** 3,
  maxTotalSize: 8 * 1024 ** 3,
  maxCompressionRatio: 1000,
  maxStreamSize: 1024 ** 3,
};

const RATIO_CHECK_THRESHOLD = 1024 * 1024;

/** The compressed bytes of an entry plus what is needed to copy it verbatim. */
export interface RawZipEntry {
  readonly method: number;
  readonly crc32: number;
  readonly compressedSize: number;
  readonly uncompressedSize: number;
  readonly data: Uint8Array;
}

/** Bytes of compressed data read per step when streaming an entry. */
export const STREAM_CHUNK_SIZE = 1 << 20;

export class ZipEntry {
  /** @internal */
  constructor(
    private readonly source: RandomAccessSource,
    readonly name: string,
    readonly method: number,
    readonly flags: number,
    readonly crc32: number,
    readonly compressedSize: number,
    readonly uncompressedSize: number,
    readonly localHeaderOffset: number,
    readonly lastModified: Date,
  ) {}

  get isDirectory(): boolean {
    return this.name.endsWith('/');
  }

  /** Reads the compressed bytes without inflating them. */
  async raw(): Promise<RawZipEntry> {
    const dataOffset = await this.dataOffset();
    return {
      method: this.method,
      crc32: this.crc32,
      compressedSize: this.compressedSize,
      uncompressedSize: this.uncompressedSize,
      data: await this.source.read(dataOffset, this.compressedSize),
    };
  }

  /** Where the compressed data starts, after checking the local header. */
  private async dataOffset(): Promise<number> {
    if (this.localHeaderOffset + LOCAL_HEADER_SIZE > this.source.size) {
      throw new ZipError(
        `${this.name}: local file header is outside the archive`,
      );
    }
    const header = new ByteReader(
      await this.source.read(this.localHeaderOffset, LOCAL_HEADER_SIZE),
    );
    if (header.u32(0) !== SIG_LOCAL_FILE) {
      throw new ZipError(`${this.name}: local file header signature not found`);
    }
    const dataOffset =
      this.localHeaderOffset +
      LOCAL_HEADER_SIZE +
      header.u16(26) +
      header.u16(28);
    if (dataOffset + this.compressedSize > this.source.size) {
      throw new ZipError(
        `${this.name}: entry data extends past the end of the archive`,
      );
    }
    return dataOffset;
  }

  /** Reads and inflates the entry, verifying its size and CRC-32. */
  async bytes(): Promise<Uint8Array> {
    return collectStream(await this.stream());
  }

  /** Streams the inflated entry. The CRC-32 and size are verified when the stream ends. */
  async stream(): Promise<ReadableStream<Uint8Array>> {
    // Read the compressed data in chunks, so a large entry in a Blob or file is
    // never held in memory whole.
    const start = await this.dataOffset();
    const end = start + this.compressedSize;
    const source = this.source;
    let position = start;
    let unread: { readonly error: unknown } | undefined;
    let stream: ReadableStream<Uint8Array> = new ReadableStream<Uint8Array>({
      async pull(controller) {
        if (position >= end) {
          controller.close();
          return;
        }
        const length = Math.min(STREAM_CHUNK_SIZE, end - position);
        try {
          controller.enqueue(await source.read(position, length));
        } catch (error) {
          unread = { error };
          throw error;
        }
        position += length;
      },
    });
    if (this.method === METHOD_DEFLATE) {
      // The platform says a bare `TypeError` for data that is not deflated.
      stream = rethrowing(stream.pipeThrough(createInflateRaw()), (cause) =>
        unread === undefined
          ? new ZipError(`${this.name}: the compressed data is damaged`, {
              cause,
            })
          : unread.error,
      );
    }
    return stream
      .pipeThrough(createSizeLimit(this.uncompressedSize, this.name))
      .pipeThrough(this.verifier());
  }

  private verifier(): TransformStream<Uint8Array, Uint8Array> {
    const crc = new Crc32();
    let size = 0;
    return new TransformStream({
      transform: (chunk, controller) => {
        crc.update(chunk);
        size += chunk.byteLength;
        controller.enqueue(chunk);
      },
      flush: (controller) => {
        if (size !== this.uncompressedSize) {
          controller.error(
            new ZipError(
              `${this.name}: size mismatch (expected ${this.uncompressedSize}, got ${size})`,
            ),
          );
        } else if (crc.digest() !== this.crc32) {
          controller.error(new ZipError(`${this.name}: CRC-32 mismatch`));
        }
      },
    });
  }
}

/** The stream, failing with what `said` makes of the error it fails with. */
function rethrowing(
  stream: ReadableStream<Uint8Array>,
  said: (error: unknown) => unknown,
): ReadableStream<Uint8Array> {
  const reader = stream.getReader();
  return new ReadableStream<Uint8Array>(
    {
      async pull(controller) {
        try {
          const { done, value } = await reader.read();
          if (done) controller.close();
          else controller.enqueue(value);
        } catch (error) {
          throw said(error);
        }
      },
      cancel: (reason) => reader.cancel(reason),
    },
    { highWaterMark: 0 },
  );
}

/** A ZIP archive opened through its central directory. */
export class ZipReader {
  private constructor(
    /** Entries in central-directory order. */
    readonly entries: readonly ZipEntry[],
    private readonly byName: ReadonlyMap<string, ZipEntry>,
  ) {}

  static async open(
    input: ZipInput,
    limits: Partial<ZipReadLimits> = {},
  ): Promise<ZipReader> {
    const effective = { ...DEFAULT_ZIP_READ_LIMITS, ...limits };
    const source = await openSource(input, effective.maxStreamSize);
    const directory = await readDirectoryLocation(source);
    if (directory.totalEntries > effective.maxEntries) {
      throw new ZipError(
        `archive has ${directory.totalEntries} entries (limit ${effective.maxEntries})`,
      );
    }
    if (directory.offset + directory.size > source.size) {
      throw new ZipError(
        'central directory extends past the end of the archive',
      );
    }
    const entries = parseCentralDirectory(
      source,
      await source.read(directory.offset, directory.size),
      directory.totalEntries,
      effective,
    );
    const byName = new Map<string, ZipEntry>();
    for (const entry of entries) {
      if (byName.has(entry.name))
        throw new ZipError(`duplicate entry name: ${entry.name}`);
      byName.set(entry.name, entry);
    }
    return new ZipReader(entries, byName);
  }

  get(name: string): ZipEntry | undefined {
    return this.byName.get(name);
  }
}

interface DirectoryLocation {
  offset: number;
  size: number;
  totalEntries: number;
}

async function readDirectoryLocation(
  source: RandomAccessSource,
): Promise<DirectoryLocation> {
  if (source.size < EOCD_SIZE)
    throw new ZipError('not a ZIP archive: too small');
  const tailSize = Math.min(source.size, EOCD_SIZE + MAX_COMMENT_SIZE);
  const tailStart = source.size - tailSize;
  const tail = new ByteReader(await source.read(tailStart, tailSize));

  // Scan backwards; prefer a record whose comment length reaches exactly to the end.
  let eocd = -1;
  for (let i = tailSize - EOCD_SIZE; i >= 0; i--) {
    if (tail.u32(i) !== SIG_END_OF_CENTRAL_DIR) continue;
    if (eocd === -1) eocd = i;
    if (i + EOCD_SIZE + tail.u16(i + 20) === tailSize) {
      eocd = i;
      break;
    }
  }
  if (eocd === -1)
    throw new ZipError('not a ZIP archive: end of central directory not found');

  if (tail.u16(eocd + 4) !== 0 || tail.u16(eocd + 6) !== 0) {
    throw new ZipError('multi-disk archives are not supported');
  }
  const location: DirectoryLocation = {
    totalEntries: tail.u16(eocd + 10),
    size: tail.u32(eocd + 12),
    offset: tail.u32(eocd + 16),
  };
  const needsZip64 =
    location.totalEntries === U16_MAX ||
    location.size === U32_MAX ||
    location.offset === U32_MAX;
  const locatorPos = tailStart + eocd - ZIP64_LOCATOR_SIZE;
  if (locatorPos < 0) {
    if (needsZip64)
      throw new ZipError('ZIP64 end of central directory locator not found');
    return location;
  }
  const locator = new ByteReader(
    await source.read(locatorPos, ZIP64_LOCATOR_SIZE),
  );
  if (locator.u32(0) !== SIG_ZIP64_LOCATOR) {
    if (needsZip64)
      throw new ZipError('ZIP64 end of central directory locator not found');
    return location;
  }
  const zip64Offset = u64(locator, 8, 'ZIP64 end of central directory offset');
  if (zip64Offset + ZIP64_EOCD_SIZE > source.size) {
    throw new ZipError('ZIP64 end of central directory record is out of range');
  }
  const record = new ByteReader(
    await source.read(zip64Offset, ZIP64_EOCD_SIZE),
  );
  if (record.u32(0) !== SIG_ZIP64_END_OF_CENTRAL_DIR) {
    throw new ZipError(
      'ZIP64 end of central directory record signature not found',
    );
  }
  return {
    totalEntries: u64(record, 32, 'ZIP64 entry count'),
    size: u64(record, 40, 'ZIP64 central directory size'),
    offset: u64(record, 48, 'ZIP64 central directory offset'),
  };
}

function parseCentralDirectory(
  source: RandomAccessSource,
  bytes: Uint8Array,
  totalEntries: number,
  limits: ZipReadLimits,
): ZipEntry[] {
  let total = 0;
  const reader = new ByteReader(bytes);
  const entries: ZipEntry[] = [];
  let pos = 0;
  for (let index = 0; index < totalEntries; index++) {
    if (
      pos + CENTRAL_HEADER_SIZE > bytes.byteLength ||
      reader.u32(pos) !== SIG_CENTRAL_DIR
    ) {
      throw new ZipError(`central directory entry ${index} is malformed`);
    }
    const flags = reader.u16(pos + 8);
    const method = reader.u16(pos + 10);
    const time = reader.u16(pos + 12);
    const date = reader.u16(pos + 14);
    const crc = reader.u32(pos + 16);
    let compressedSize = reader.u32(pos + 20);
    let uncompressedSize = reader.u32(pos + 24);
    const nameLength = reader.u16(pos + 28);
    const extraLength = reader.u16(pos + 30);
    const commentLength = reader.u16(pos + 32);
    let localHeaderOffset = reader.u32(pos + 42);
    const nameStart = pos + CENTRAL_HEADER_SIZE;
    const extraStart = nameStart + nameLength;
    const end = extraStart + extraLength + commentLength;
    if (end > bytes.byteLength)
      throw new ZipError(`central directory entry ${index} is truncated`);

    const name = decodeName(
      bytes.subarray(nameStart, extraStart),
      flags,
      index,
    );

    // ZIP64 extra field: values are present only for fields saturated in the header.
    const extraEnd = extraStart + extraLength;
    let extraPos = extraStart;
    while (extraPos + 4 <= extraEnd) {
      const id = reader.u16(extraPos);
      const size = reader.u16(extraPos + 2);
      if (id === ZIP64_EXTRA_ID) {
        const fieldEnd = Math.min(extraPos + 4 + size, extraEnd);
        let field = extraPos + 4;
        const next = (what: string): number => {
          if (field + 8 > fieldEnd) {
            throw new ZipError(`${name}: ZIP64 extra field is truncated`);
          }
          const value = u64(reader, field, `${name}: ZIP64 ${what}`);
          field += 8;
          return value;
        };
        if (uncompressedSize === U32_MAX) uncompressedSize = next('size');
        if (compressedSize === U32_MAX)
          compressedSize = next('compressed size');
        if (localHeaderOffset === U32_MAX) localHeaderOffset = next('offset');
      }
      extraPos += 4 + size;
    }

    if (flags & FLAG_ENCRYPTED)
      throw new ZipError(`${name}: encrypted entries are not supported`);
    if (method !== METHOD_STORE && method !== METHOD_DEFLATE) {
      throw new ZipError(`${name}: unsupported compression method ${method}`);
    }
    if (method === METHOD_STORE && compressedSize !== uncompressedSize) {
      throw new ZipError(`${name}: stored entry has mismatched sizes`);
    }
    if (uncompressedSize > limits.maxEntrySize) {
      throw new ZipError(
        `${name}: uncompressed size ${uncompressedSize} exceeds limit ${limits.maxEntrySize}`,
      );
    }
    if (
      uncompressedSize > RATIO_CHECK_THRESHOLD &&
      uncompressedSize / Math.max(compressedSize, 1) >
        limits.maxCompressionRatio
    ) {
      throw new ZipError(
        `${name}: compression ratio exceeds limit ${limits.maxCompressionRatio}`,
      );
    }

    total += uncompressedSize;
    if (total > limits.maxTotalSize)
      throw new ZipError(
        `archive holds more than ${limits.maxTotalSize} bytes uncompressed`,
      );

    entries.push(
      new ZipEntry(
        source,
        name,
        method,
        flags,
        crc,
        compressedSize,
        uncompressedSize,
        localHeaderOffset,
        fromDosDateTime(date, time),
      ),
    );
    pos = end;
  }
  return entries;
}

const utf8 = new TextDecoder('utf-8', { fatal: true });
const latin1 = new TextDecoder('latin1');

function decodeName(bytes: Uint8Array, flags: number, index: number): string {
  // Without the UTF-8 flag the spec says CP437. OOXML part names are ASCII in
  // practice; try UTF-8 first (many tools omit the flag), then fall back.
  try {
    return utf8.decode(bytes);
  } catch {
    if (flags & FLAG_UTF8) {
      throw new ZipError(
        `central directory entry ${index}: name is flagged UTF-8 but is not valid UTF-8`,
      );
    }
    return latin1.decode(bytes);
  }
}

/** Reads a u64 field, reporting values beyond Number.MAX_SAFE_INTEGER as a ZipError. */
function u64(reader: ByteReader, offset: number, what: string): number {
  try {
    return reader.u64(offset);
  } catch {
    throw new ZipError(`${what} exceeds the supported range`);
  }
}
