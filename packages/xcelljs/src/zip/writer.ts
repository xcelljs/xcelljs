import type { RawZipEntry } from './reader';

import { ByteWriter, collectStream, utf8Encode } from '../util/bytes';
import { ZipError } from '../util/errors';
import { Output } from '../util/output';
import { createDeflateRaw, deflateRaw } from './compression';
import { Crc32, crc32 } from './crc32';
import {
  DOS_EPOCH,
  FLAG_DATA_DESCRIPTOR,
  FLAG_UTF8,
  METHOD_DEFLATE,
  METHOD_STORE,
  SIG_CENTRAL_DIR,
  SIG_DATA_DESCRIPTOR,
  SIG_END_OF_CENTRAL_DIR,
  SIG_LOCAL_FILE,
  SIG_ZIP64_END_OF_CENTRAL_DIR,
  SIG_ZIP64_LOCATOR,
  U16_MAX,
  U32_MAX,
  VERSION_DEFAULT,
  VERSION_ZIP64,
  ZIP64_EOCD_SIZE,
  ZIP64_EXTRA_ID,
  toDosDateTime,
} from './format';

export interface ZipWriterOptions {
  /**
   * Timestamp written for every entry. Defaults to 1980-01-01 00:00:00 so the
   * same input always produces the same bytes.
   */
  lastModified?: Date;
}

export interface AddOptions {
  /** Compress with DEFLATE (default) or store as-is. */
  compress?: boolean;
  /**
   * Streamed entries only: write ZIP64 sizes in the data descriptor. Needed
   * only when a single entry may exceed 4 GiB, which the writer cannot know in
   * advance.
   */
  zip64?: boolean;
}

interface CentralRecord {
  name: Uint8Array;
  flags: number;
  method: number;
  crc32: number;
  compressedSize: number;
  uncompressedSize: number;
  offset: number;
}

/**
 * Streaming ZIP writer.
 *
 * Entries are written one at a time to {@link ZipWriter.readable}; the caller
 * must consume that stream concurrently (or use {@link zipToBytes}). Each
 * `add*` call must be awaited before the next.
 */
export class ZipWriter {
  readonly readable: ReadableStream<Uint8Array>;
  private readonly out = new Output();
  private readonly dos: { date: number; time: number };
  private readonly records: CentralRecord[] = [];
  private readonly names = new Set<string>();
  private offset = 0;
  private busy = false;
  private closed = false;

  constructor(options: ZipWriterOptions = {}) {
    this.readable = this.out.readable;
    this.dos = options.lastModified
      ? toDosDateTime(options.lastModified)
      : DOS_EPOCH;
  }

  /** Adds an entry whose content is fully in memory. Sizes go in the local header. */
  add(name: string, data: Uint8Array, options: AddOptions = {}): Promise<void> {
    return this.exclusive(name, async (nameBytes) => {
      const crc = crc32(data);
      let method = METHOD_STORE;
      let payload = data;
      if (options.compress !== false && data.byteLength > 0) {
        const deflated = await deflateRaw(data);
        if (deflated.byteLength < data.byteLength) {
          method = METHOD_DEFLATE;
          payload = deflated;
        }
      }
      await this.writeKnownEntry(
        nameBytes,
        method,
        crc,
        payload,
        data.byteLength,
      );
    });
  }

  /** Copies an entry's compressed bytes verbatim, e.g. an unmodified part from a source archive. */
  addRaw(name: string, raw: RawZipEntry): Promise<void> {
    return this.exclusive(name, (nameBytes) =>
      this.writeKnownEntry(
        nameBytes,
        raw.method,
        raw.crc32,
        raw.data,
        raw.uncompressedSize,
      ),
    );
  }

  /** Adds an entry from a stream of unknown length, using a data descriptor. */
  addStream(
    name: string,
    data: ReadableStream<Uint8Array>,
    options: AddOptions = {},
  ): Promise<void> {
    return this.exclusive(name, async (nameBytes) => {
      const zip64 = options.zip64 === true;
      const method = options.compress === false ? METHOD_STORE : METHOD_DEFLATE;
      const flags = FLAG_DATA_DESCRIPTOR | utf8Flag(nameBytes);
      const offset = this.offset;
      const extra = zip64 ? zip64Extra([0, 0]) : new Uint8Array(0);
      await this.write(
        localHeader(nameBytes, extra, {
          version: zip64 ? VERSION_ZIP64 : VERSION_DEFAULT,
          flags,
          method,
          dos: this.dos,
          crc32: 0,
          compressedSize: zip64 ? U32_MAX : 0,
          uncompressedSize: zip64 ? U32_MAX : 0,
        }),
      );

      const crc = new Crc32();
      let uncompressedSize = 0;
      let compressedSize = 0;
      let stream = data.pipeThrough(
        new TransformStream<Uint8Array, Uint8Array>({
          transform(chunk, controller) {
            crc.update(chunk);
            uncompressedSize += chunk.byteLength;
            controller.enqueue(chunk);
          },
        }),
      );
      if (method === METHOD_DEFLATE)
        stream = stream.pipeThrough(createDeflateRaw());
      const reader = stream.getReader();
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        compressedSize += value.byteLength;
        await this.write(value);
      }

      if (
        !zip64 &&
        (compressedSize >= U32_MAX || uncompressedSize >= U32_MAX)
      ) {
        throw new ZipError(
          `${decodeName(nameBytes)}: entry exceeds 4 GiB; pass { zip64: true }`,
        );
      }
      const descriptor = new ByteWriter()
        .u32(SIG_DATA_DESCRIPTOR)
        .u32(crc.digest());
      if (zip64) descriptor.u64(compressedSize).u64(uncompressedSize);
      else descriptor.u32(compressedSize).u32(uncompressedSize);
      await this.write(descriptor.toBytes());

      this.records.push({
        name: nameBytes,
        flags,
        method,
        crc32: crc.digest(),
        compressedSize,
        uncompressedSize,
        offset,
      });
    });
  }

  /** Writes the central directory and closes {@link readable}. */
  async close(): Promise<void> {
    if (this.busy)
      throw new ZipError('cannot close while an entry is being written');
    if (this.closed) throw new ZipError('writer is already closed');
    this.closed = true;

    const directoryOffset = this.offset;
    for (const record of this.records)
      await this.write(centralHeader(record, this.dos));
    const directorySize = this.offset - directoryOffset;
    const count = this.records.length;

    const end = new ByteWriter();
    const needsZip64 =
      count >= U16_MAX ||
      directorySize >= U32_MAX ||
      directoryOffset >= U32_MAX;
    if (needsZip64) {
      const zip64Offset = this.offset;
      end
        .u32(SIG_ZIP64_END_OF_CENTRAL_DIR)
        .u64(ZIP64_EOCD_SIZE - 12)
        .u16(VERSION_ZIP64)
        .u16(VERSION_ZIP64)
        .u32(0)
        .u32(0)
        .u64(count)
        .u64(count)
        .u64(directorySize)
        .u64(directoryOffset)
        .u32(SIG_ZIP64_LOCATOR)
        .u32(0)
        .u64(zip64Offset)
        .u32(1);
    }
    end
      .u32(SIG_END_OF_CENTRAL_DIR)
      .u16(0)
      .u16(0)
      .u16(Math.min(count, U16_MAX))
      .u16(Math.min(count, U16_MAX))
      .u32(Math.min(directorySize, U32_MAX))
      .u32(Math.min(directoryOffset, U32_MAX))
      .u16(0);
    await this.write(end.toBytes());
    await this.out.close();
  }

  /**
   * Whether the output takes nothing more: its reader cancelled it, or it
   * broke. An entry finds out only when it next has bytes to write.
   */
  get outputFailed(): boolean {
    return this.out.failed;
  }

  /** Throws what the output failed with. */
  reportFailure(): Promise<void> {
    return this.out.reportFailure();
  }

  /** Aborts the output stream with an error. */
  async abort(reason?: unknown): Promise<void> {
    this.closed = true;
    await this.out.abort(reason);
  }

  private async exclusive(
    name: string,
    body: (nameBytes: Uint8Array) => Promise<void>,
  ): Promise<void> {
    if (this.closed) throw new ZipError('writer is closed');
    if (this.busy)
      throw new ZipError('await the previous add before adding another entry');
    if (this.names.has(name))
      throw new ZipError(`duplicate entry name: ${name}`);
    const nameBytes = utf8Encode(name);
    // The name length is a u16 in both headers; a longer name would wrap silently.
    if (nameBytes.byteLength > U16_MAX) {
      throw new ZipError(
        `entry name is ${nameBytes.byteLength} bytes (limit ${U16_MAX})`,
      );
    }
    this.names.add(name);
    this.busy = true;
    try {
      await body(nameBytes);
    } finally {
      this.busy = false;
    }
  }

  private async writeKnownEntry(
    nameBytes: Uint8Array,
    method: number,
    crc: number,
    payload: Uint8Array,
    uncompressedSize: number,
  ): Promise<void> {
    const compressedSize = payload.byteLength;
    const zip64 = compressedSize >= U32_MAX || uncompressedSize >= U32_MAX;
    const flags = utf8Flag(nameBytes);
    const offset = this.offset;
    await this.write(
      localHeader(
        nameBytes,
        zip64
          ? zip64Extra([uncompressedSize, compressedSize])
          : new Uint8Array(0),
        {
          version: zip64 ? VERSION_ZIP64 : VERSION_DEFAULT,
          flags,
          method,
          dos: this.dos,
          crc32: crc,
          compressedSize: zip64 ? U32_MAX : compressedSize,
          uncompressedSize: zip64 ? U32_MAX : uncompressedSize,
        },
      ),
    );
    await this.write(payload);
    this.records.push({
      name: nameBytes,
      flags,
      method,
      crc32: crc,
      compressedSize,
      uncompressedSize,
      offset,
    });
  }

  private async write(chunk: Uint8Array): Promise<void> {
    if (chunk.byteLength === 0) return;
    this.offset += chunk.byteLength;
    await this.out.write(chunk);
  }
}

/** Convenience: writes the given entries and returns the archive bytes. */
export async function zipToBytes(
  entries: Iterable<readonly [name: string, data: Uint8Array]>,
  options?: ZipWriterOptions,
): Promise<Uint8Array> {
  const writer = new ZipWriter(options);
  const result = collectStream(writer.readable);
  for (const [name, data] of entries) await writer.add(name, data);
  await writer.close();
  return result;
}

interface HeaderFields {
  version: number;
  flags: number;
  method: number;
  dos: { date: number; time: number };
  crc32: number;
  compressedSize: number;
  uncompressedSize: number;
}

function localHeader(
  name: Uint8Array,
  extra: Uint8Array,
  f: HeaderFields,
): Uint8Array {
  return new ByteWriter()
    .u32(SIG_LOCAL_FILE)
    .u16(f.version)
    .u16(f.flags)
    .u16(f.method)
    .u16(f.dos.time)
    .u16(f.dos.date)
    .u32(f.crc32)
    .u32(f.compressedSize)
    .u32(f.uncompressedSize)
    .u16(name.byteLength)
    .u16(extra.byteLength)
    .bytes(name)
    .bytes(extra)
    .toBytes();
}

function centralHeader(
  record: CentralRecord,
  dos: { date: number; time: number },
): Uint8Array {
  const zip64Fields: number[] = [];
  if (record.uncompressedSize >= U32_MAX)
    zip64Fields.push(record.uncompressedSize);
  if (record.compressedSize >= U32_MAX) zip64Fields.push(record.compressedSize);
  if (record.offset >= U32_MAX) zip64Fields.push(record.offset);
  const extra =
    zip64Fields.length > 0 ? zip64Extra(zip64Fields) : new Uint8Array(0);
  const version = zip64Fields.length > 0 ? VERSION_ZIP64 : VERSION_DEFAULT;
  return new ByteWriter()
    .u32(SIG_CENTRAL_DIR)
    .u16(VERSION_ZIP64) // version made by: MS-DOS host, spec 4.5
    .u16(version)
    .u16(record.flags)
    .u16(record.method)
    .u16(dos.time)
    .u16(dos.date)
    .u32(record.crc32)
    .u32(Math.min(record.compressedSize, U32_MAX))
    .u32(Math.min(record.uncompressedSize, U32_MAX))
    .u16(record.name.byteLength)
    .u16(extra.byteLength)
    .u16(0) // comment length
    .u16(0) // disk number start
    .u16(0) // internal attributes
    .u32(0) // external attributes
    .u32(Math.min(record.offset, U32_MAX))
    .bytes(record.name)
    .bytes(extra)
    .toBytes();
}

function zip64Extra(values: readonly number[]): Uint8Array {
  const writer = new ByteWriter().u16(ZIP64_EXTRA_ID).u16(values.length * 8);
  for (const value of values) writer.u64(value);
  return writer.toBytes();
}

function utf8Flag(name: Uint8Array): number {
  for (const byte of name) if (byte > 0x7f) return FLAG_UTF8;
  return 0;
}

function decodeName(name: Uint8Array): string {
  return new TextDecoder().decode(name);
}
