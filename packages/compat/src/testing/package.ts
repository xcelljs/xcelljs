/**
 * Reading and rebuilding an xlsx in a test, without the core's own zip:
 * these are the files compat is given, so a test makes them from the
 * outside. Only `src/testing` holds this, and nothing ships it.
 */
import { inflateRawSync } from 'node:zlib';

export interface Entry {
  readonly name: string;
  readonly bytes: Uint8Array;
}

/** Every entry of a zip, in file order. */
export function unpack(zip: Uint8Array): Entry[] {
  const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const text = new TextDecoder();
  const entries: Entry[] = [];
  for (let i = 0; i + 4 <= zip.length; i++) {
    if (view.getUint32(i, true) !== 0x04034b50) continue;
    const method = view.getUint16(i + 8, true);
    const compressed = view.getUint32(i + 18, true);
    const nameLength = view.getUint16(i + 26, true);
    const extraLength = view.getUint16(i + 28, true);
    const start = i + 30 + nameLength + extraLength;
    const name = text.decode(zip.subarray(i + 30, i + 30 + nameLength));
    const data = zip.subarray(start, start + compressed);
    entries.push({
      name,
      bytes: method === 0 ? new Uint8Array(data) : inflateRawSync(data),
    });
  }
  return entries;
}

/**
 * Every entry of a zip read through its central directory, which is where
 * a streamed package keeps the sizes: its local headers say zero and leave
 * the lengths for a data descriptor after the bytes.
 */
export function unpackStreamed(zip: Uint8Array): Entry[] {
  const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const text = new TextDecoder();
  const entries: Entry[] = [];
  for (let i = 0; i + 46 <= zip.length; i++) {
    if (view.getUint32(i, true) !== 0x02014b50) continue;
    const method = view.getUint16(i + 10, true);
    const compressed = view.getUint32(i + 20, true);
    const nameLength = view.getUint16(i + 28, true);
    const extraLength = view.getUint16(i + 30, true);
    const commentLength = view.getUint16(i + 32, true);
    const offset = view.getUint32(i + 42, true);
    const name = text.decode(zip.subarray(i + 46, i + 46 + nameLength));
    const start =
      offset +
      30 +
      view.getUint16(offset + 26, true) +
      view.getUint16(offset + 28, true);
    const data = zip.subarray(start, start + compressed);
    entries.push({
      name,
      bytes: method === 0 ? new Uint8Array(data) : inflateRawSync(data),
    });
    i += 45 + nameLength + extraLength + commentLength;
  }
  return entries;
}

/** One part of a streamed package as text (see {@link unpackStreamed}). */
export function streamedPartOf(
  zip: Uint8Array,
  name: string,
): string | undefined {
  const found = unpackStreamed(zip).find((entry) => entry.name === name);
  return found && new TextDecoder().decode(found.bytes);
}

/**
 * The package again with one part's bytes spoilt, leaving the checksum
 * the file already carries: a reader that checks finds the mismatch.
 */
export function corrupt(zip: Uint8Array, name: string): Uint8Array {
  const out = new Uint8Array(zip);
  const view = new DataView(out.buffer);
  const text = new TextDecoder();
  for (let i = 0; i + 4 <= out.length; i++) {
    if (view.getUint32(i, true) !== 0x04034b50) continue;
    const nameLength = view.getUint16(i + 26, true);
    if (text.decode(out.subarray(i + 30, i + 30 + nameLength)) !== name)
      continue;
    const start = i + 30 + nameLength + view.getUint16(i + 28, true);
    out[start] = (out[start] ?? 0) ^ 0xff;
    return out;
  }
  throw new Error(`no part called ${name}`);
}

/** One part of a package as text, or `undefined` for no such part. */
export function partOf(zip: Uint8Array, name: string): string | undefined {
  const found = unpack(zip).find((entry) => entry.name === name);
  return found && new TextDecoder().decode(found.bytes);
}

/**
 * The package again with its parts changed: a function per name, given
 * the bytes and giving back new ones, or `undefined` to leave the part
 * out. Everything is stored (no compression), which every reader takes.
 */
export function repack(
  zip: Uint8Array,
  changes: Record<string, (bytes: Uint8Array) => Uint8Array | undefined>,
): Uint8Array {
  const kept: Entry[] = [];
  for (const entry of unpack(zip)) {
    const change = changes[entry.name];
    if (!change) {
      kept.push(entry);
      continue;
    }
    const bytes = change(entry.bytes);
    if (bytes !== undefined) kept.push({ name: entry.name, bytes });
  }
  return pack(kept);
}

/** A stored-only zip of those entries, in the order they are given. */
export function pack(entries: readonly Entry[]): Uint8Array {
  const encoder = new TextEncoder();
  const locals: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const entry of entries) {
    const name = encoder.encode(entry.name);
    const crc = crc32(entry.bytes);
    const local = new Uint8Array(30 + name.length + entry.bytes.length);
    const header = new DataView(local.buffer);
    header.setUint32(0, 0x04034b50, true);
    header.setUint16(4, 20, true);
    header.setUint32(14, crc, true);
    header.setUint32(18, entry.bytes.length, true);
    header.setUint32(22, entry.bytes.length, true);
    header.setUint16(26, name.length, true);
    local.set(name, 30);
    local.set(entry.bytes, 30 + name.length);
    locals.push(local);

    const record = new Uint8Array(46 + name.length);
    const directory = new DataView(record.buffer);
    directory.setUint32(0, 0x02014b50, true);
    directory.setUint16(4, 20, true);
    directory.setUint16(6, 20, true);
    directory.setUint32(16, crc, true);
    directory.setUint32(20, entry.bytes.length, true);
    directory.setUint32(24, entry.bytes.length, true);
    directory.setUint16(28, name.length, true);
    directory.setUint32(42, offset, true);
    record.set(name, 46);
    central.push(record);
    offset += local.length;
  }
  const size = central.reduce((total, one) => total + one.length, 0);
  const end = new Uint8Array(22);
  const tail = new DataView(end.buffer);
  tail.setUint32(0, 0x06054b50, true);
  tail.setUint16(8, entries.length, true);
  tail.setUint16(10, entries.length, true);
  tail.setUint32(12, size, true);
  tail.setUint32(16, offset, true);
  return join([...locals, ...central, end]);
}

function join(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(
    parts.reduce((total, one) => total + one.length, 0),
  );
  let at = 0;
  for (const one of parts) {
    out.set(one, at);
    at += one.length;
  }
  return out;
}

const TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let value = i;
    for (let bit = 0; bit < 8; bit++)
      value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    table[i] = value >>> 0;
  }
  return table;
})();

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = TABLE[(crc ^ byte) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}
