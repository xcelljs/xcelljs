import { ZipError } from '../util/errors';

/**
 * A byte source that supports reads at arbitrary offsets.
 *
 * A workbook is read from its end first, which needs this. Node.js callers
 * can adapt an `fs.promises.FileHandle` to this interface without loading
 * the whole file into memory.
 */
export interface RandomAccessSource {
  readonly size: number;
  read(offset: number, length: number): Promise<Uint8Array>;
}

/**
 * What an archive can be read from. A `ReadableStream` (a network response
 * body, say) is read to its end first and kept as the chunks it arrived in:
 * the central directory at the end of the archive says where every entry is,
 * and spreadsheet producers write the sheets before the parts needed to
 * decode them.
 */
export type ZipInput =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | ReadableStream<Uint8Array>
  | RandomAccessSource;

/** Resolves any input to a random-access source, reading a stream to its end. */
export async function openSource(
  input: ZipInput,
  maxStreamSize: number,
): Promise<RandomAccessSource> {
  if (isReadableStream(input)) return collectChunks(input, maxStreamSize);
  return toRandomAccessSource(input);
}

function isReadableStream(
  input: ZipInput,
): input is ReadableStream<Uint8Array> {
  return typeof (input as ReadableStream).getReader === 'function';
}

/**
 * Reads a stream into a list of its chunks, without joining them (which
 * would need twice the memory at the peak). The stream is cancelled when it
 * is too large or yields something other than bytes.
 */
async function collectChunks(
  stream: ReadableStream<Uint8Array>,
  maxSize: number,
): Promise<RandomAccessSource> {
  const reader = stream.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  // Ask the source to stop, but do not wait: cancelling one branch of a
  // tee()d stream settles only when the other branch is cancelled too.
  const fail = (error: Error): Error => {
    reader.cancel(error).catch(() => undefined);
    return error;
  };
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (!(value instanceof Uint8Array))
        throw fail(new TypeError('stream input must yield Uint8Array chunks'));
      if (value.byteLength === 0) continue;
      size += value.byteLength;
      if (size > maxSize)
        throw fail(new ZipError(`stream input exceeds ${maxSize} bytes`));
      // Re-view subclasses such as Node's Buffer as plain Uint8Arrays.
      chunks.push(
        new Uint8Array(value.buffer, value.byteOffset, value.byteLength),
      );
    }
  } finally {
    // The stream is the caller's, so the lock goes back, however it ended.
    reader.releaseLock();
  }
  return chunkSource(chunks, size);
}

/** Random access over chunks: a read within one chunk is a view, across chunks a copy. */
function chunkSource(chunks: Uint8Array[], size: number): RandomAccessSource {
  const starts: number[] = [];
  let offset = 0;
  for (const chunk of chunks) {
    starts.push(offset);
    offset += chunk.byteLength;
  }
  /** Index of the chunk holding byte `at` (0 <= at < size). */
  const find = (at: number): number => {
    let low = 0;
    let high = chunks.length - 1;
    while (low < high) {
      const mid = (low + high + 1) >> 1;
      if (starts[mid]! <= at) low = mid;
      else high = mid - 1;
    }
    return low;
  };
  return {
    size,
    read: async (offset, length) => {
      checkRange(offset, length, size);
      if (length === 0) return new Uint8Array(0);
      let index = find(offset);
      const first = chunks[index]!;
      const start = offset - starts[index]!;
      if (start + length <= first.byteLength)
        return first.subarray(start, start + length);
      const out = new Uint8Array(length);
      let written = 0;
      let from = start;
      while (written < length) {
        const chunk = chunks[index++]!;
        const part = chunk.subarray(from, from + (length - written));
        out.set(part, written);
        written += part.byteLength;
        from = 0;
      }
      return out;
    },
  };
}

export function toRandomAccessSource(
  input: Exclude<ZipInput, ReadableStream<Uint8Array>>,
): RandomAccessSource {
  // Re-view subclasses such as Node's Buffer so reads always yield plain Uint8Arrays.
  if (input instanceof Uint8Array) {
    return bytesSource(
      new Uint8Array(input.buffer, input.byteOffset, input.byteLength),
    );
  }
  if (input instanceof ArrayBuffer) return bytesSource(new Uint8Array(input));
  if (typeof Blob !== 'undefined' && input instanceof Blob)
    return blobSource(input);
  return input as RandomAccessSource;
}

function bytesSource(bytes: Uint8Array): RandomAccessSource {
  return {
    size: bytes.byteLength,
    read: async (offset, length) => {
      checkRange(offset, length, bytes.byteLength);
      return bytes.subarray(offset, offset + length);
    },
  };
}

function blobSource(blob: Blob): RandomAccessSource {
  return {
    size: blob.size,
    read: async (offset, length) => {
      checkRange(offset, length, blob.size);
      return new Uint8Array(
        await blob.slice(offset, offset + length).arrayBuffer(),
      );
    },
  };
}

function checkRange(offset: number, length: number, size: number): void {
  if (offset < 0 || length < 0 || offset + length > size) {
    throw new RangeError(
      `read [${offset}, ${offset + length}) is outside the source (size ${size})`,
    );
  }
}
