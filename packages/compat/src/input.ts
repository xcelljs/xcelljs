import { XcellError } from '@xcelljs/core';

/** The bytes to read: what `xlsx.load` takes, or anything handing over chunks. */
export type ReaderInput =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | ReadableStream<Uint8Array>
  | AsyncIterable<Uint8Array>
  | Iterable<Uint8Array>;

/** Everything the input holds, as the core's reader takes it. */
export async function bytesOf(
  input: ReaderInput,
): Promise<Uint8Array | ArrayBuffer | Blob | ReadableStream<Uint8Array>> {
  if (
    input instanceof Uint8Array ||
    input instanceof ArrayBuffer ||
    input instanceof Blob ||
    input instanceof ReadableStream
  )
    return input;
  const chunks: Uint8Array[] = [];
  const take = (chunk: Uint8Array): void => {
    // What a Node stream told of an encoding hands over, its bytes gone.
    if (typeof chunk === 'string')
      throw new XcellError(
        'an xlsx file is read from bytes, and this stream gives text; leave its encoding unset',
      );
    if (!isBytes(chunk))
      throw new XcellError(
        'an xlsx file is read from bytes, and this stream hands over something else',
      );
    chunks.push(new Uint8Array(chunk));
  };
  // Copied as it arrives: a stream may hand the same buffer over again
  // with the next chunk in it.
  if (Symbol.asyncIterator in input)
    for await (const chunk of input) take(chunk);
  else for (const chunk of input) take(chunk);
  return joined(chunks);
}

/**
 * Whether a chunk is bytes. A number is not: `new Uint8Array(3)` is three
 * bytes nobody sent. By name rather than `instanceof`, because a test
 * runner may give the code a `Uint8Array` of its own.
 */
export function isBytes(chunk: unknown): chunk is Uint8Array {
  return Object.prototype.toString.call(chunk) === '[object Uint8Array]';
}

/** Chunks of bytes as one block of bytes. */
export function joined(chunks: readonly Uint8Array[]): Uint8Array {
  const bytes = new Uint8Array(chunks.reduce((n, part) => n + part.length, 0));
  let at = 0;
  for (const part of chunks) {
    bytes.set(part, at);
    at += part.length;
  }
  return bytes;
}
