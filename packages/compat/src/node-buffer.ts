/** What is used of Node's `Buffer`. */
interface BufferMaker {
  from(
    buffer: ArrayBuffer,
    offset: number,
    length: number,
  ): Uint8Array<ArrayBuffer>;
}

/**
 * The same bytes as a Node `Buffer`, where there is one: ExcelJS gives one,
 * and code goes on to call `toString('base64')` on it, which a `Uint8Array`
 * answers with its numbers. Nothing is copied. Elsewhere, in a browser for
 * one, the bytes are given as they are.
 *
 * It is looked up on `globalThis`: an `import` of `node:buffer`, or the bare
 * name, has a bundler put a `Buffer` of its own in what it makes for the
 * browser.
 */
export function asBuffer(
  bytes: Uint8Array<ArrayBuffer>,
): Uint8Array<ArrayBuffer> {
  const { Buffer } = globalThis as { Buffer?: BufferMaker };
  return Buffer === undefined
    ? bytes
    : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}
