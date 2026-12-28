import { collectStream, streamFromBytes } from '../util/bytes';
import { ZipError } from '../util/errors';

/**
 * Raw DEFLATE via the platform's CompressionStream / DecompressionStream.
 *
 * These are available on Node.js >= 21.2, Bun, Deno, modern browsers and edge
 * runtimes, which covers every supported platform.
 */

type ByteTransform = ReadableWritablePair<Uint8Array, Uint8Array>;

export function createDeflateRaw(): ByteTransform {
  return paced(
    new CompressionStream('deflate-raw') as unknown as ByteTransform,
  );
}

export function createInflateRaw(): ByteTransform {
  return paced(
    new DecompressionStream('deflate-raw') as unknown as ByteTransform,
  );
}

/**
 * The transform, taking a chunk only once it is through with the last.
 *
 * `pipeThrough` sends chunks for as long as the other side says it has room,
 * and Node.js before 24.20 (22.20 among them) says so for
 * 16,384 of them, whatever their size: it counts chunks against a limit meant
 * in bytes. A whole sheet then waits in memory for a reader that is behind.
 * What it does keep to is when a write is over, so that is what this waits for.
 */
function paced({ readable, writable }: ByteTransform): ByteTransform {
  const writer = writable.getWriter();
  return {
    readable,
    writable: new WritableStream<Uint8Array>(
      {
        start(controller) {
          // Tells the source at once when the reader has cancelled or the data
          // is damaged, not when it next has something to write.
          writer.closed.catch((error: unknown) => controller.error(error));
        },
        write: (chunk) => writer.write(chunk),
        close: () => writer.close(),
        abort: (reason) => writer.abort(reason),
      },
      new CountQueuingStrategy({ highWaterMark: 1 }),
    ),
  };
}

export function deflateRaw(bytes: Uint8Array): Promise<Uint8Array> {
  return collectStream(streamFromBytes(bytes).pipeThrough(createDeflateRaw()));
}

/**
 * A pass-through that fails once more than `limit` bytes flow through it.
 * Used to stop decompression bombs that lie about their uncompressed size.
 */
export function createSizeLimit(
  limit: number,
  label: string,
): TransformStream<Uint8Array, Uint8Array> {
  let seen = 0;
  return new TransformStream({
    transform(chunk, controller) {
      seen += chunk.byteLength;
      if (seen > limit) {
        controller.error(
          new ZipError(`${label}: decompressed data exceeds ${limit} bytes`),
        );
        return;
      }
      controller.enqueue(chunk);
    },
  });
}
