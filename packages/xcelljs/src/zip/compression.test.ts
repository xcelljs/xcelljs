import { describe, expect, it } from 'vitest';

import { collectStream, streamFromBytes, utf8Encode } from '../util/bytes';
import { ZipError } from '../util/errors';
import {
  createDeflateRaw,
  createInflateRaw,
  createSizeLimit,
  deflateRaw,
} from './compression';

function inflate(bytes: Uint8Array): Promise<Uint8Array> {
  return collectStream(streamFromBytes(bytes).pipeThrough(createInflateRaw()));
}

function streamOf(chunks: Uint8Array[]): ReadableStream<Uint8Array> {
  return new ReadableStream({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(chunk);
      controller.close();
    },
  });
}

describe('raw DEFLATE', () => {
  it('compresses repetitive data and inflates it back', async () => {
    const input = utf8Encode('<row/>'.repeat(1000));
    const deflated = await deflateRaw(input);
    expect(deflated.byteLength).toBeLessThan(input.byteLength / 10);
    // Raw DEFLATE has no zlib header (0x78 ..) or gzip magic (0x1f 0x8b).
    expect(deflated[0]).not.toBe(0x78);
    expect(await inflate(deflated)).toEqual(input);
  });

  it('streams through createDeflateRaw', async () => {
    const parts = [utf8Encode('abc'), utf8Encode('def')];
    const deflated = await collectStream(
      streamOf(parts).pipeThrough(createDeflateRaw()),
    );
    expect(await inflate(deflated)).toEqual(utf8Encode('abcdef'));
  });

  it('deflates empty input to a valid empty stream', async () => {
    expect(await inflate(await deflateRaw(new Uint8Array(0)))).toEqual(
      new Uint8Array(0),
    );
  });

  it('rejects corrupt DEFLATE data', async () => {
    await expect(inflate(new Uint8Array([0xff, 0xff, 0xff]))).rejects.toThrow();
  });
});

/** 64 KB chunks of noise from a source that counts what is taken of it. */
function counted(bytes: Uint8Array) {
  const seen = { taken: 0, cancelled: undefined as unknown };
  const stream = new ReadableStream<Uint8Array>(
    {
      pull(controller) {
        if (seen.taken >= bytes.length) return controller.close();
        controller.enqueue(bytes.slice(seen.taken, seen.taken + 65_536));
        seen.taken += 65_536;
      },
      cancel(reason) {
        seen.cancelled = reason;
      },
    },
    { highWaterMark: 0 },
  );
  return { seen, stream };
}

/** Bytes that do not compress. */
function noise(length: number): Uint8Array {
  const bytes = new Uint8Array(length);
  let state = 1;
  for (let i = 0; i < length; i++) {
    state = (Math.imul(state, 1_103_515_245) + 12_345) >>> 0;
    bytes[i] = state >>> 16;
  }
  return bytes;
}

const settled = () => new Promise((resolve) => setTimeout(resolve, 100));

describe('a reader that is behind', () => {
  const plain = noise(8_000_000);

  it.each([
    ['deflating', createDeflateRaw, () => Promise.resolve(plain)],
    ['inflating', createInflateRaw, () => deflateRaw(plain)],
  ])('holds the source back when %s', async (_what, create, input) => {
    const bytes = await input();
    const { seen, stream } = counted(bytes);
    const reader = stream.pipeThrough(create()).getReader();
    await reader.read();
    await settled();
    // Some for each of the buffers on the way, and not the 8 MB there are.
    expect(seen.taken).toBeLessThan(1_000_000);
    let length = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      length += value.length;
    }
    expect(length).toBeGreaterThan(7_000_000);
    expect(seen.taken).toBeGreaterThanOrEqual(bytes.length);
  });

  it('tells the source when it stops reading', async () => {
    const { seen, stream } = counted(plain);
    const reader = stream.pipeThrough(createDeflateRaw()).getReader();
    await reader.read();
    await reader.cancel('enough');
    await settled();
    expect(seen.cancelled).toBeDefined();
    expect(seen.taken).toBeLessThan(1_000_000);
  });

  it('hears of a source that fails', async () => {
    const stream = new ReadableStream<Uint8Array>({
      pull: () => Promise.reject(new Error('unplugged')),
    });
    await expect(
      collectStream(stream.pipeThrough(createDeflateRaw())),
    ).rejects.toThrow('unplugged');
  });
});

describe('createSizeLimit', () => {
  it('passes data up to the limit through unchanged', async () => {
    const out = await collectStream(
      streamOf([new Uint8Array([1, 2]), new Uint8Array([3])]).pipeThrough(
        createSizeLimit(3, 'a.xml'),
      ),
    );
    expect(out).toEqual(new Uint8Array([1, 2, 3]));
  });

  it('fails with a ZipError once the total exceeds the limit', async () => {
    const result = collectStream(
      streamOf([new Uint8Array([1, 2]), new Uint8Array([3, 4])]).pipeThrough(
        createSizeLimit(3, 'a.xml'),
      ),
    );
    await expect(result).rejects.toThrow(ZipError);
    await expect(result).rejects.toThrow(
      'a.xml: decompressed data exceeds 3 bytes',
    );
  });
});
