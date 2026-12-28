import type { RandomAccessSource } from './source';

import { afterEach, describe, expect, it, vi } from 'vitest';

import { ZipError } from '../util/errors';
import { openSource, toRandomAccessSource } from './source';

const BYTES = new Uint8Array([0, 1, 2, 3, 4, 5, 6, 7]);

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('toRandomAccessSource', () => {
  it('reads ranges from a Uint8Array view, honouring its offset', async () => {
    const source = toRandomAccessSource(BYTES.subarray(2, 6));
    expect(source.size).toBe(4);
    expect(await source.read(1, 2)).toEqual(new Uint8Array([3, 4]));
    expect(await source.read(4, 0)).toEqual(new Uint8Array(0));
  });

  it('re-views Buffers as plain Uint8Arrays', async () => {
    const source = toRandomAccessSource(Buffer.from([9, 8, 7]));
    const chunk = await source.read(0, 3);
    expect(Object.getPrototypeOf(chunk)).toBe(Uint8Array.prototype);
    expect(chunk).toEqual(new Uint8Array([9, 8, 7]));
  });

  it('reads ranges from an ArrayBuffer', async () => {
    const source = toRandomAccessSource(BYTES.slice().buffer);
    expect(source.size).toBe(8);
    expect(await source.read(6, 2)).toEqual(new Uint8Array([6, 7]));
  });

  it('reads ranges from a Blob', async () => {
    const source = toRandomAccessSource(new Blob([BYTES as BlobPart]));
    expect(source.size).toBe(8);
    expect(await source.read(3, 3)).toEqual(new Uint8Array([3, 4, 5]));
  });

  it('passes custom sources through unchanged', () => {
    const custom: RandomAccessSource = {
      size: 0,
      read: async () => new Uint8Array(0),
    };
    expect(toRandomAccessSource(custom)).toBe(custom);
  });

  it('treats inputs as custom sources where Blob does not exist', () => {
    vi.stubGlobal('Blob', undefined);
    const custom: RandomAccessSource = {
      size: 1,
      read: async () => new Uint8Array(1),
    };
    expect(toRandomAccessSource(custom)).toBe(custom);
  });

  it.each([
    ['bytes', () => toRandomAccessSource(BYTES)],
    ['Blob', () => toRandomAccessSource(new Blob([BYTES as BlobPart]))],
  ])('rejects out-of-range reads from %s', async (_, make) => {
    const source = make();
    await expect(source.read(-1, 2)).rejects.toThrow(
      new RangeError('read [-1, 1) is outside the source (size 8)'),
    );
    await expect(source.read(2, -1)).rejects.toThrow(RangeError);
    await expect(source.read(6, 3)).rejects.toThrow(
      'read [6, 9) is outside the source (size 8)',
    );
    expect(await source.read(0, 8)).toEqual(BYTES);
  });
});

/** A stream of the given chunks; `cancel` records why it was cancelled. */
function streamOf(chunks: unknown[], cancelled: unknown[] = []) {
  let i = 0;
  return new ReadableStream<Uint8Array>({
    pull(controller) {
      if (i < chunks.length) controller.enqueue(chunks[i++] as Uint8Array);
      else controller.close();
    },
    cancel(reason) {
      cancelled.push(reason);
    },
  });
}

describe('openSource with a stream', () => {
  it('reads within a chunk as a view and across chunks as a copy', async () => {
    const chunks = [
      new Uint8Array([0, 1, 2]),
      new Uint8Array(0), // skipped
      Buffer.from([3]),
      new Uint8Array([4, 5, 6, 7]),
    ];
    const source = await openSource(streamOf(chunks), 100);
    expect(source.size).toBe(8);
    const view = await source.read(4, 3);
    expect(view).toEqual(new Uint8Array([4, 5, 6]));
    expect(view.buffer).toBe(chunks[3]!.buffer); // no copy
    expect(await source.read(1, 6)).toEqual(new Uint8Array([1, 2, 3, 4, 5, 6]));
    expect(await source.read(0, 8)).toEqual(BYTES);
    expect(await source.read(3, 1)).toEqual(new Uint8Array([3]));
    expect(Object.getPrototypeOf(await source.read(3, 1))).toBe(
      Uint8Array.prototype,
    );
    expect(await source.read(8, 0)).toEqual(new Uint8Array(0));
    await expect(source.read(6, 3)).rejects.toThrow(RangeError);
  });

  it('gives every range the same bytes for any chunking', async () => {
    const bytes = new Uint8Array(40).map((_, i) => i * 7);
    for (const size of [1, 3, 16, 40]) {
      const chunks = [];
      for (let i = 0; i < bytes.length; i += size)
        chunks.push(bytes.slice(i, i + size));
      const source = await openSource(streamOf(chunks), 100);
      for (let start = 0; start < bytes.length; start += 5)
        for (const length of [1, 4, 13])
          if (start + length <= bytes.length)
            expect(await source.read(start, length)).toEqual(
              bytes.subarray(start, start + length),
            );
    }
  });

  it('cancels a stream that is too large or yields something else', async () => {
    const cancelled: unknown[] = [];
    await expect(
      openSource(
        streamOf([new Uint8Array(6), new Uint8Array(6)], cancelled),
        10,
      ),
    ).rejects.toThrow(new ZipError('stream input exceeds 10 bytes'));
    expect(cancelled).toHaveLength(1);
    await expect(openSource(streamOf(['text'], cancelled), 10)).rejects.toThrow(
      TypeError,
    );
    expect(cancelled).toHaveLength(2);
  });

  it('gives the stream back, however it ended', async () => {
    const whole = streamOf([new Uint8Array(6)]);
    await openSource(whole, 10);
    expect(whole.locked).toBe(false);
    const large = streamOf([new Uint8Array(11)]);
    await expect(openSource(large, 10)).rejects.toThrow(ZipError);
    expect(large.locked).toBe(false);
    const broken = new ReadableStream<Uint8Array>({
      pull: (controller) => controller.error(new Error('gone')),
    });
    await expect(openSource(broken, 10)).rejects.toThrow('gone');
    expect(broken.locked).toBe(false);
  });

  it('fails without waiting for the cancellation to settle', async () => {
    // Cancelling one branch of a tee settles only once the other branch is
    // cancelled too; the error must not wait for that.
    const [read, unread] = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array(20));
      },
    }).tee();
    await expect(openSource(read, 10)).rejects.toThrow(ZipError);
    await expect(
      openSource(
        new ReadableStream({
          start(controller) {
            controller.enqueue('text');
          },
        }).tee()[0] as ReadableStream<Uint8Array>,
        10,
      ),
    ).rejects.toThrow(TypeError);
    await unread.cancel();
  });

  it('reports the size error even when cancelling fails', async () => {
    const stubborn = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array(20));
      },
      cancel() {
        throw new Error('cannot cancel');
      },
    });
    await expect(openSource(stubborn, 10)).rejects.toThrow(ZipError);
  });

  it('passes on an error from the stream', async () => {
    const failing = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array([1]));
        controller.error(new Error('network down'));
      },
    });
    await expect(openSource(failing, 10)).rejects.toThrow('network down');
  });

  it('reads an empty stream as an empty source', async () => {
    const source = await openSource(streamOf([]), 10);
    expect(source.size).toBe(0);
  });
});
