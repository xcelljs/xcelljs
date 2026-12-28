import { describe, expect, it } from 'vitest';

import { collectStream } from './bytes';
import { Output } from './output';

const bytes = (...values: number[]) => Uint8Array.from(values);

describe('Output', () => {
  it('gives the reader what is written, in order', async () => {
    const output = new Output();
    const read = collectStream(output.readable);
    void output.write(bytes(1));
    void output.write(bytes(2, 3));
    await output.close();
    expect(await read).toEqual(bytes(1, 2, 3));
  });

  it('takes a write only once the reader asks for it', async () => {
    const output = new Output();
    let taken = 0;
    void output.write(bytes(1)).then(() => taken++);
    void output.write(bytes(2)).then(() => taken++);
    const settle = () => new Promise((resolve) => setTimeout(resolve, 5));
    await settle();
    expect(taken).toBe(0);
    const reader = output.readable.getReader();
    expect((await reader.read()).value).toEqual(bytes(1));
    await settle();
    expect(taken).toBe(1);
    expect((await reader.read()).value).toEqual(bytes(2));
    await settle();
    expect(taken).toBe(2);
  });

  it('has failed as soon as cancel() is called', async () => {
    const reason = new Error('gone');
    for (const reading of [false, true]) {
      const output = new Output();
      expect(output.failed).toBe(false);
      const reader = output.readable.getReader();
      const read = reading ? reader.read() : undefined;
      const cancelling = reader.cancel(reason);
      expect(output.failed).toBe(true);
      await expect(output.reportFailure()).rejects.toBe(reason);
      await expect(output.write(bytes(1))).rejects.toBe(reason);
      await cancelling;
      await expect(output.close()).rejects.toBe(reason);
      expect(await read).toEqual(
        reading ? { done: true, value: undefined } : undefined,
      );
    }
  });

  it('breaks the reader off when it is aborted', async () => {
    const reason = new Error('stop');
    const output = new Output();
    // Not reading, only waiting to hear how it ends.
    const { closed } = output.readable.getReader();
    const ended = expect(closed).rejects.toBe(reason);
    await output.abort(reason);
    await ended;
    expect(output.failed).toBe(true);
    await expect(output.reportFailure()).rejects.toBe(reason);
  });

  it('is aborted while a write waits for a reader that stopped', async () => {
    const reason = new Error('stop');
    const output = new Output();
    const reader = output.readable.getReader();
    const first = output.write(bytes(1));
    await reader.read();
    await first;
    const waiting = [output.write(bytes(2)), output.write(bytes(3))].map(
      (write) => expect(write).rejects.toBe(reason),
    );
    await new Promise((go) => setTimeout(go, 1));
    await output.abort(reason);
    await Promise.all(waiting);
    await expect(reader.read()).rejects.toBe(reason);
    // The first reason stands.
    await output.abort(new Error('again'));
    await expect(output.reportFailure()).rejects.toBe(reason);
  });
});
