/**
 * The writing end of a byte stream handed to a caller. A write settles once
 * the reader has taken what came before it, so memory does not grow while
 * the reader is behind.
 *
 * It is a `TransformStream` that knows at once when its reader leaves. On
 * its own, one tells its writing end a few microtasks after `cancel()` was
 * called, and a row added in between was taken for a reader already gone.
 */
export class Output {
  readonly readable: ReadableStream<Uint8Array>;
  private readonly writer: WritableStreamDefaultWriter<Uint8Array>;
  private readonly source: ReadableStreamDefaultReader<Uint8Array>;
  private controller!: ReadableStreamDefaultController<Uint8Array>;
  /** Why nothing more is taken, from whichever end said so first. */
  private stopped: { readonly reason: unknown } | undefined;

  constructor() {
    const pipe = new TransformStream<Uint8Array, Uint8Array>();
    this.writer = pipe.writable.getWriter();
    const source = (this.source = pipe.readable.getReader());
    this.readable = new ReadableStream<Uint8Array>(
      {
        start: (controller) => {
          this.controller = controller;
        },
        pull: async (controller) => {
          const { done, value } = await source.read();
          if (done) controller.close();
          else controller.enqueue(value);
        },
        // Called by `cancel()` itself, before it returns.
        cancel: (reason) => {
          this.stopped ??= { reason };
          return source.cancel(reason);
        },
      },
      // Nothing is asked for ahead of the reader.
      { highWaterMark: 0 },
    );
  }

  /** Whether nothing more is taken: its reader cancelled, or it was aborted. */
  get failed(): boolean {
    return this.stopped !== undefined;
  }

  /** Throws what the output {@link failed} with. */
  async reportFailure(): Promise<void> {
    throw this.stopped!.reason;
  }

  write(chunk: Uint8Array): Promise<void> {
    return this.failed ? this.reportFailure() : this.writer.write(chunk);
  }

  close(): Promise<void> {
    // Closing one that has failed would say only that it is closed.
    return this.failed ? this.reportFailure() : this.writer.close();
  }

  /**
   * Ends {@link readable} with an error, whether or not it is being read.
   *
   * The pipe is cut from its reading end. Aborting the writing end waits
   * for a write under way, and that one waits for a reader that may never
   * read again: neither ever settled.
   */
  abort(reason: unknown): Promise<void> {
    this.stopped ??= { reason };
    this.controller.error(reason);
    return this.source.cancel(reason);
  }
}
