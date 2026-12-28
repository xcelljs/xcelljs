type Handler = (error?: unknown) => void;

/** A writable the bytes go to: Node's `stream.Writable`, read by duck. */
export interface WritableLike {
  write(chunk: Uint8Array): boolean;
  /**
   * Node calls `done` once everything is written, with what went wrong
   * if anything did, and so should a stand-in. One that says nothing at
   * all — no events, and an `end` that takes no `done` — is taken to
   * have finished when `end` returns.
   */
  end(done?: Handler): void;
  /**
   * How it says `drain`, `finish`, `error` and `close`. Either will do;
   * one with neither is never waited on for `drain`.
   */
  on?(event: string, handler: Handler): unknown;
  once?(event: string, handler: Handler): unknown;
  /** Either takes a handler back; without one they stay on the stream. */
  off?(event: string, handler: Handler): unknown;
  removeListener?(event: string, handler: Handler): unknown;
  /** Whether it takes nothing any more, as one closed too early does not. */
  readonly destroyed?: boolean;
  /** What it was destroyed with, which may be known before it is said. */
  readonly errored?: unknown;
  /** Whether it has shut, a moment before it says so. */
  readonly closed?: boolean;
  /** `false` until everything given has gone out. */
  readonly writableFinished?: boolean;
}

/** How much is written at once, so a slow stream can say it is full. */
const PIECE = 1 << 16;

/** How often a stream being waited on is asked whether it is still there. */
const LOOK_MS = 50;

/**
 * The stream the bytes go to, by Node's rules: a write says whether it
 * can take more, a stream that cannot says `drain` when it can again, and
 * one that fails says `error` — at any time, the closing included. One
 * whose other end has gone, as a response does when the browser stops the
 * download, says only `close`, and never `drain`; one made with
 * `emitClose: false` says not even that, so it is looked at as well.
 *
 * What the stream says is kept, and a failure is thrown from the next
 * write or the close, so it always reaches the commit. The stream is the
 * caller's: {@link release} takes back everything put on it.
 */
export class Outlet {
  private failure: { readonly error: Error } | undefined;
  /** Whether the stream has been told there is no more. */
  private ended = false;
  /** Whether it has said that all of it went out. */
  private finished = false;
  /** Whether it can take more, since the last write said it could not. */
  private drained = false;
  /** Whether it has said all it will about a failure. */
  private toldFailure = false;
  private released = false;
  /** Whatever is waiting on the stream, woken when it says something. */
  private waking: (() => void) | undefined;
  /** What was put on the stream, to be taken off it again. */
  private readonly handlers = new Map<string, Handler>();

  constructor(private readonly out: WritableLike) {
    // One listener each for the life of the writer: one per wait would
    // pile up on a stream that keeps asking for more.
    this.hear('drain', () => (this.drained = true));
    this.hear('finish', () => (this.finished = true));
    this.hear('error', (error) => {
      this.toldFailure = true;
      this.failed(error);
    });
    this.hear('close', () => {
      this.toldFailure = true;
      this.gone();
    });
  }

  /** Writes all of it, a piece at a time, closes the stream and lets go. */
  async all(making: Promise<Uint8Array>): Promise<void> {
    try {
      const bytes = await making;
      for (let at = 0; at < bytes.length; at += PIECE)
        await this.put(bytes.subarray(at, at + PIECE));
      await this.close();
    } finally {
      this.release();
    }
  }

  /** Writes a chunk, waiting where the stream says it is full. */
  async put(chunk: Uint8Array): Promise<void> {
    this.check();
    this.drained = false;
    // As Node's `pipe` does: only `false` says it is full.
    if (this.out.write(chunk) !== false || !this.speaks) return;
    await this.until(() => this.drained);
  }

  /**
   * Ends the stream and waits for it to say it is finished — by the
   * callback `end` takes, by `finish` or by `close`, whichever the
   * stream has — so that a failure in the finishing is thrown here.
   */
  async close(): Promise<void> {
    this.check();
    this.ended = true;
    // Node hands the callback what went wrong in the finishing, and says
    // `error` as well — but not always in that order, and a stand-in may
    // say it only here, so this is where it is taken.
    this.out.end((error?: unknown) => {
      // Node calls it with `null` where nothing went wrong.
      if (error !== undefined && error !== null) this.failed(error);
      this.finished = true;
      this.waking?.();
    });
    if (!this.speaks && this.out.end.length === 0) this.finished = true;
    await this.until(() => this.finished);
  }

  /**
   * Takes every listener off the stream. One that has failed and not said
   * so yet keeps the listener for that until it does: with nobody to hear
   * it, Node would end the process over an error already thrown here.
   */
  release(): void {
    this.released = true;
    const coming =
      this.failure !== undefined &&
      !this.toldFailure &&
      (!this.out.destroyed || !!this.out.errored);
    for (const [event, handler] of this.handlers)
      if (!coming || (event !== 'error' && event !== 'close'))
        this.forget(event, handler);
    // One that shut long ago has nothing left to say, and one that shut
    // just now says it before this.
    if (coming && this.out.closed)
      setTimeout(() => {
        this.toldFailure = true;
        this.release();
      });
  }

  /** Whether the stream has a way to say anything by itself. */
  private get speaks(): boolean {
    return !!(this.out.on ?? this.out.once);
  }

  private hear(event: string, heard: Handler): void {
    const { out } = this;
    const handler = (error?: unknown): void => {
      // `once` has let go of it by now, and the next one matters too.
      if (!out.on && !this.released) out.once!(event, handler);
      heard(error);
      this.waking?.();
      if (this.released) this.release();
    };
    this.handlers.set(event, handler);
    if (out.on) out.on(event, handler);
    else out.once?.(event, handler);
  }

  private forget(event: string, handler: Handler): void {
    const { out } = this;
    if (out.off) out.off(event, handler);
    else out.removeListener?.(event, handler);
    this.handlers.delete(event);
  }

  /** Keeps the first thing that went wrong, whatever shape it came in. */
  private failed(error: unknown): void {
    this.failure ??= {
      error:
        error instanceof Error
          ? error
          : new Error(String(error ?? 'the stream being written to failed')),
    };
  }

  /**
   * The stream takes nothing any more. That is how some say they have
   * finished, but not before the end was given to them, nor while they
   * say they have not.
   */
  private gone(): void {
    if (this.ended && (this.finished || this.out.writableFinished !== false))
      this.finished = true;
    else
      this.failed(
        this.out.errored ??
          new Error('the stream closed before everything was written to it'),
      );
  }

  private check(): void {
    // One closed before it came here has said so already, to nobody.
    if (this.out.destroyed) this.gone();
    if (this.failure) throw this.failure.error;
  }

  /** Waits for that to be so, or for the stream to fail. */
  private async until(so: () => boolean): Promise<void> {
    while (!this.failure && !so())
      await new Promise<void>((resolve) => {
        const look: { unref?(): void } & ReturnType<typeof setInterval> =
          setInterval(() => {
            if (this.out.destroyed) this.gone();
            if (this.failure || so()) this.waking!();
          }, LOOK_MS);
        // Looking is no reason to keep a process that has nothing else to do.
        look.unref?.();
        this.waking = () => {
          clearInterval(look);
          this.waking = undefined;
          resolve();
        };
      });
    this.check();
  }
}
