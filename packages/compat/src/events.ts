/** A listener, and what was given to `once` where it stands for one. */
interface Listener {
  (value: unknown): void;
  listener?: Listener;
}

/**
 * The little of Node's `EventEmitter` that ExcelJS's streaming reader
 * hands out: listeners are called in the order they were added, `once`
 * listeners are taken off before they run, and an `error` nobody
 * listens for is thrown rather than swallowed — as Node does.
 *
 * compat does not reach for Node, so this stands in its place. What
 * Node's emitter has besides (`prependListener`, `setMaxListeners`,
 * `listenerCount`, …) is not here.
 */
export class Emitter {
  private readonly listeners = new Map<string, Listener[]>();

  /** Calls `listener` every time `event` happens. */
  on(event: string, listener: (value: never) => void): this {
    const held = this.listeners.get(event);
    if (held) held.push(listener as Listener);
    else this.listeners.set(event, [listener as Listener]);
    return this;
  }

  /** Calls `listener` the first time `event` happens, and no more. */
  once(event: string, listener: (value: never) => void): this {
    let fired = false;
    const wrapper: Listener = (value) => {
      // Told twice before it could be taken off — an earlier listener
      // telling the same event again while this one is still in the
      // round being told — it still runs once, as Node's does.
      if (fired) return;
      fired = true;
      this.off(event, wrapper);
      (listener as Listener)(value);
    };
    // What was asked for, so that `off` can find it by that.
    wrapper.listener = listener as Listener;
    return this.on(event, wrapper);
  }

  /**
   * Takes one listener off; the others stay. A listener given to
   * `once` is taken off by the function that was given, as Node takes
   * it off.
   */
  off(event: string, listener: (value: never) => void): this {
    const held = this.listeners.get(event);
    if (!held) return this;
    const at = held.findIndex(
      (one) => one === listener || one.listener === listener,
    );
    if (at !== -1) held.splice(at, 1);
    if (held.length === 0) this.listeners.delete(event);
    return this;
  }

  /**
   * Tells the listeners, and says whether any were there. An `error`
   * with no listener is thrown, which is what Node's emitter does with
   * one: an error nobody is watching for is not a quiet one.
   */
  emit(event: string, value?: unknown): boolean {
    // A copy: a listener may add or take away listeners as it runs.
    const held = [...(this.listeners.get(event) ?? [])];
    if (held.length === 0) {
      if (event === 'error') throw value;
      return false;
    }
    for (const listener of held) listener(value);
    return true;
  }
}
