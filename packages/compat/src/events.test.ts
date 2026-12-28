import { describe, expect, it } from 'vitest';

import { Emitter } from './events';

describe('the little emitter a streaming read hands out', () => {
  it('tells the listeners in turn, and lets them go', () => {
    const said: string[] = [];
    const held = new Emitter();
    const first = (value: never) => said.push(`first ${String(value)}`);
    expect(held.on('row', first)).toBe(held);
    held.on('row', (value: never) => said.push(`second ${String(value)}`));
    held.once('row', (value: never) => said.push(`once ${String(value)}`));
    expect(held.emit('row', 1)).toBe(true);
    // A `once` listener is gone before it runs, so it hears only the
    // first one; the others hear every one.
    expect(held.emit('row', 2)).toBe(true);
    expect(held.off('row', first)).toBe(held);
    held.emit('row', 3);
    expect(said).toEqual([
      'first 1',
      'second 1',
      'once 1',
      'first 2',
      'second 2',
      'second 3',
    ]);
    // Nothing listening is nothing to tell.
    expect(held.emit('end')).toBe(false);
    // Taking off a listener that was never on, by name or by event.
    expect(held.off('end', first)).toBe(held);
    expect(held.off('row', first)).toBe(held);
    const once = new Emitter();
    once.on('row', first);
    once.off('row', first);
    expect(once.emit('row', 4)).toBe(false);
  });

  it('lets a `once` listener go, and runs it once however it is told', () => {
    // Node takes a `once` listener off by the function that was given,
    // not by the one it wrapped it in (measured).
    const held = new Emitter();
    let count = 0;
    const fn = () => count++;
    held.once('finished', fn);
    held.off('finished', fn);
    held.emit('finished');
    expect(count).toBe(0);
    // An earlier listener telling the same event again, before the
    // round it is in has reached the `once` listener: Node runs it
    // once all the same (measured).
    const nested = new Emitter();
    let again = false;
    nested.on('finished', () => {
      if (again) return;
      again = true;
      nested.emit('finished');
    });
    nested.once('finished', fn);
    nested.emit('finished');
    expect(count).toBe(1);
  });

  it('throws an error nobody is listening for, as Node does', () => {
    const held = new Emitter();
    expect(() => held.emit('error', new Error('nope'))).toThrow(/nope/);
    let said: unknown;
    held.on('error', (error: never) => (said = error));
    expect(held.emit('error', new Error('told'))).toBe(true);
    expect(said).toEqual(new Error('told'));
  });
});
