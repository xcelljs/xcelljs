import { describe, expect, it } from 'vitest';

import { deepFreeze, owned, ownedList } from './freeze';

describe('deepFreeze', () => {
  it('freezes what it is given, and all it holds', () => {
    const value = { a: [{ b: 1 }], c: null, d: 'x' };
    expect(deepFreeze(value)).toBe(value);
    expect(Object.isFrozen(value)).toBe(true);
    expect(Object.isFrozen(value.a)).toBe(true);
    expect(Object.isFrozen(value.a[0])).toBe(true);
    expect(deepFreeze(value)).toBe(value);
    expect(deepFreeze(3)).toBe(3);
  });
});

const SHAPE = { a: { b: true }, c: true } as const;

describe('owned', () => {
  it('copies what its owner could still change', () => {
    const given = { a: { b: 1 }, c: null };
    const kept = owned(given, SHAPE);
    given.a.b = 2;
    expect(kept).toEqual({ a: { b: 1 }, c: null });
    expect(Object.isFrozen(kept) && Object.isFrozen(kept.a)).toBe(true);
    expect(Object.isFrozen(given)).toBe(false);
    // Frozen on the outside only is not frozen.
    const shell = Object.freeze({ a: { b: 1 } });
    expect(owned(shell, SHAPE)).not.toBe(shell);
  });

  it('keeps what nobody can', () => {
    const fixed = deepFreeze({ a: { b: 1 } });
    expect(owned(fixed, SHAPE)).toBe(fixed);
    expect(owned('x', SHAPE)).toBe('x');
    expect(owned(null, SHAPE)).toBeNull();
  });

  it('reads a getter once, on a frozen object and on a class too', () => {
    let reads = 0;
    class Counted {
      get c() {
        return ++reads;
      }
    }
    const own = {
      get c() {
        return ++reads;
      },
    };
    const kept = [Object.freeze(own), Object.freeze(new Counted())].map((one) =>
      owned(one, SHAPE),
    );
    expect(kept).toEqual([{ c: 1 }, { c: 2 }]);
    expect([kept[0]!.c, kept[1]!.c, reads]).toEqual([1, 2, 2]);
  });

  it('leaves behind what the shape does not name', () => {
    for (const more of [{ d: 2 }, { [Symbol()]: 2 }])
      expect(
        Reflect.ownKeys(owned(deepFreeze({ c: 1, ...more }), SHAPE)),
      ).toEqual(['c']);
    const given = JSON.parse('{"c":1,"d":2,"__proto__":{"a":{"b":1}}}');
    const kept = owned(given, SHAPE);
    expect(Object.keys(kept)).toEqual(['c']);
    expect(Object.getPrototypeOf(kept)).toBe(Object.prototype);
  });
});

describe('ownedList', () => {
  const same = <T>(one: T) => one;

  it('copies a list that may change, and keeps one that may not', () => {
    const given = [1, 2];
    const kept = ownedList(given, same);
    given.push(3);
    expect(kept).toEqual([1, 2]);
    expect(ownedList(kept, same)).toBe(kept);
    expect(ownedList(kept, (one) => one + 1)).toEqual([2, 3]);
    const more = Object.freeze(Object.assign([1], { more: 2 }));
    expect(Object.keys(ownedList(more, same))).toEqual(['0']);
    let said = 'then';
    const told = Object.freeze(
      Object.defineProperty([''], 0, { get: () => said }),
    );
    const heard = ownedList(told, same);
    said = 'now';
    expect(heard).toEqual(['then']);
  });

  it('tells of a hole wherever it is', () => {
    const list = [1];
    list.length = 3;
    const seen: unknown[] = [];
    ownedList(list, (one, at) => {
      seen.push([one, at]);
      return one;
    });
    expect(seen).toEqual([
      [1, 0],
      [undefined, 1],
      [undefined, 2],
    ]);
  });
});
