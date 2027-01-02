import { describe, expect, it } from 'vitest';

import { Live, plainCopy } from './live';

interface Held {
  name?: string;
  list: { n: number }[];
  color?: { argb?: string };
}

/** A place that keeps what is written to it as JSON, and counts. */
function place(first: Held) {
  const home = {
    text: JSON.stringify(first),
    writes: 0,
    refuses: false,
    mark: () => home.text,
    name: () => 'the thing',
    write: (value: Held) => {
      if (home.refuses) throw new Error('no');
      home.writes++;
      home.text = JSON.stringify(value);
    },
    now: () => JSON.parse(home.text) as Held,
  };
  const live = new Live<Held>(home.now(), home, home.mark());
  return { home, live, value: live.value };
}

describe('a value handed over live', () => {
  it('takes what is set, added and deleted to its place', () => {
    const { home, value } = place({ name: 'a', list: [{ n: 1 }], color: {} });
    value.name = 'b';
    value.color!.argb = 'FF';
    value.list[0]!.n = 2;
    expect(home.now()).toEqual({
      name: 'b',
      list: [{ n: 2 }],
      color: { argb: 'FF' },
    });
    delete value.color;
    Object.defineProperty(value, 'name', { value: 'c' });
    expect(home.now()).toEqual({ name: 'c', list: [{ n: 2 }] });
    expect(value).toEqual(home.now());
    expect(home.writes).toBe(5);
    // Nothing is written for what changes nothing.
    value.name = 'c';
    delete value.color;
    expect(home.writes).toBe(5);
  });

  it('takes an array method as one change', () => {
    const { home, value } = place({ list: [{ n: 3 }, { n: 1 }] });
    expect(value.list.push({ n: 2 })).toBe(3);
    expect(value.list.sort((a, b) => a.n - b.n)).toBe(value.list);
    expect(value.list.splice(0, 1)).toEqual([{ n: 1 }]);
    expect(home.now().list).toEqual([{ n: 2 }, { n: 3 }]);
    expect(home.writes).toBe(3);
    value.list.length = 1;
    expect(home.now().list).toEqual([{ n: 2 }]);
    // Methods that only read are the array's own.
    expect(value.list.map(({ n }) => n)).toEqual([2]);
    expect(Array.isArray(value.list)).toBe(true);
  });

  it('hands over the same object for the same part', () => {
    const { value } = place({ list: [{ n: 1 }], color: {} });
    expect(value.color).toBe(value.color);
    expect(value.list[0]).toBe(value.list[0]);
  });

  it('is as it was where the place turns a change down', () => {
    const { home, value } = place({ name: 'a', list: [{ n: 1 }] });
    home.refuses = true;
    expect(() => (value.name = 'b')).toThrow('no');
    expect(() => (value.color = {})).toThrow('no');
    expect(() => delete value.name).toThrow('no');
    expect(() => value.list.push({ n: 2 })).toThrow('no');
    expect(() => value.list.pop()).toThrow('no');
    expect(value).toEqual({ name: 'a', list: [{ n: 1 }] });
  });

  it('ties nothing to the object a part came from', () => {
    const { home, value } = place({ list: [] });
    const other = place({ list: [], color: { argb: 'AA' } });
    const color = { argb: 'FF' };
    value.color = color;
    color.argb = '00';
    expect(home.now().color).toEqual({ argb: 'FF' });
    value.color = other.value.color!;
    value.color!.argb = 'BB';
    expect(home.now().color).toEqual({ argb: 'BB' });
    expect(other.home.now().color).toEqual({ argb: 'AA' });
  });

  it('writes nothing for a part that was taken out', () => {
    const { home, value } = place({ list: [{ n: 1 }], color: { argb: 'A' } });
    const { color } = value;
    const first = value.list.shift()!;
    delete value.color;
    color!.argb = 'B';
    first.n = 9;
    expect([color, first]).toEqual([{ argb: 'B' }, { n: 9 }]);
    expect(home.now()).toEqual({ list: [] });
  });

  it('goes its own way once another value is in its place', () => {
    const { home, live, value } = place({ name: 'a', list: [] });
    expect(live.stands(home.mark())).toBe(true);
    live.replacedBy(value);
    value.name = 'b';
    expect(home.now().name).toBe('b');
    live.replacedBy({});
    expect(live.stands(home.mark())).toBe(false);
    value.name = 'c';
    expect([value.name, home.now().name]).toEqual(['c', 'b']);
  });

  it('refuses to write over what it has not seen', () => {
    const { home, live, value } = place({ name: 'a', list: [] });
    home.text = '{"name":"z","list":[]}';
    expect(live.stands(home.mark())).toBe(false);
    expect(() => (value.name = 'b')).toThrow(
      'the thing has changed since this object was read from it: read it again',
    );
    expect(value.name).toBe('a');
    expect(home.now().name).toBe('z');
  });
});

describe('plainCopy', () => {
  it('copies objects and arrays, and nothing else', () => {
    const when = new Date(0);
    const bare = Object.assign(Object.create(null) as object, { a: [1] });
    const given = { when, bare, none: null };
    const copy = plainCopy(given) as typeof given;
    expect(copy).toEqual({ when, bare: { a: [1] }, none: null });
    expect(copy.when).toBe(when);
    expect(copy.bare).not.toBe(bare);
  });
});
