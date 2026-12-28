import { describe, expect, it } from 'vitest';

import { getAttribute, isTrue, withAttribute } from './attributes';

const list = [
  { name: 'a', value: '1' },
  { name: 'x14ac:dyDescent', value: '0.25' },
];

describe('attribute lists', () => {
  it('reads attributes', () => {
    expect(getAttribute(list, 'a')).toBe('1');
    expect(getAttribute(list, 'b')).toBeUndefined();
  });

  it('sets in place, appends, removes, and never mutates the input', () => {
    expect(withAttribute(list, 'a', '2')).toEqual([
      { name: 'a', value: '2' },
      { name: 'x14ac:dyDescent', value: '0.25' },
    ]);
    expect(withAttribute(list, 'b', '3').map((a) => a.name)).toEqual([
      'a',
      'x14ac:dyDescent',
      'b',
    ]);
    expect(withAttribute(list, 'a', undefined)).toEqual([
      { name: 'x14ac:dyDescent', value: '0.25' },
    ]);
    expect(withAttribute(list, 'missing', undefined)).toEqual(list);
    expect(list).toHaveLength(2);
  });

  it('reads boolean attributes', () => {
    expect(isTrue('1')).toBe(true);
    expect(isTrue('true')).toBe(true);
    expect(isTrue('0')).toBe(false);
    expect(isTrue(undefined)).toBe(false);
    // The schema would collapse the whitespace around a boolean first, but
    // Excel does not: it showed columns whose `hidden` was padded this way
    // (16.115, 2026-11-25).
    expect(isTrue(' true ')).toBe(false);
    expect(isTrue('1 ')).toBe(false);
    expect(isTrue(' 1')).toBe(false);
    expect(isTrue('t rue')).toBe(false);
  });
});
