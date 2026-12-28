import { describe, expect, it } from 'vitest';

import { withAttribute } from './attributes';
import { Columns } from './columns';
import { Spelling } from './namespace';

const foo = [{ name: 'foo', value: 'x' }];

describe('Columns', () => {
  it('splits a range into three, each keeping the original attributes', () => {
    const cols = new Columns([{ min: 2, max: 6, attributes: foo, block: 0 }]);
    cols.update(4, (a) => withAttribute(a, 'width', '20'));
    expect(cols.ranges).toEqual([
      { min: 2, max: 3, attributes: foo, block: 0 },
      {
        min: 4,
        max: 4,
        attributes: [...foo, { name: 'width', value: '20' }],
        block: 0,
      },
      { min: 5, max: 6, attributes: foo, block: 0 },
    ]);
    expect(cols.isModified).toBe(true);
  });

  it('splits at the edges without empty pieces', () => {
    const cols = new Columns([{ min: 2, max: 3, attributes: foo, block: 0 }]);
    cols.update(2, (a) => withAttribute(a, 'hidden', '1'));
    cols.update(3, (a) => withAttribute(a, 'hidden', '1'));
    expect(cols.ranges.map((r) => [r.min, r.max])).toEqual([
      [2, 2],
      [3, 3],
    ]);
  });

  it('removes a column whose attributes become empty', () => {
    const cols = new Columns([{ min: 1, max: 3, attributes: foo, block: 0 }]);
    cols.update(2, () => []);
    expect(cols.ranges.map((r) => [r.min, r.max])).toEqual([
      [1, 1],
      [3, 3],
    ]);
  });

  it('inserts a new column in order, and ignores an empty insert', () => {
    const cols = new Columns([
      { min: 1, max: 1, attributes: foo, block: 0 },
      { min: 5, max: 5, attributes: foo, block: 0 },
    ]);
    cols.update(3, () => []);
    expect(cols.isModified).toBe(false);
    cols.update(3, () => foo);
    cols.update(9, () => foo);
    expect(cols.ranges.map((r) => r.min)).toEqual([1, 3, 5, 9]);
  });

  it('keeps overlapping ranges read from a file and resolves to the first', () => {
    const cols = new Columns([
      { min: 1, max: 5, attributes: [{ name: 'width', value: '1' }], block: 0 },
      { min: 3, max: 3, attributes: [{ name: 'width', value: '9' }], block: 0 },
    ]);
    expect(cols.find(3)!.attributes).toEqual([{ name: 'width', value: '1' }]);
    expect(cols.find(6)).toBeUndefined();
  });

  it('serializes with the part’s prefix and escapes values; nothing for no ranges', () => {
    const cols = new Columns([
      { min: 1, max: 2, attributes: [{ name: 'x', value: 'a"b' }], block: 0 },
    ]);
    expect(cols.serialize(new Spelling('x', false, 'r'))).toBe(
      '<x:cols><x:col min="1" max="2" x="a&quot;b"/></x:cols>',
    );
    expect(new Columns().serialize(Spelling.DEFAULT)).toBe('');
  });

  it('moves ranges with column edits', () => {
    const w = (min: number, max: number) => ({
      min,
      max,
      attributes: foo,
      block: 0,
    });
    const cols = (at: number, count: number) =>
      ({ axis: 'col', at, count }) as const;
    const shifted = (at: number, count: number) => {
      const columns = new Columns([w(3, 5), w(8, 8), w(10, 16_384)]);
      const changed = columns.shift(cols(at, count));
      return {
        changed,
        ranges: columns.ranges.map((r) => [r.min, r.max]),
        columns,
      };
    };
    // Inserted inside a range: it splits around the new columns.
    expect(shifted(4, 2).ranges).toEqual([
      [3, 3],
      [6, 7],
      [10, 10],
      [12, 16_384],
    ]);
    expect(shifted(1, 1).ranges).toEqual([
      [4, 6],
      [9, 9],
      [11, 16_384],
    ]);
    // Pushed past the last column: it stops there, or goes.
    expect(shifted(9, 16_380).ranges).toEqual([
      [3, 5],
      [8, 8],
    ]);
    // Deleted: ranges shrink, join across the gap, or go.
    expect(shifted(4, -5).ranges).toEqual([
      [3, 3],
      [5, 16_379],
    ]);
    expect(shifted(8, -1).ranges).toEqual([
      [3, 5],
      [9, 16_383],
    ]);
    expect(shifted(2, -2).ranges).toEqual([
      [2, 3],
      [6, 6],
      [8, 16_382],
    ]);
    // Nothing to move: unchanged.
    const none = new Columns([w(3, 5)]);
    expect(none.shift(cols(9, 1))).toBe(false);
    expect(none.isModified).toBe(false);
    const moved = shifted(1, 1);
    expect(moved.changed).toBe(true);
    expect(moved.columns.isModified).toBe(true);
  });
});
