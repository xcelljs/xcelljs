import { describe, expect, it } from 'vitest';

import { isSingle, toRange } from './merge';

describe('reading a range the way ExcelJS names one', () => {
  it('takes a reference, two corners, four numbers or one array', () => {
    const square = { top: 1, left: 1, bottom: 2, right: 2 };
    expect(toRange(['A1:B2'])).toEqual(square);
    expect(toRange(['A1', 'B2'])).toEqual(square);
    expect(toRange([1, 1, 2, 2])).toEqual(square);
    expect(toRange([['A1:B2']])).toEqual(square);
    expect(toRange([[1, 1, 2, 2]])).toEqual(square);
    // The corners may come the other way round.
    expect(toRange(['B2:A1'])).toEqual(square);
    expect(toRange(['B2', 'A1'])).toEqual(square);
    expect(toRange([2, 2, 1, 1])).toEqual(square);
    // One address is a one-cell rectangle.
    expect(toRange(['E5'])).toEqual({ top: 5, left: 5, bottom: 5, right: 5 });
  });

  it('refuses what it cannot read', () => {
    expect(() => toRange([])).toThrow(/not nothing/);
    expect(() => toRange(['A1', 'B2', 'Sheet2'])).toThrow(/takes a range/);
    expect(() => toRange([{ top: 1 }])).toThrow(/takes a range/);
    expect(() => toRange(['nope'])).toThrow(/invalid range: nope/);
    expect(() => toRange(['A1', 'nope'])).toThrow(/invalid cell address/);
    expect(() => toRange([0, 1, 2, 2])).toThrow(/invalid row: 0/);
    expect(() => toRange([1, 1, 2, 0])).toThrow(/invalid column: 0/);
    expect(() => toRange([1, 1, 1.5, 2])).toThrow(/invalid row: 1.5/);
  });
});

describe('what a rectangle is', () => {
  it('says when a rectangle is one cell', () => {
    expect(isSingle({ top: 5, left: 5, bottom: 5, right: 5 })).toBe(true);
    expect(isSingle({ top: 5, left: 5, bottom: 5, right: 6 })).toBe(false);
    expect(isSingle({ top: 5, left: 5, bottom: 6, right: 5 })).toBe(false);
  });
});
