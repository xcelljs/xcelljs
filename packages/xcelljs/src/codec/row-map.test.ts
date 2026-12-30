import { describe, expect, it, vi } from 'vitest';

import { RowMap } from './row-map';

describe('RowMap', () => {
  it('knows its last row, whatever order the rows came in', () => {
    const rows = new RowMap<string>();
    expect(rows.last).toBe(0);
    rows.set(7, 'a').set(3, 'b');
    expect(rows.last).toBe(7);
    expect([...rows.keys()]).toEqual([7, 3]);
    rows.set(7, 'c');
    expect([rows.last, rows.get(7)]).toEqual([7, 'c']);
  });

  it('goes back to the row before when the last one goes', () => {
    const rows = new RowMap<string>();
    for (const row of [1, 2, 3, 4, 6]) rows.set(row, 'x');
    rows.delete(2);
    expect(rows.last).toBe(6);
    rows.delete(6);
    expect(rows.last).toBe(4);
    rows.delete(4);
    rows.delete(3);
    expect(rows.last).toBe(1);
    rows.delete(1);
    expect(rows.last).toBe(0);
    rows.set(5, 'x');
    rows.clear();
    expect(rows.last).toBe(0);
  });

  it('looks at the rows, not at the gap, where the gap is longer', () => {
    const rows = new RowMap<string>();
    for (const row of [2, 1, 1_048_576]) rows.set(row, 'x');
    rows.delete(1_048_576);
    const has = vi.spyOn(rows, 'has');
    expect(rows.last).toBe(2);
    expect(has.mock.calls.length).toBeLessThan(5);
  });

  it('does not walk the rows when one is added to the end', () => {
    const rows = new RowMap<string>().set(1, 'x');
    const keys = vi.spyOn(rows, 'keys');
    const has = vi.spyOn(rows, 'has');
    for (let row = 2; row <= 1000; row++) rows.set(rows.last + 1, 'x');
    expect(rows.last).toBe(1000);
    expect(keys).not.toHaveBeenCalled();
    expect(has.mock.calls.length).toBeLessThan(2100);
  });
});
