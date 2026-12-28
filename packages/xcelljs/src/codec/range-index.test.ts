import { describe, expect, it } from 'vitest';

import { parseRange } from '../model/address';
import { RangeIndex } from './range-index';

const item = (ref: string) => ({ ref, range: parseRange(ref)! });

describe('RangeIndex', () => {
  it('finds overlapping and exact items, and empties out', () => {
    const index = new RangeIndex<ReturnType<typeof item>>();
    expect(index.isEmpty).toBe(true);
    const a = item('B2:C3');
    const b = item('A10:Z500');
    index.add(a);
    index.add(b);
    expect(index.overlapping(parseRange('C3:D4')!)).toBe(a);
    expect(index.overlapping(parseRange('A1:A9')!)).toBeUndefined();
    expect(index.overlapping(parseRange('M100')!)).toBe(b);
    expect(index.exact(parseRange('B2:C3')!)).toBe(a);
    expect(index.exact(parseRange('B2:C4')!)).toBeUndefined();
    expect(index.exact(parseRange('XFD1:XFD2')!)).toBeUndefined();
    index.remove(a);
    index.remove(b);
    expect(index.isEmpty).toBe(true);
    expect(index.overlapping(parseRange('A1:Z500')!)).toBeUndefined();
  });
});
