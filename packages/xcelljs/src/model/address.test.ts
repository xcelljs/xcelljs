import { describe, expect, it } from 'vitest';

import { XcellError } from '../util/errors';
import {
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  columnName,
  formatAddress,
  formatRange,
  parseAddress,
  parseRange,
  rangeContains,
} from './address';

describe('addresses', () => {
  it('uses Excel grid limits', () => {
    expect(MAX_ROWS).toBe(1_048_576);
    expect(MAX_COLUMNS).toBe(16_384);
  });

  it.each([
    [1, 'A'],
    [26, 'Z'],
    [27, 'AA'],
    [52, 'AZ'],
    [702, 'ZZ'],
    [703, 'AAA'],
    [16_384, 'XFD'],
  ])('column %i is %s', (index, name) => {
    expect(columnName(index)).toBe(name);
    expect(columnIndex(name)).toBe(index);
    expect(columnIndex(name.toLowerCase())).toBe(index);
  });

  it.each([0, -1, 16_385, 1.5, Number.NaN])('columnName(%d) throws', (col) => {
    expect(() => columnName(col)).toThrow(XcellError);
    expect(() => columnName(col)).toThrow(/column out of range/);
  });

  it.each(['', 'ABCD', 'XFE', 'ZZZ', 'A1', '@', '[', '`', '{', 'A-'])(
    'columnIndex(%j) is undefined',
    (name) => {
      expect(columnIndex(name)).toBeUndefined();
    },
  );

  it('parses addresses, absolute or not', () => {
    expect(parseAddress('B3')).toEqual({ row: 3, col: 2 });
    expect(parseAddress('$B$3')).toEqual({ row: 3, col: 2 });
    expect(parseAddress('b$3')).toEqual({ row: 3, col: 2 });
    expect(parseAddress('XFD1048576')).toEqual({ row: MAX_ROWS, col: 16_384 });
  });

  it.each(['A0', 'A1048577', 'XFE1', '1A', 'A', '1', '', 'A01', '$$A1', ' A1'])(
    'parseAddress(%j) is undefined',
    (text) => {
      expect(parseAddress(text)).toBeUndefined();
    },
  );

  it('accepts exactly what the reference grammar accepts', () => {
    const grammar = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/;
    const reference = (text: string) => {
      const m = grammar.exec(text);
      if (!m) return undefined;
      const col = columnIndex(m[1]!);
      const row = Number(m[2]);
      return col === undefined || row > MAX_ROWS ? undefined : { row, col };
    };
    const parts = [
      '',
      '$',
      'A',
      'z',
      'AB',
      'XFD',
      'XFE',
      'ABCD',
      '@',
      '[',
      '`',
      '{',
      'é',
    ];
    const tails = [
      '',
      '$',
      '0',
      '1',
      '01',
      '9',
      '1048576',
      '1048577',
      '12345678',
      '1$',
      '1A',
      ' ',
    ];
    for (const a of parts)
      for (const b of parts)
        for (const c of tails) {
          const text = a + b + c;
          expect(parseAddress(text), text).toEqual(reference(text));
        }
  });

  it('formats addresses and rejects rows outside the grid', () => {
    expect(formatAddress({ row: 3, col: 2 })).toBe('B3');
    for (const row of [0, MAX_ROWS + 1, 1.5]) {
      expect(() => formatAddress({ row, col: 1 })).toThrow(/row out of range/);
    }
    expect(() => formatAddress({ row: 1, col: 0 })).toThrow(
      /column out of range/,
    );
  });

  it('parses ranges in any corner order', () => {
    expect(parseRange('C3:A1')).toEqual({
      top: 1,
      left: 1,
      bottom: 3,
      right: 3,
    });
    expect(parseRange('A3:C1')).toEqual({
      top: 1,
      left: 1,
      bottom: 3,
      right: 3,
    });
    expect(parseRange('B2')).toEqual({ top: 2, left: 2, bottom: 2, right: 2 });
    expect(parseRange('A1:')).toBeUndefined();
    expect(parseRange(':A1')).toBeUndefined();
    expect(parseRange('A1:B2:C3')).toBeUndefined();
    expect(parseRange('nope')).toBeUndefined();
  });

  it('formats single cells and ranges', () => {
    expect(formatRange(parseRange('B2')!)).toBe('B2');
    expect(formatRange(parseRange('A1:XFD1048576')!)).toBe('A1:XFD1048576');
    expect(formatRange({ top: 1, left: 1, bottom: 1, right: 2 })).toBe('A1:B1');
    expect(formatRange({ top: 1, left: 1, bottom: 2, right: 1 })).toBe('A1:A2');
    expect(() =>
      formatRange({ top: 1, left: 1, bottom: MAX_ROWS + 1, right: 1 }),
    ).toThrow(/row out of range/);
  });

  it('tests whether a range contains an address', () => {
    const range = parseRange('B2:C3')!;
    expect(rangeContains(range, { row: 2, col: 2 })).toBe(true);
    expect(rangeContains(range, { row: 3, col: 3 })).toBe(true);
    expect(rangeContains(range, { row: 1, col: 2 })).toBe(false);
    expect(rangeContains(range, { row: 4, col: 2 })).toBe(false);
    expect(rangeContains(range, { row: 2, col: 1 })).toBe(false);
    expect(rangeContains(range, { row: 2, col: 4 })).toBe(false);
  });
});
