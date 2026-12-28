/**
 * The numbers ExcelJS 4.4.0 gives its value kinds, against the enum in
 * its own `lib/doc/enums.js` (measured 2026-12-07).
 */
import { describe, expect, it } from 'vitest';

import { FormulaType, ValueType } from './value-type';

describe('the value kinds', () => {
  it('are numbered as ExcelJS numbers them', () => {
    expect(Object.entries(ValueType)).toEqual([
      ['Null', 0],
      ['Merge', 1],
      ['Number', 2],
      ['String', 3],
      ['Date', 4],
      ['Hyperlink', 5],
      ['Formula', 6],
      ['SharedString', 7],
      ['RichText', 8],
      ['Boolean', 9],
      ['Error', 10],
    ]);
    expect(Object.entries(FormulaType)).toEqual([
      ['None', 0],
      ['Master', 1],
      ['Shared', 2],
    ]);
  });
});
