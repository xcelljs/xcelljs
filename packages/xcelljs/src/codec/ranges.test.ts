import { describe, expect, it } from 'vitest';

import { parseRange } from '../model/address';
import {
  anchorFree,
  cornerOf,
  joinRanges,
  placedBy,
  rangesOf,
  readableSqref,
  sameAnchor,
  sqrefOf,
  subtract,
  subtractAll,
  withSqref,
  withoutUid,
} from './ranges';

const r = (text: string) => parseRange(text)!;

describe('joinRanges', () => {
  it('joins what lies one below the other, then side by side', () => {
    const join = (...texts: string[]) => joinRanges(texts.map(r));
    expect(join()).toEqual([]);
    expect(join('A3', 'A1', 'A2')).toEqual([r('A1:A3')]);
    expect(join('B1', 'A2', 'A1', 'B2')).toEqual([r('A1:B2')]);
    expect(join('A1:C1', 'A2:C5')).toEqual([r('A1:C5')]);
    // A gap, or an edge that does not line up, keeps them apart.
    expect(join('A1', 'A3', 'C1')).toEqual([r('A1'), r('C1'), r('A3')]);
    expect(join('A1:B1', 'A2')).toEqual([r('A1:B1'), r('A2')]);
  });
});

describe('subtract', () => {
  it('cuts a hole into up to four pieces', () => {
    expect(subtract(r('A1:B2'), r('D4'))).toEqual([r('A1:B2')]);
    expect(subtract(r('A1:E5'), r('B2:C3'))).toEqual([
      r('A1:E1'),
      r('A2:A3'),
      r('D2:E3'),
      r('A4:E5'),
    ]);
    // The top-left cell stays in the first piece.
    expect(subtract(r('A1:E5'), r('B1:C1'))[0]).toEqual(r('A1'));
    expect(subtract(r('B2:C3'), r('A1:E5'))).toEqual([]);
  });
});

describe('sqref helpers', () => {
  it('parses, formats and rewrites sqref', () => {
    expect(rangesOf(undefined)).toEqual([]);
    expect(rangesOf(' A1:B2  bad C3 ')).toEqual([r('A1:B2'), r('C3')]);
    expect(sqrefOf([r('A1:B2'), r('C3')])).toBe('A1:B2 C3');
    expect(withSqref('<x a=">" sqref="A1"><f/></x>', [r('B2')])).toBe(
      '<x a=">" sqref="B2"><f/></x>',
    );
  });

  it('judges anchors', () => {
    expect(anchorFree(['1', undefined, '$A$1'])).toBe(true);
    expect(anchorFree(['A1'])).toBe(false);
    for (const absolute of [
      'Data!$A$1',
      '한글_1.x!$A$1:$B$2',
      "'a b'!$A$1",
      '[1]Data!$A$1',
    ])
      expect(anchorFree([absolute]), absolute).toBe(true);
    // The sheet name ends at the operator, and what is before it counts.
    for (const relative of [
      'G2>Data!$B$2',
      'A1:Data!$B$2',
      'A1&Data!$B$2',
      '-A1+Data!$B$2',
    ])
      expect(anchorFree([relative]), relative).toBe(false);
    expect(sameAnchor([r('A1:B9')], [r('A1:B4'), r('A6:B9')])).toBe(true);
    expect(sameAnchor([r('A1:B9')], [r('A2:B9')])).toBe(false);
    // Only the corner of all the ranges counts, not which range comes first.
    expect(sameAnchor([r('A1:A2'), r('C3:C9')], [r('C3:C9'), r('A1')])).toBe(
      true,
    );
    expect(cornerOf([r('B4:B5'), r('D1:D3')])).toEqual({ row: 1, col: 2 });
  });
});

describe('subtracting ranges', () => {
  it('cuts each range by every hole that meets it', () => {
    expect(
      subtractAll([r('A1:C1'), r('E5')], [r('A1'), r('Z9'), r('B1')]),
    ).toEqual([r('C1'), r('E5')]);
    expect(subtractAll([r('A1:C1')], [r('A1:C1'), r('B1')])).toEqual([]);
  });
});

describe('rewriting read rules', () => {
  it('drops revision ids and tells readable sqrefs', () => {
    expect(
      withoutUid('<x a="1" xr:uid="{1}" b:uid=\'2\' c:uid="3"/>', [
        'xr:uid',
        'b:uid',
      ]),
    ).toBe('<x a="1" c:uid="3"/>');
    expect(withoutUid('<x uid="1">', [])).toBe('<x uid="1">');
    expect(readableSqref('A1  B2:C3')).toBe(true);
    expect(readableSqref(undefined)).toBe(true);
    expect(readableSqref('A1 B:B')).toBe(false);
  });
});

describe('where an edit leaves ranges', () => {
  it('moves them, grows them over an insert, and drops what goes', () => {
    const ranges = [r('B2'), r('B6:B7')];
    // Without an edit they are where they are written.
    expect(placedBy(ranges, undefined)).toBe(ranges);
    // An insert above moves what is below it and leaves the rest.
    expect(placedBy(ranges, { axis: 'row', at: 4, count: 2 })).toEqual([
      r('B2'),
      r('B8:B9'),
    ]);
    // One inside takes the new cells into the range.
    expect(placedBy([r('B6:B7')], { axis: 'row', at: 7, count: 2 })).toEqual([
      r('B6:B9'),
    ]);
    // A delete taking every cell of a range leaves it out.
    expect(placedBy(ranges, { axis: 'row', at: 6, count: -2 })).toEqual([
      r('B2'),
    ]);
  });
});
