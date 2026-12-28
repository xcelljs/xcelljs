import { describe, expect, it } from 'vitest';

import { parseRange } from '../model/address';
import { cpuMillis } from '../testing/cpu';
import { WriteError } from '../util/errors';
import { Merges } from './merges';
import { Spelling } from './namespace';
import { Scope } from './scope';

const r = (text: string) => parseRange(text)!;

describe('Merges', () => {
  it('keeps ranges read from a file as written, including unparseable ones', () => {
    const merges = new Merges(['A1:B2', 'bad', 'D1:D3']);
    expect(merges.refs).toEqual(['A1:B2', 'bad', 'D1:D3']);
    expect(merges.size).toBe(3);
    expect(merges.isModified).toBe(false);
    expect(merges.at(2, 2)).toEqual(r('A1:B2'));
    expect(merges.at(3, 1)).toBeUndefined();
    expect(merges.body(Scope.of(new Spelling('x', false, 'r')))).toBe(
      '<x:mergeCell ref="A1:B2"/><x:mergeCell ref="bad"/><x:mergeCell ref="D1:D3"/>',
    );
  });

  it('adds and removes ranges, refusing overlaps and single cells', () => {
    const merges = new Merges(['A1:B2']);
    merges.add(r('C1:D2'));
    expect(merges.isModified).toBe(true);
    expect(merges.refs).toEqual(['A1:B2', 'C1:D2']);
    expect(() => merges.add(r('B2:C3'))).toThrow(
      new WriteError('cannot merge B2:C3: it overlaps the merged range A1:B2'),
    );
    expect(() => merges.add(r('E5'))).toThrow(/needs more than one cell/);
    expect(merges.remove(r('A1:B2'))).toBe(true);
    expect(merges.remove(r('A1:B2'))).toBe(false);
    expect(merges.remove(r('C1:D3'))).toBe(false); // only an exact match unmerges
    expect(merges.remove(r('X900:Y900'))).toBe(false); // same grid, empty bucket
    merges.add(r('A2:B3')); // overlapped A1:B2, which is gone
    expect(merges.refs).toEqual(['C1:D2', 'A2:B3']);
  });

  it('indexes the last column apart from the next row', () => {
    // XFD's bucket (16384 / 8) must not alias the first bucket of a later row.
    const merges = new Merges();
    merges.add(r('XFD1:XFD2'));
    expect(merges.at(1, 16384)).toEqual(r('XFD1:XFD2'));
    expect(merges.at(2, 16384)).toEqual(r('XFD1:XFD2'));
    expect(merges.at(17, 1)).toBeUndefined();
    expect(() => merges.add(r('XFD2:XFD3'))).toThrow(/overlaps/);
    merges.add(r('A17:B18')); // where the aliased key would have pointed
    expect(merges.at(17, 1)).toEqual(r('A17:B18'));
    expect(() => merges.add(r('XFC1:XFD1'))).toThrow(/overlaps/);
    merges.add(r('XFC3:XFD20'));
    expect(merges.at(20, 16384)).toEqual(r('XFC3:XFD20'));
  });

  it('finds overlaps with tall ranges and from tall queries', () => {
    const merges = new Merges();
    merges.add(r('A1:A100000')); // spans many row buckets: kept in the wide list
    merges.add(r('C500:D600'));
    expect(() => merges.add(r('A50000:B50001'))).toThrow(/A1:A100000/);
    expect(() => merges.add(r('D1:E100000'))).toThrow(/C500:D600/); // tall query
    merges.add(r('F1:F200000'));
    expect(merges.at(150000, 6)).toEqual(r('F1:F200000'));
    expect(merges.at(150000, 5)).toBeUndefined();
    expect(merges.remove(r('A1:A100000'))).toBe(true);
    merges.add(r('A50000:B50001'));
    expect(merges.remove(r('C500:D600'))).toBe(true);
    expect(merges.refs).toEqual(['F1:F200000', 'A50000:B50001']);
  });

  it('keeps the markup of entries read from a file', () => {
    const merges = new Merges([
      {
        ref: 'A1:B2',
        xml: '<mergeCell ref="A1:B2" z:k="v"/>',
        isMergeCell: true,
      },
      { ref: undefined, xml: '<z:note/>', isMergeCell: false },
    ]);
    merges.add(r('C1:D1'));
    expect(merges.size).toBe(2); // <mergeCell>s only
    expect(merges.refs).toEqual(['A1:B2', 'C1:D1']);
    expect(merges.body(Scope.of(new Spelling('', false, 'r')))).toBe(
      '<mergeCell ref="A1:B2" z:k="v"/><z:note/><mergeCell ref="C1:D1"/>',
    );
  });

  it('changes a merge\u2019s range in place, keeping its markup and place', () => {
    const merges = new Merges([
      {
        ref: 'A1:B1',
        xml: '<mergeCell ref="A1:B1" z:k="v"/>',
        isMergeCell: true,
      },
      { ref: undefined, xml: '<!-- keep me -->', isMergeCell: false },
      { ref: 'E1:F1', xml: '<mergeCell ref="E1:F1"/>', isMergeCell: true },
    ]);
    expect(merges.resize(r('A1:B1'), r('A1:C1'))).toBe(true);
    // The entry stays where it stood, with everything it carried: only
    // the `ref` is rewritten. Taking it out and adding it again would
    // put it last and leave the rest behind (P2).
    expect(merges.body(Scope.of(new Spelling('', false, 'r')))).toBe(
      '<mergeCell ref="A1:C1" z:k="v"/><!-- keep me --><mergeCell ref="E1:F1"/>',
    );
    expect([merges.refs, merges.size, merges.at(1, 3)]).toEqual([
      ['A1:C1', 'E1:F1'],
      2,
      r('A1:C1'),
    ]);
    // A range nothing is merged over is no merge to move.
    expect(merges.resize(r('H1:H2'), r('H1:H3'))).toBe(false);
    // The merge overlaps itself, so only another one counts; the refusals
    // leave it exactly as it was.
    expect(() => merges.resize(r('A1:C1'), r('A1:E1'))).toThrow(
      /overlaps the merged range E1:F1/,
    );
    expect(() => merges.resize(r('A1:C1'), r('A1:A1'))).toThrow(
      /a merge needs more than one cell/,
    );
    expect([merges.refs, merges.at(1, 2)]).toEqual([
      ['A1:C1', 'E1:F1'],
      r('A1:C1'),
    ]);
    // Shrinking is the same move, and a merge made here has no markup
    // of its own to keep.
    merges.add(r('A5:C5'));
    expect(merges.resize(r('A5:C5'), r('A5:B5'))).toBe(true);
    expect(merges.body(Scope.of(new Spelling('', false, 'r')))).toBe(
      '<mergeCell ref="A1:C1" z:k="v"/><!-- keep me --><mergeCell ref="E1:F1"/><mergeCell ref="A5:B5"/>',
    );
  });

  it('stays fast when merges crowd the same rows (exceljs#2689)', () => {
    const merges = new Merges();
    const start = cpuMillis();
    for (let row = 1; row <= 250; row++)
      for (let col = 1; col < 320; col += 2)
        merges.add({ top: row, left: col, bottom: row, right: col + 1 });
    expect(merges.size).toBe(40_000);
    // CPU milliseconds (`cpuMillis`). Comparing each merge against the
    // ones already added is 40,000 × 20,000 comparisons.
    expect(cpuMillis() - start).toBeLessThan(2000);
    expect(merges.at(125, 100)).toEqual(r('CU125:CV125'));
  });

  it('refuses to unmerge the last merge when that would drop other elements', () => {
    const source = (ref: string | undefined, isMergeCell = true) => ({
      ref,
      xml: ref ? `<mergeCell ref="${ref}"/>` : '<z:extra/>',
      isMergeCell,
    });
    const merges = new Merges([source('A1:B1'), source(undefined, false)]);
    expect(() => merges.remove(r('A1:B1'))).toThrow(
      /last merge, and <mergeCells> also holds elements/,
    );
    expect(merges.refs).toEqual(['A1:B1']);
    merges.add(r('A2:B2'));
    expect(merges.remove(r('A1:B1'))).toBe(true); // another merge keeps the container
    const plain = new Merges(['A1:B1']);
    expect(plain.remove(r('A1:B1'))).toBe(true); // nothing else to lose
  });

  it('stays fast with wide merges', () => {
    const merges = new Merges();
    const start = cpuMillis();
    for (let row = 1; row <= 40_000; row++)
      merges.add({ top: row, left: 1, bottom: row, right: 600 });
    // CPU milliseconds (`cpuMillis`). A merge 600 columns wide must not
    // cost 600 cells' worth of work to add.
    expect(cpuMillis() - start).toBeLessThan(2000);
    expect(merges.at(20_000, 300)).toEqual({
      top: 20_000,
      left: 1,
      bottom: 20_000,
      right: 600,
    });
    expect(() => merges.add(r('B100:B101'))).toThrow(/A100:WB100/);
  });

  it('drops empty buckets, so merging and unmerging does not grow the index', () => {
    const merges = new Merges();
    for (let i = 0; i < 1000; i++) {
      const range = {
        top: i * 50 + 1,
        left: (i % 300) * 20 + 1,
        bottom: i * 50 + 2,
        right: (i % 300) * 20 + 3,
      };
      merges.add(range);
      merges.remove(range);
    }
    merges.add(r('A1:C3000')); // a large range, in a grid of its own
    merges.remove(r('A1:C3000'));
    expect(merges.size).toBe(0);
    expect(
      (merges as unknown as { index: { isEmpty: boolean } }).index.isEmpty,
    ).toBe(true);
  });

  it('stays fast mixing many small merges with large ones, and unmerging them all', () => {
    const merges = new Merges();
    const start = cpuMillis();
    for (let row = 1; row <= 20_000; row++)
      for (const col of [1, 3])
        merges.add({ top: row, left: col, bottom: row, right: col + 1 });
    for (let i = 0; i < 500; i++) {
      const top = 30_001 + i * 1000;
      merges.add({ top, left: 1, bottom: top + 999, right: 1000 });
    }
    // A large range holding small merges deep inside reports one of them.
    expect(() =>
      merges.add({ top: 100, left: 1, bottom: 5000, right: 2000 }),
    ).toThrow(/overlaps the merged range A\d+:B\d+|C\d+:D\d+/);
    for (let row = 20_000; row >= 1; row--)
      for (const col of [3, 1])
        merges.remove({ top: row, left: col, bottom: row, right: col + 1 });
    // CPU milliseconds (`cpuMillis`). Each removal walking the merges
    // still there is what this catches.
    expect(cpuMillis() - start).toBeLessThan(3000);
    expect(merges.size).toBe(500);
  });

  it('finds a merge strictly inside a large range', () => {
    // Row 2000, column 600: deep inside blocks of 8×8 and 64×64 buckets of
    // the range below, so the search stops at the first non-empty block.
    const inner = { top: 2000, left: 600, bottom: 2000, right: 601 };
    const merges = new Merges();
    merges.add(inner);
    expect(() =>
      merges.add({ top: 1, left: 1, bottom: 9000, right: 1400 }),
    ).toThrow(/overlaps the merged range WB2000:WC2000/);
    const small = new Merges(['M500:N500']);
    expect(() => small.add(r('A1:Z1000'))).toThrow(/M500:N500/);
    expect(small.at(500, 14)).toEqual(r('M500:N500'));
  });

  it('adds many merges without comparing every pair', () => {
    const merges = new Merges();
    const start = cpuMillis();
    for (let row = 1; row <= 40_000; row++)
      merges.add({ top: row, left: 1, bottom: row, right: 3 });
    expect(merges.size).toBe(40_000);
    // CPU milliseconds (`cpuMillis`): the name of this test, measured.
    expect(cpuMillis() - start).toBeLessThan(2000);
  });

  it('moves with rows: grows, shrinks, goes, keeps what it does not model', () => {
    const merges = new Merges([
      {
        ref: 'A1:B2',
        xml: '<mergeCell ref="A1:B2" x="1"/>',
        isMergeCell: true,
      },
      { ref: 'A5:B6', xml: '<mergeCell ref="A5:B6"/>', isMergeCell: true },
      { ref: 'A8:A9', xml: '<mergeCell ref="A8:A9"/>', isMergeCell: true },
      { ref: undefined, xml: '<mergeCell/>', isMergeCell: true },
      { ref: undefined, xml: '<z:other xmlns:z="urn:z"/>', isMergeCell: false },
    ]);
    merges.shift({ axis: 'row', at: 2, count: 1 });
    expect(merges.refs).toEqual(['A1:B3', 'A6:B7', 'A9:A10']);
    expect(merges.at(1, 1)).toEqual({ top: 1, left: 1, bottom: 3, right: 2 });
    merges.shift({ axis: 'row', at: 6, count: -1 });
    expect(merges.at(6, 1)).toEqual({ top: 6, left: 1, bottom: 6, right: 2 });
    // A9:A10 lost a row and is a single cell: it goes.
    merges.shift({ axis: 'row', at: 9, count: -1 });
    expect(merges.at(8, 1)).toBeUndefined();
    expect(merges.isModified).toBe(true);
    expect(merges.body(Scope.of(Spelling.DEFAULT))).toContain(
      '<mergeCell ref="A1:B3" x="1"/>',
    );
    const unchanged = new Merges(['A1:B2']);
    unchanged.shift({ axis: 'row', at: 5, count: 1 });
    expect(unchanged.isModified).toBe(false);
  });

  it('refuses to drop the last merge when others would be lost', () => {
    const merges = new Merges([
      { ref: 'A1:B1', xml: '<mergeCell ref="A1:B1"/>', isMergeCell: true },
      { ref: undefined, xml: '<z:other xmlns:z="urn:z"/>', isMergeCell: false },
    ]);
    expect(() => merges.shift({ axis: 'row', at: 1, count: -1 })).toThrow(
      /last merge would go/,
    );
    expect(merges.at(1, 1)).toEqual({ top: 1, left: 1, bottom: 1, right: 2 });
  });
});
