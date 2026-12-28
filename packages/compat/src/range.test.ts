import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { Range } from './range';

describe('Range', () => {
  it('says a block of cells every way ExcelJS says one', () => {
    // What ExcelJS 4.4.0 answered for the same block (measured
    // 2026-12-01, the absolute forms 2026-12-06).
    const held = Range.of({ top: 2, left: 2, bottom: 5, right: 4 });
    expect([
      held.model,
      held.top,
      held.left,
      held.bottom,
      held.right,
      held.tl,
      held.br,
      held.range,
      held.shortRange,
      held.count,
      String(held),
      held.$t$l,
      held.$b$r,
      held.$range,
      held.$shortRange,
      held.sheetName,
    ]).toEqual([
      { top: 2, left: 2, bottom: 5, right: 4 },
      2,
      2,
      5,
      4,
      'B2',
      'D5',
      'B2:D5',
      'B2:D5',
      12,
      'B2:D5',
      '$B$2',
      '$D$5',
      '$B$2:$D$5',
      '$B$2:$D$5',
      undefined,
    ]);
    // One cell is written as one cell, not as a range of itself.
    const one = Range.of({ top: 3, left: 3, bottom: 3, right: 3 });
    expect([one.shortRange, one.$shortRange, one.range, one.count]).toEqual([
      'C3',
      '$C$3',
      'C3:C3',
      1,
    ]);
    // Nothing at all: the model is zeros, and the edges read as 1.
    const empty = Range.of(undefined);
    expect([empty.model, String(empty), empty.count]).toEqual([
      { top: 0, left: 0, bottom: 0, right: 0 },
      'A1:A1',
      1,
    ]);
  });

  it('is made from every argument list ExcelJS takes', () => {
    const made = (...args: unknown[]): unknown[] => {
      const range = new Range(...args);
      return [range.model, range.range];
    };
    // Each of these is what ExcelJS 4.4.0 gave for the same arguments
    // (measured 2026-12-06).
    expect([
      made(),
      made('B2:D5'),
      made('C3'),
      made('$B$2:$D$5'),
      made("'My Sheet'!B2:D5"),
      made('Sheet1!B2'),
      made(2, 2, 5, 4),
      made(5, 4, 2, 2),
      made(2, 2, 5, 4, 'S'),
      made('D5', 'B2'),
      made([2, 2, 5, 4]),
      made({ top: 2, left: 2, bottom: 5, right: 4, sheetName: 'M' }),
      made(new Range('B2:D5')),
    ]).toEqual([
      [{ top: 0, left: 0, bottom: 0, right: 0 }, 'A1:A1'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
      [{ top: 3, left: 3, bottom: 3, right: 3, sheetName: undefined }, 'C3:C3'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
      [
        { top: 2, left: 2, bottom: 5, right: 4, sheetName: 'My Sheet' },
        "'My Sheet'!B2:D5",
      ],
      [
        { top: 2, left: 2, bottom: 2, right: 2, sheetName: 'Sheet1' },
        'Sheet1!B2:B2',
      ],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: 'S' }, 'S!B2:D5'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: 'M' }, 'M!B2:D5'],
      [{ top: 2, left: 2, bottom: 5, right: 4, sheetName: undefined }, 'B2:D5'],
    ]);
    // Two corners and a sheet: the name is read and then written over
    // with nothing — ExcelJS sets it and calls itself again without it
    // (4.4.0 measured, 2026-12-06), and compat answers the same.
    expect(new Range('B2', 'D5', 'My Sheet').sheetName).toBeUndefined();
  });

  it('says so where ExcelJS would carry on with half a model', () => {
    // ExcelJS reads these with `decodeEx`, keeps whatever came back —
    // `{}` for `nope`, nulls for lowercase — and answers `A1:A1` or
    // worse out of it afterwards (4.4.0 measured, 2026-12-06). The
    // address a sheet cannot hold is named instead.
    for (const bad of ['nope', 'B:D', '', 'A0', 'B2:D5:F7'])
      expect(() => new Range(bad)).toThrow(`invalid range: ${bad}`);
    // Lowercase is read, where ExcelJS gives `{top: 2, left: null}`.
    expect(new Range('b2:d5').range).toBe('B2:D5');
    for (const bad of [42, null, undefined, {}, { top: 0 }])
      expect(() => new Range(bad)).toThrow(/a range is made from/);
    // A model of four zeros is the empty range here; ExcelJS reads it
    // as a string and breaks on it (4.4.0 measured, 2026-12-06).
    expect(new Range({ top: 0, left: 0, bottom: 0, right: 0 }).range).toBe(
      'A1:A1',
    );
    expect(() => new Range(1, 2, 3, 4, 5, 6)).toThrow(/at most 5 arguments/);
    expect(() => new Range(2, 2, 5, 'D')).toThrow(/invalid column number/);
    // A sheet reference where a cell belongs is read as far as the
    // first `!`, as ExcelJS reads it, and what is left is no address:
    // ExcelJS makes `S1!A1:S2` of it (4.4.0 measured, 2026-12-06).
    expect(() => new Range('S1!A1:S2!B2')).toThrow(
      'invalid range: S1!A1:S2!B2',
    );
    // An edge off the sheet, or between two rows, is named. ExcelJS
    // takes both and writes `A1:A1048577` and `NaN:B3` out of them.
    expect(() => new Range(1, 1, 1_048_577, 1)).toThrow(
      'invalid row number: 1048577',
    );
    expect(() => new Range(1, 1, 1, 16_385)).toThrow(
      'invalid column number: 16385',
    );
    expect(() => new Range(1, 1.5, 1, 2)).toThrow('invalid column number: 1.5');
    expect(() => new Range({ top: 1, left: 1, bottom: -1, right: 1 })).toThrow(
      'invalid row number: -1',
    );
    const far = new Range('A1:B2');
    expect(() => {
      far.bottom = 1_048_577;
    }).toThrow('invalid row number: 1048577');
    expect(far.range).toBe('A1:B2');
    expect(() => new Range('B2', 'D5', 7)).toThrow(/invalid sheet name/);
    expect(() => new Range(7, 'D5')).toThrow(/invalid address/);
  });

  it('writes the sheet name the way ExcelJS writes it', () => {
    // Letters and digits go bare, everything else is quoted — and the
    // quote inside a name is left as it is, which a formula could not
    // read (4.4.0 measured, 2026-12-06). An empty name is no name.
    const written = (name: string): string => new Range(2, 2, 5, 4, name).range;
    expect(['S1', 'My Sheet', "it's", '1S', '', 'S_1'].map(written)).toEqual([
      'S1!B2:D5',
      "'My Sheet'!B2:D5",
      "'it's'!B2:D5",
      '1S!B2:D5',
      'B2:D5',
      "'S_1'!B2:D5",
    ]);
    // Read back from an address, `''` is the one quote it stands for —
    // ExcelJS keeps both characters in the name.
    expect(new Range("'it''s'!B2").sheetName).toBe("it's");
    const named = new Range('B2:D5');
    named.sheetName = 'S';
    expect([named.range, named.$shortRange]).toEqual([
      'S!B2:D5',
      'S!$B$2:$D$5',
    ]);
  });

  it('grows to take in edges, a row and an address', () => {
    const empty = new Range();
    empty.expand(5, 5, 7, 7);
    expect(empty.model).toEqual({ top: 5, left: 5, bottom: 7, right: 7 });
    // Inside it: nothing moves. Each edge is weighed against its own,
    // so a `left` further right and a `right` further left are both
    // ignored (4.4.0 measured, 2026-12-06).
    empty.expand(6, 6, 6, 6);
    expect(empty.model).toEqual({ top: 5, left: 5, bottom: 7, right: 7 });
    empty.expand(2, 9, 9, 2);
    expect(empty.model).toEqual({ top: 2, left: 5, bottom: 9, right: 7 });
    const held = new Range('C3:D4');
    held.expandToAddress('A9');
    expect(held.model).toMatchObject({ top: 3, left: 1, bottom: 9, right: 4 });
    // The sheet in an address is read and dropped: only the cell counts.
    const other = new Range('C3:D4');
    other.expandToAddress("'Other'!Z1");
    expect(other.model).toMatchObject({
      top: 1,
      left: 3,
      bottom: 4,
      right: 26,
    });
    expect(() => other.expandToAddress('nope')).toThrow(
      'invalid address: nope',
    );
    // A range where a cell belongs is no cell: ExcelJS leaves the range
    // as it is here, and leaves an empty one with edges of `undefined`
    // (4.4.0 measured, 2026-12-06).
    expect(() => other.expandToAddress('B2:C3')).toThrow(
      'invalid address: B2:C3',
    );
    // A real row of a sheet, which is what ExcelJS is handed: the cells
    // it holds are what `row.dimensions` says, so this grows with that
    // (and inherits what the docs say about `row.dimensions`).
    const sheet = new Workbook().addWorksheet('S');
    for (const at of ['A4', 'B4', 'C4']) sheet.getCell(at).value = at;
    const real = new Range('C3:D4');
    real.expandRow(sheet.getRow(4));
    expect(real.model).toMatchObject({ top: 3, left: 1, bottom: 4, right: 4 });
    const row = new Range('C3:D4');
    row.expandRow({ number: 4, dimensions: { min: 1, max: 3 } });
    expect(row.model).toMatchObject({ top: 3, left: 1, bottom: 4, right: 4 });
    // An edge no sheet has is named, and nothing is written before all
    // four are weighed: the range turned down is the range it was.
    const whole = new Range();
    expect(() => whole.expand(2, 1.5, 3, 2)).toThrow(
      'invalid column number: 1.5',
    );
    expect(whole.model).toEqual({ top: 0, left: 0, bottom: 0, right: 0 });
    // A row holding nothing has no dimensions, and neither has no row.
    row.expandRow({ number: 9, dimensions: null });
    row.expandRow(undefined);
    expect(row.model).toMatchObject({ top: 3, left: 1, bottom: 4, right: 4 });
  });

  it('says which ranges meet and which cells are inside', () => {
    const held = new Range('B2:D5');
    expect([
      held.intersects(new Range('D5:F9')),
      held.intersects(new Range('E1:F2')),
      held.intersects(new Range('B9:D9')),
      // Anything with four edges will do, as it does in ExcelJS.
      held.intersects({ top: 1, left: 1, bottom: 9, right: 9 }),
    ]).toEqual([true, false, false, true]);
    // The empty range is read as it is handed over: as a `Range` its
    // edges read as 1 and it meets `A1`, as a bare model they are 0 and
    // it meets nothing. ExcelJS answers the same to both (4.4.0
    // measured, 2026-12-06).
    expect([
      new Range('A1:B2').intersects(new Range()),
      new Range('A1:B2').intersects(new Range().model),
    ]).toEqual([true, false]);
    // Sheets named differently never meet; a range with no name is on
    // any sheet at all.
    const sheeted = new Range("'S'!B2:D5");
    expect([
      sheeted.intersects(new Range("'T'!C3")),
      sheeted.intersects(new Range('C3')),
      new Range('C3').intersects(sheeted),
    ]).toEqual([false, true, true]);
    expect([
      held.contains('C3'),
      held.contains('Z9'),
      held.contains("'T'!C3"),
      sheeted.contains("'T'!C3"),
      sheeted.contains('C3'),
      held.containsEx({ row: 3, col: 3 }),
      held.containsEx({}),
      held.containsEx({ row: 3, col: 3, sheetName: 'T' }),
      sheeted.containsEx({ row: 3, col: 3, sheetName: 'T' }),
    ]).toEqual([true, false, true, false, true, true, false, true, false]);
    // ExcelJS reads an address it cannot make sense of as `{}` and
    // answers `false`; compat names it (4.4.0 measured, 2026-12-06).
    expect(() => held.contains('nope')).toThrow('invalid address: nope');
    // A range given where a cell belongs is `false` in ExcelJS too.
    expect(() => held.contains('B2:C3')).toThrow('invalid address: B2:C3');
    // Two sheet references in one address is no cell either — compat
    // used to read the last `!` and call it `B2` of a sheet named
    // `S1!A1:S2`, and answer `true`.
    expect(() => held.contains('S1!A1:S2!B2')).toThrow(
      'invalid address: S1!A1:S2!B2',
    );
  });

  it('walks its cells column by column, as ExcelJS walks them', () => {
    const seen: string[] = [];
    new Range('B2:C3').forEachAddress((address, row, col) =>
      seen.push(`${address}/${row}/${col}`),
    );
    expect(seen).toEqual(['B2/2/2', 'B3/3/2', 'C2/2/3', 'C3/3/3']);
    // The empty range reads as A1:A1, so it walks that one cell.
    const none: string[] = [];
    new Range().forEachAddress((address) => none.push(address));
    expect(none).toEqual(['A1']);
  });

  it('is read again from its own arguments, and moved by its edges', () => {
    const held = new Range('C3');
    held.decode(['B2', 'D5']);
    expect(held.range).toBe('B2:D5');
    held.decode([]);
    expect(held.model).toEqual({ top: 0, left: 0, bottom: 0, right: 0 });
    held.setTLBR(5, 4, 2, 2, 'S');
    expect([held.model, held.range]).toEqual([
      { top: 2, left: 2, bottom: 5, right: 4, sheetName: 'S' },
      'S!B2:D5',
    ]);
    // Set with four numbers and no name, the name it had goes.
    held.setTLBR(1, 1, 2, 2);
    expect(held.sheetName).toBeUndefined();
    held.setTLBR('B2', 'A1');
    expect(held.range).toBe('A1:B2');
    // Called straight rather than through the constructor, the
    // arguments are still looked at: one corner written and the other a
    // number is neither shape, and a number left out is no edge.
    const loose = held as unknown as {
      setTLBR: (...args: unknown[]) => void;
    };
    expect(() => loose.setTLBR(2, 'D5')).toThrow('invalid address: 2');
    expect(() => loose.setTLBR(2, 2, 5)).toThrow(/invalid column number/);
    expect(() => loose.setTLBR(2, 2, 5, 4, 7)).toThrow(/invalid sheet name/);
    // The edges are writable, as they are in ExcelJS, and a zero edge
    // reads as 1 without the model saying so.
    held.top = 0;
    held.left = 3;
    expect([held.top, held.left, held.model.top]).toEqual([1, 3, 0]);
  });
});
