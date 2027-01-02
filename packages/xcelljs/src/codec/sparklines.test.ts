import type { AxisEdit, ShiftScope } from '../model/shift';

import { describe, expect, it } from 'vitest';

import { parseRange } from '../model/address';
import {
  copySparklines,
  dropSparklineSheet,
  shiftSparklines,
  sparklineEdits,
  sparklineFormulas,
  sparklinesMeet,
  sparklinesRefusal,
  sparklinesRest,
} from './sparklines';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const XR2 = 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2';
const NONE = new Map<string, string>();

const line = (cell: string, f?: string) =>
  `<x14:sparkline>${f === undefined ? '' : `<xm:f>${f}</xm:f>`}<xm:sqref>${cell}</xm:sqref></x14:sparkline>`;
const group = (lines: string, dates = '', attributes = '') =>
  `<x14:sparklineGroup${attributes}><x14:colorSeries rgb="FF376092"/>${dates}<x14:sparklines>${lines}</x14:sparklines></x14:sparklineGroup>`;
const ext = (groups: string, beside = '') =>
  `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${groups}</x14:sparklineGroups></ext>${beside}</extLst>`;

const rows = (at: number, count: number): AxisEdit => ({
  axis: 'row',
  at,
  count,
});
const data: ShiftScope = { sheet: 'Data', own: false, order: ['Data', 'S'] };
const own: ShiftScope = { ...data, sheet: 'S', own: true };

/** What Excel was measured with: a group of two, one over dates. */
const BOOK = ext(
  group(line('A1', 'Data!A1:E1') + line('A2', 'Data!A2:E2')) +
    group(line('A3', 'Data!A3:E3'), '<xm:f>Data!A6:E6</xm:f>', ' dateAxis="1"'),
);

describe('sparklines', () => {
  it('moves what they read with the cells it reads', () => {
    expect(shiftSparklines(BOOK, rows(2, 1), data, NONE)).toBe(
      ext(
        group(line('A1', 'Data!A1:E1') + line('A2', 'Data!A3:E3')) +
          group(
            line('A3', 'Data!A4:E4'),
            '<xm:f>Data!A7:E7</xm:f>',
            ' dateAxis="1"',
          ),
      ),
    );
    expect(
      shiftSparklines(
        BOOK,
        { axis: 'col', at: 3, count: -1 },
        data,
        NONE,
      ).match(/Data![A-Z0-9:]+/g),
    ).toEqual(['Data!A1:D1', 'Data!A2:D2', 'Data!A6:D6', 'Data!A3:D3']);
    // Nothing of it moves: the text stays as it was written.
    expect(shiftSparklines(BOOK, rows(9, 1), data, NONE)).toBe(BOOK);
  });

  it('keeps one left reading nothing, without what it read', () => {
    expect(shiftSparklines(BOOK, rows(2, -5), data, NONE)).toBe(
      ext(
        group(line('A1', 'Data!A1:E1') + line('A2')) +
          group(line('A3'), '', ' dateAxis="1"'),
      ),
    );
    // One that reads nothing already has nothing to move.
    const gone = ext(group(line('A2'), '<xm:f>#REF!</xm:f>'));
    expect(shiftSparklines(gone, rows(1, 1), data, NONE)).toBe(gone);
    expect(shiftSparklines(gone, rows(1, 1), own, NONE)).toBe(
      ext(group(line('A3'), '<xm:f>#REF!</xm:f>')),
    );
  });

  it('moves the cells they are drawn in, and takes them with those', () => {
    expect(shiftSparklines(BOOK, rows(2, 1), own, NONE)).toBe(
      ext(
        group(line('A1', 'Data!A1:E1') + line('A3', 'Data!A2:E2')) +
          group(
            line('A4', 'Data!A3:E3'),
            '<xm:f>Data!A6:E6</xm:f>',
            ' dateAxis="1"',
          ),
      ),
    );
    // The second sparkline goes, and the group of the third with it.
    expect(shiftSparklines(BOOK, rows(2, -2), own, NONE)).toBe(
      ext(group(line('A1', 'Data!A1:E1'))),
    );
    expect(shiftSparklines(BOOK, rows(1, -3), own, NONE)).toBe('');
    // A group that held none to begin with is not taken for an emptied one.
    const empty = ext(group(''));
    expect(shiftSparklines(empty, rows(1, -3), own, NONE)).toBe(empty);
    // What else the list holds stays.
    const beside = '<ext uri="x"><y:z xmlns:y="urn:y"/></ext>';
    expect(
      shiftSparklines(
        ext(group(line('A1', 'S!B1:C1')), beside),
        rows(1, -1),
        own,
        NONE,
      ),
    ).toBe(`<extLst>${beside}</extLst>`);
  });

  it('refuses what it cannot follow', () => {
    expect(sparklinesRefusal(BOOK, rows(2, 1), data, NONE)).toBeUndefined();
    expect(
      sparklinesRefusal(
        ext(group(line('A1048576', 'Data!A1:E1'))),
        rows(1, 1),
        own,
        NONE,
      ),
    ).toBe("it would push a sparkline past the sheet's end");
    expect(
      sparklinesRefusal(
        ext(group(line('A1', 'Data:S!A1:E1'))),
        rows(1, 1),
        data,
        NONE,
      ),
    ).toBeDefined();
  });

  it('leaves out of what is left only the groups it can move', () => {
    expect(sparklinesRest(BOOK, NONE)).toBe('');
    expect(sparklineFormulas(BOOK, NONE)).toEqual([
      'Data!A1:E1',
      'Data!A2:E2',
      'Data!A6:E6',
      'Data!A3:E3',
    ]);
    const good = line('A1', 'A1:B1');
    for (const unread of [
      // Elements of a kind it does not know, or where none belongs.
      group(good, '<x14:other/>'),
      group(good, '<xm:f>A1</xm:f><xm:f>A2</xm:f>'),
      group('<x14:other/>'),
      group('<x14:sparkline/>'),
      group('<x14:sparkline><xm:f>A1</xm:f></x14:sparkline>'),
      group(
        '<x14:sparkline><xm:f>A1</xm:f><xm:f>A1</xm:f><xm:sqref>A1</xm:sqref></x14:sparkline>',
      ),
      group('<x14:sparkline><x14:f/><xm:sqref>A1</xm:sqref></x14:sparkline>'),
      group(line('A1', 'A1<xm:g/>')),
      // More than one reference, and cells that are not one cell.
      group(line('A1', 'A1:B1,D1:E1')),
      group(line('A1', 'OFFSET(A1,0,0)')),
      group(line('A1:B1', 'A1')),
      group(line('A1:A2', 'A1')),
      group(line('A1 B1', 'A1')),
      group(`${good}<!-- kept -->`),
      '<x14:other/>',
    ]) {
      const markup = ext(unread);
      expect(sparklinesRest(markup, NONE)).toBe(markup);
      expect(sparklineFormulas(markup, NONE)).toEqual([]);
    }
    for (const read of ['total', "'My ''Data'!A1:B1", 'Data!$A$1', '#REF!'])
      expect(sparklinesRest(ext(group(line('A1', read))), NONE)).toBe('');
    // Another list of the same sheet is not looked into.
    const other = `<extLst><ext uri="x"><y:z xmlns:y="urn:y"/></ext></extLst>`;
    expect(sparklinesRest(other, NONE)).toBe(other);
  });

  it('tells whether moving a block of cells would concern them', () => {
    const meets = (name: string, block: string, isOwn: boolean, text = BOOK) =>
      sparklinesMeet(text, NONE, name, parseRange(block)!, isOwn);
    expect(meets('data', 'Z1', false)).toBe(true);
    expect(meets('Other', 'A1', false)).toBe(false);
    expect(meets('S', 'A2:B2', true)).toBe(true);
    expect(meets('S', 'B1:B9', true)).toBe(false);
    expect(meets('S', 'Z1', true, ext(group(line('A1', 'B1:C1'))))).toBe(true);
  });

  it('names a sheet anew, and drops one that is gone', () => {
    expect(
      sparklineEdits(BOOK, NONE, (f) => f.replace('Data!A2', 'New!A2')),
    ).toMatchObject([{ text: '<xm:f>New!A2:E2</xm:f>' }]);
    expect(dropSparklineSheet(BOOK, NONE, 'data')).toBe(
      ext(
        group(line('A1') + line('A2')) + group(line('A3'), '', ' dateAxis="1"'),
      ),
    );
    expect(dropSparklineSheet(BOOK, NONE, 'Other')).toBe(BOOK);
  });

  it('copies them in groups of their own', () => {
    const markup = ext(
      group(
        line('A1', 'Data!A1:E1') + line('A2', 'Data!$A$2:$E$2') + line('A3'),
        '<xm:f>Data!A6:E6</xm:f>',
        ` xmlns:xr2="${XR2}" xmlns:y="urn:y" xr2:uid="{1}" y:uid="2" type="column"`,
      ) + group(line('B9', 'Data!A1:E1')),
    );
    const copy = (source: string, dRow: number, dCol = 0) =>
      copySparklines(markup, parseRange(source)!, dRow, dCol, NONE);
    expect(copy('A2:XFD3', 10)).toBe(
      markup.replace(
        '</x14:sparklineGroup>',
        '</x14:sparklineGroup>' +
          group(
            line('A12', 'Data!$A$2:$E$2') + line('A13'),
            '<xm:f>Data!A16:E16</xm:f>',
            ` xmlns:xr2="${XR2}" xmlns:y="urn:y" y:uid="2" type="column"`,
          ),
      ),
    );
    expect(copy('B1:B10', 0, 2)).toContain(line('D9', 'Data!C1:G1'));
    expect(copy('C1:C9', 1)).toBe(markup);
    expect(() => copy('A9:XFD9', -2)).toThrow(
      'the copy of a sparkline would read cells off the sheet (Data!A1:E1)',
    );
  });
});
