import type { PageBreak, PageBreakInput } from './breaks';

import { describe, expect, it } from 'vitest';

import { MAX_COLUMNS, MAX_ROWS } from '../model/address';
import { cpuMillis } from '../testing/cpu';
import {
  MAX_PAGE_BREAKS,
  breaksElement,
  breaksReachAll,
  breaksRefusal,
  checkPageBreaks,
  holdsBreaks,
  readBreaks,
  shiftBreaks,
  unreadableBreaks,
  writeBreaks,
} from './breaks';
import { NS_MAIN } from './namespace';

const bindings = new Map([['', NS_MAIN]]);
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const rows = (...brks: string[]) =>
  `<rowBreaks count="${brks.length}" manualBreakCount="${brks.length}">` +
  `${brks.join('')}</rowBreaks>`;
const whole = (id: number) => `<brk id="${id}" max="16383" man="1"/>`;

describe('page breaks following an edit of the axis they are on', () => {
  it('moves each break with the row it falls above', () => {
    // `id="4"` is the break above row 5, so an insert at row 3 or at row
    // 5 moves it and one at row 6 leaves it.
    for (const [at, id] of [
      [3, 5],
      [5, 5],
      [6, 4],
    ] as const)
      expect(
        shiftBreaks(rows(whole(4)), { axis: 'row', at, count: 1 }, bindings),
      ).toBe(rows(whole(id)));
    expect(
      shiftBreaks(rows(whole(4)), { axis: 'row', at: 3, count: -1 }, bindings),
    ).toBe(rows(whole(3)));
  });

  it('drops a break of a deleted row, counting what is left', () => {
    expect(
      shiftBreaks(
        rows(whole(4), whole(10)),
        { axis: 'row', at: 5, count: -1 },
        bindings,
      ),
    ).toBe(
      '<rowBreaks count="1" manualBreakCount="1">' + `${whole(9)}</rowBreaks>`,
    );
    // An insert pushing one past the sheet drops it the same way, and an
    // element left with no break goes.
    expect(
      shiftBreaks(
        rows(whole(1048574)),
        { axis: 'row', at: 1, count: 3 },
        bindings,
      ),
    ).toBe('');
    // One holding anything else keeps it, counted as none.
    expect(
      shiftBreaks(
        '<rowBreaks count="1" manualBreakCount="1">' +
          `${whole(4)}<x:meta xmlns:x="urn:x"/></rowBreaks>`,
        { axis: 'row', at: 5, count: -1 },
        bindings,
      ),
    ).toBe(
      '<rowBreaks count="0" manualBreakCount="0">' +
        '<x:meta xmlns:x="urn:x"/></rowBreaks>',
    );
    // So does one carrying anything beyond the two counts, while one
    // carrying nothing but them goes with its last break.
    expect(
      shiftBreaks(
        `<rowBreaks xmlns:x="urn:x" x:meta="keep">${whole(4)}</rowBreaks>`,
        { axis: 'row', at: 5, count: -1 },
        bindings,
      ),
    ).toBe('<rowBreaks xmlns:x="urn:x" x:meta="keep"></rowBreaks>');
    expect(
      shiftBreaks(
        `<rowBreaks xmlns:x="urn:x">${whole(4)}</rowBreaks>`,
        { axis: 'row', at: 5, count: -1 },
        bindings,
      ),
    ).toBe('');
  });

  it('counts only the breaks a person made, and only what was written', () => {
    expect(
      shiftBreaks(
        '<rowBreaks count="2" manualBreakCount="1">' +
          `${whole(4)}<brk id="10" max="16383"/></rowBreaks>`,
        { axis: 'row', at: 5, count: -1 },
        bindings,
      ),
    ).toBe(
      '<rowBreaks count="1" manualBreakCount="0">' +
        '<brk id="9" max="16383"/></rowBreaks>',
    );
    // An element without the counts gets none.
    expect(
      shiftBreaks(
        `<colBreaks>${'<brk id="3" max="1048575" man="1"/>'}</colBreaks>`,
        { axis: 'col', at: 2, count: 1 },
        bindings,
      ),
    ).toBe('<colBreaks><brk id="4" max="1048575" man="1"/></colBreaks>');
  });

  it('reads a break without an id as the first one, and leaves one it cannot read', () => {
    expect(
      shiftBreaks(
        '<rowBreaks><brk max="16383" man="1"/></rowBreaks>',
        { axis: 'row', at: 1, count: 1 },
        bindings,
      ),
    ).toBe('<rowBreaks><brk max="16383" man="1" id="1"/></rowBreaks>');
    // One whose id is no row number is left as it is, and counted as it is.
    const odd =
      '<rowBreaks count="1" manualBreakCount="1">' +
      '<brk id="x" max="16383" man="1"/></rowBreaks>';
    expect(shiftBreaks(odd, { axis: 'row', at: 1, count: 1 }, bindings)).toBe(
      odd,
    );
    // So is anything else written beside the breaks.
    expect(
      shiftBreaks(
        `<rowBreaks>${whole(4)}<x:other xmlns:x="urn:x"/></rowBreaks>`,
        { axis: 'row', at: 1, count: 1 },
        bindings,
      ),
    ).toBe(`<rowBreaks>${whole(5)}<x:other xmlns:x="urn:x"/></rowBreaks>`);
  });

  it('knows a break reaching only part of the other axis', () => {
    expect(breaksReachAll(rows(whole(4)), 'row', bindings)).toBe(true);
    expect(
      breaksReachAll(
        '<rowBreaks><brk id="4" max="16383"/></rowBreaks>',
        'row',
        bindings,
      ),
    ).toBe(true);
    // Space around the number is not part of it: `xsd:unsignedInt`
    // collapses its whitespace.
    expect(
      breaksReachAll(
        '<rowBreaks><brk id="4" min=" 0 " max=" 16838 " man="1"/></rowBreaks>',
        'row',
        bindings,
      ),
    ).toBe(true);
    // Reaching past the last column is reaching every column: ExcelJS
    // writes `max="16838"` where the last one is `16383` (4.4.0,
    // measured 2026-12-05), and Excel counts that break like any other.
    expect(
      breaksReachAll(
        '<rowBreaks><brk id="4" max="16838" man="1"/></rowBreaks>',
        'row',
        bindings,
      ),
    ).toBe(true);
    for (const brk of [
      '<brk id="4" min="2" max="5" man="1"/>',
      '<brk id="4" max="5" man="1"/>',
      '<brk id="4" man="1"/>',
      // A reach nobody can read is no reach at all. `Number` would take
      // all four of these for numbers past the last column, but
      // `xsd:unsignedInt` spells none of them.
      '<brk id="4" max="wide" man="1"/>',
      '<brk id="4" max="Infinity" man="1"/>',
      '<brk id="4" max="16383.5" man="1"/>',
      '<brk id="4" max="1e5" man="1"/>',
      '<brk id="4" max="4294967296" man="1"/>',
      // Nor is a start nobody can read a start at the first column.
      '<brk id="4" min="0x0" max="16383" man="1"/>',
      // Only space, tab, carriage return and newline are the whitespace
      // the schema collapses. A no-break space is a character of the
      // number, and no number is spelled with one.
      '<brk id="4" max="\u00a016838\u00a0" man="1"/>',
      '<brk id="4" max="&#xA0;16838&#xA0;" man="1"/>',
      '<brk id="4" min="\u00a00\u00a0" max="16383" man="1"/>',
    ])
      expect(
        breaksReachAll(`<rowBreaks>${brk}</rowBreaks>`, 'row', bindings),
      ).toBe(false);
    // A column break reaches across the rows instead.
    expect(
      breaksReachAll(
        '<colBreaks><brk id="3" max="1048575" man="1"/></colBreaks>',
        'col',
        bindings,
      ),
    ).toBe(true);
    expect(
      breaksReachAll(
        '<colBreaks><brk id="3" max="1048576" man="1"/></colBreaks>',
        'col',
        bindings,
      ),
    ).toBe(true);
  });

  it('says why it cannot follow an edit', () => {
    expect(breaksRefusal(rows(whole(4)), bindings)).toBeUndefined();
    // A fallback of markup compatibility holds breaks of its own, which
    // would be left where they are written.
    expect(
      breaksRefusal(
        '<rowBreaks><mc:AlternateContent xmlns:mc="urn:mc"><mc:Fallback>' +
          `${whole(4)}</mc:Fallback></mc:AlternateContent></rowBreaks>`,
        bindings,
      ),
    ).toMatch(/does not model/);
  });

  it('names the element the breaks of an axis are written in', () => {
    expect(breaksElement('row')).toBe('rowBreaks');
    expect(breaksElement('col')).toBe('colBreaks');
  });
});

describe('reading where the breaks are', () => {
  it('reads each break, and what the schema reads for one that says little', () => {
    expect(readBreaks(rows(whole(8), whole(4), whole(4)), bindings)).toEqual([
      { after: 4, from: 0, to: 16383, manual: true, pivot: false },
      { after: 8, from: 0, to: 16383, manual: true, pivot: false },
    ]);
    // The schema's own defaults (CT_Break): a break naming no row is
    // above the first, and one naming no reach reaches column 0 alone
    // and is not a manual break.
    expect(readBreaks(rows('<brk/>'), bindings)).toEqual([
      { after: 0, from: 0, to: 0, manual: false, pivot: false },
    ]);
    // One whose id or reach is no row or column at all is none of this
    // list's: it is not modelled, so it is left where it was written.
    expect(
      readBreaks(
        rows(
          '<brk id="-2"/>',
          '<brk id="x"/>',
          '<brk id="1" min="y"/>',
          '<brk id="1" max="1.5"/>',
          // `Number` reads these three; `xsd:unsignedInt` spells none.
          '<brk id="1" max="1e5"/>',
          '<brk id="1" max="4294967296"/>',
          '<brk id="1e1" max="16383"/>',
          whole(3),
          // A no-break space is not whitespace the schema collapses.
          '<brk id="1" max="\u00a016383\u00a0"/>',
          // Read, since the space around a number is not part of it.
          '<brk id=" 7 " min=" 0 " max=" 16383 " man="1"/>',
          // Tab, carriage return and newline are collapsed too.
          '<brk id="8" min="\t0\r\n" max="\n16383\t" man="1"/>',
        ),
        bindings,
      ),
    ).toEqual([
      { after: 3, from: 0, to: 16383, manual: true, pivot: false },
      { after: 7, from: 0, to: 16383, manual: true, pivot: false },
      { after: 8, from: 0, to: 16383, manual: true, pivot: false },
    ]);
    // Two breaks after one row, reaching different columns, are two.
    expect(
      readBreaks(
        rows('<brk id="3" min="1" max="4" man="1"/>', whole(3)),
        bindings,
      ),
    ).toEqual([
      { after: 3, from: 0, to: 16383, manual: true, pivot: false },
      { after: 3, from: 1, to: 4, manual: true, pivot: false },
    ]);
  });
});

describe('writing where the breaks are', () => {
  const ns = { bindings, qualify: (local: string) => local };

  it('writes an element afresh where the sheet has none', () => {
    expect(
      writeBreaks(undefined, 'row', readBreaks(rows(whole(4)), bindings), ns),
    ).toBe(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="4" max="16383" man="1"/></rowBreaks>',
    );
    expect(writeBreaks(undefined, 'row', [], ns)).toBe('');
  });

  it('leaves a break it keeps exactly as it was written', () => {
    const held =
      '<rowBreaks count="1" manualBreakCount="0">' +
      '<!-- the one the pivot made -->' +
      '<brk id="4" min="1" max="4" man="0" pt="1"/></rowBreaks>';
    const out = writeBreaks(
      held,
      'row',
      [
        { after: 4, from: 1, to: 4, manual: false, pivot: true },
        { after: 8, from: 0, to: 16383, manual: true, pivot: false },
      ],
      ns,
    );
    // The break that stays keeps `pt`, and the comment stays with it.
    expect(out).toBe(
      '<rowBreaks count="2" manualBreakCount="1">' +
        '<!-- the one the pivot made -->' +
        '<brk id="4" min="1" max="4" man="0" pt="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
  });

  it('takes away the breaks it is not told, and the element with the last', () => {
    const held = rows(whole(4), whole(8));
    expect(
      writeBreaks(held, 'row', readBreaks(rows(whole(8)), bindings), ns),
    ).toBe(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
    expect(writeBreaks(held, 'row', [], ns)).toBe('');
    // One saying something of its own is not xcelljs's to drop.
    expect(
      writeBreaks(
        '<rowBreaks x="1">' + whole(4) + '</rowBreaks>',
        'row',
        [],
        ns,
      ),
    ).toBe('<rowBreaks x="1" count="0" manualBreakCount="0"></rowBreaks>');
  });

  it('writes a break the page size made without `man`, as Excel does', () => {
    expect(
      writeBreaks(
        rows(whole(4)),
        'row',
        [
          { after: 4, from: 0, to: 16383, manual: true, pivot: false },
          { after: 8, from: 2, to: 9, manual: false, pivot: false },
          { after: 9, from: 0, to: 16383, manual: false, pivot: true },
        ],
        ns,
      ),
    ).toBe(
      '<rowBreaks count="3" manualBreakCount="1">' +
        '<brk id="4" max="16383" man="1"/>' +
        '<brk id="8" min="2" max="9"/>' +
        '<brk id="9" max="16383" pt="1"/></rowBreaks>',
    );
  });

  it('leaves an element written as a single tag one, with no break to add', () => {
    expect(writeBreaks('<rowBreaks x="1"/>', 'row', [], ns)).toBe(
      '<rowBreaks x="1" count="0" manualBreakCount="0"/>',
    );
  });

  it('opens an element written as a single tag, and keeps what it says', () => {
    expect(
      writeBreaks(
        '<rowBreaks x="1"/>',
        'row',
        [{ after: 4, from: 0, to: 16383, manual: true, pivot: false }],
        ns,
      ),
    ).toBe(
      '<rowBreaks x="1" count="1" manualBreakCount="1">' +
        '<brk id="4" max="16383" man="1"/></rowBreaks>',
    );
  });

  it('writes the breaks the way the element holding them is spelled', () => {
    const held = '<x:rowBreaks xmlns:x="' + NS_MAIN + '"/>';
    expect(
      writeBreaks(
        held,
        'row',
        [{ after: 4, from: 0, to: 16383, manual: true, pivot: false }],
        {
          bindings,
          qualify: (local: string) => `x:${local}`,
        },
      ),
    ).toContain('<x:brk id="4" max="16383" man="1"/>');
  });

  it('tells two breaks apart by `pt`, which only one of them was made by', () => {
    // The same row and reach, but one is the pivot's: they are two
    // breaks, and asking for both leaves both.
    const held =
      '<rowBreaks count="2" manualBreakCount="0">' +
      '<brk id="4" min="1" max="4" pt="0"/>' +
      '<!-- the one the pivot made --><brk id="4" min="1" max="4" pt="1"/>' +
      '</rowBreaks>';
    const both = readBreaks(held, bindings);
    expect(both).toEqual([
      { after: 4, from: 1, to: 4, manual: false, pivot: false },
      { after: 4, from: 1, to: 4, manual: false, pivot: true },
    ]);
    const want = checkPageBreaks(
      'row',
      [...both, 8],
      MAX_ROWS,
      MAX_COLUMNS,
      both,
    );
    expect(writeBreaks(held, 'row', want, ns)).toBe(
      '<rowBreaks count="3" manualBreakCount="1">' +
        '<brk id="4" min="1" max="4" pt="0"/>' +
        '<!-- the one the pivot made --><brk id="4" min="1" max="4" pt="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
  });

  it('counts the breaks it cannot read against the limit', () => {
    const many = Array.from({ length: MAX_PAGE_BREAKS - 1 }, (_, at) => at + 1);
    expect(
      checkPageBreaks('row', many, MAX_ROWS, MAX_COLUMNS, [], 1),
    ).toHaveLength(MAX_PAGE_BREAKS - 1);
    expect(() =>
      checkPageBreaks('row', many, MAX_ROWS, MAX_COLUMNS, [], 2),
    ).toThrow(/a sheet holds 1026 row page breaks, not 1027/);
    expect(unreadableBreaks(rows('<brk id="x"/>', whole(3)), bindings)).toBe(1);
  });

  it('sees a breaks element markup compatibility wraps', () => {
    const wrapped =
      '<mc:AlternateContent xmlns:mc="' +
      NS_MC +
      '"><mc:Choice Requires="x">' +
      rows(whole(4)) +
      '</mc:Choice><mc:Fallback/></mc:AlternateContent>';
    expect(holdsBreaks(wrapped, 'rowBreaks', bindings)).toBe(true);
    expect(holdsBreaks(wrapped, 'colBreaks', bindings)).toBe(false);
    // The two elements sit side by side in CT_Worksheet, so a wrapper
    // holding both is the natural way to wrap "the breaks": neither
    // axis may be read through it.
    const together =
      '<mc:AlternateContent xmlns:mc="' +
      NS_MC +
      '"><mc:Choice Requires="x">' +
      rows(whole(4)) +
      '<colBreaks count="1" manualBreakCount="1">' +
      '<brk id="2" max="1048575" man="1"/></colBreaks>' +
      '</mc:Choice><mc:Fallback><!-- nothing --></mc:Fallback>' +
      '</mc:AlternateContent>';
    expect(holdsBreaks(together, 'rowBreaks', bindings)).toBe(true);
    expect(holdsBreaks(together, 'colBreaks', bindings)).toBe(true);
    // Only markup compatibility's own wrappers hold the choices, and
    // markup that cannot be read holds nothing.
    expect(
      holdsBreaks(
        '<oleObjects>' + rows(whole(4)) + '</oleObjects>',
        'rowBreaks',
        bindings,
      ),
    ).toBe(false);
    expect(holdsBreaks('<rowBreaks', 'rowBreaks', bindings)).toBe(false);
    expect(holdsBreaks(rows(whole(4)), 'rowBreaks', bindings)).toBe(true);
  });

  it('leaves a break it cannot read where it was written, and counts it', () => {
    expect(writeBreaks(rows('<brk id="x" man="1"/>'), 'row', [], ns)).toBe(
      '<rowBreaks count="1" manualBreakCount="1"><brk id="x" man="1"/></rowBreaks>',
    );
  });
});

describe('checking the breaks to write', () => {
  const check = (breaks: readonly PageBreakInput[]) =>
    checkPageBreaks('row', breaks, MAX_ROWS, MAX_COLUMNS);

  it('says each break once, in order, with the whole sheet for a bare row', () => {
    expect(check([8, 4, 4])).toEqual([
      { after: 4, from: 0, to: 16383, manual: true, pivot: false },
      { after: 8, from: 0, to: 16383, manual: true, pivot: false },
    ]);
    expect(check([{ after: 3, from: 1, to: 4 }, { after: 3 }])).toEqual([
      { after: 3, from: 0, to: 16383, manual: true, pivot: false },
      { after: 3, from: 1, to: 4, manual: true, pivot: false },
    ]);
    // A reach that ends before it starts is written as it is said:
    // ExcelJS writes one for `addPageBreak(5, 2)` and Excel takes it.
    expect(check([{ after: 1, from: 4, to: 1 }])).toEqual([
      { after: 1, from: 4, to: 1, manual: true, pivot: false },
    ]);
  });

  it('refuses a break that falls or reaches nowhere', () => {
    expect(() => check(4 as unknown as PageBreakInput[])).toThrow(TypeError);
    expect(() => check(['4'] as unknown as PageBreakInput[])).toThrow(
      TypeError,
    );
    expect(() => check([null] as unknown as PageBreakInput[])).toThrow(
      TypeError,
    );
    // A hole in the array is a break that says nothing, not one nobody
    // looks at.
    // eslint-disable-next-line no-sparse-arrays
    expect(() => check([, 3] as unknown as PageBreakInput[])).toThrow(
      /falls after row 0 to 1048575/,
    );
    expect(() => check([MAX_ROWS])).toThrow(/falls after row 0 to 1048575/);
    expect(() => check([-1])).toThrow(/falls after row 0 to 1048575/);
    expect(() => check([{ after: 1, from: -1 }])).toThrow(
      /reaches column 0 to 16383, not `from` -1/,
    );
    expect(() => check([{ after: 1, to: MAX_COLUMNS }])).toThrow(
      /reaches column 0 to 16383, not `to` 16384/,
    );
    expect(() =>
      check([{ after: 1, manual: 1 as unknown as boolean }]),
    ).toThrow(TypeError);
  });

  it('takes a break the sheet already holds as it stands', () => {
    // ExcelJS writes `max="16838"`, which is no column of Excel's, so
    // reading such a file and adding one break would otherwise be
    // refused for a break the caller never wrote (4.4.0, 2026-12-04).
    const theirs: PageBreak = {
      after: 9,
      from: 0,
      to: 16838,
      manual: true,
      pivot: false,
    };
    expect(
      checkPageBreaks('row', [theirs, 11], MAX_ROWS, MAX_COLUMNS, [theirs]),
    ).toEqual([
      theirs,
      { after: 11, from: 0, to: 16383, manual: true, pivot: false },
    ]);
    // One the sheet does not hold is still looked over.
    expect(() =>
      checkPageBreaks('row', [theirs], MAX_ROWS, MAX_COLUMNS),
    ).toThrow(/reaches column 0 to 16383, not `to` 16838/);
  });

  it('refuses more breaks than Excel holds', () => {
    const many = Array.from({ length: MAX_PAGE_BREAKS }, (_, at) => at + 1);
    expect(check(many)).toHaveLength(MAX_PAGE_BREAKS);
    expect(() => check([...many, MAX_PAGE_BREAKS + 1])).toThrow(
      /a sheet holds 1026 row page breaks, not 1027/,
    );
    // The other axis is counted on its own, as Excel counts it.
    expect(() =>
      checkPageBreaks('column', many, MAX_COLUMNS, MAX_ROWS),
    ).not.toThrow();
  });
});

describe('a file with very many breaks', () => {
  it('is read in one go', () => {
    const count = 200_000;
    const brks = Array.from(
      { length: count },
      (_, i) => `<brk id="${i + 1}" max="16383" man="1"/>`,
    ).join('');
    const began = cpuMillis();
    expect(
      readBreaks(`<rowBreaks>${brks}</rowBreaks>`, new Map([['', NS_MAIN]])),
    ).toHaveLength(count);
    expect(cpuMillis() - began).toBeLessThan(3000);
  });
});
