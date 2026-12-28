import { describe, expect, it } from 'vitest';

import { formatRange, parseRange } from './address';
import {
  type AxisEdit,
  type BlockMove,
  hasRelativeReference,
  moveBlockFormula,
  refusalOf,
  shiftFormula,
  shiftIndex,
  shiftRange,
  shiftRule,
  shiftSpan,
  topLeft,
  translateFormula,
  wrapFormula,
} from './shift';

const order = ['Data', 'Other', 'Last'];
const insert: AxisEdit = { axis: 'row', at: 3, count: 2 };
const remove: AxisEdit = { axis: 'row', at: 4, count: -2 };
const other = { sheet: 'Data', own: false, order };
const own = { sheet: 'Data', own: true, order };

/**
 * Formulas on another sheet, and what Excel made of them when rows 3:4 were
 * inserted and when rows 4:5 were deleted on Data (Excel 16.114, 2026-11-11).
 * Excel shows a quoted sheet name it does not need, a lower-case one and a
 * whole-column `A1:A1048576` its own way; xcelljs keeps the spelling.
 */
const EXCEL: [string, string, string][] = [
  ['Data!A1', 'Data!A1', 'Data!A1'],
  ['Data!A3', 'Data!A5', 'Data!A3'],
  ['Data!A4', 'Data!A6', 'Data!#REF!'],
  ['Data!A5', 'Data!A7', 'Data!#REF!'],
  ['Data!$A$5', 'Data!$A$7', 'Data!#REF!'],
  ["'Data'!A$5", "'Data'!A$7", "'Data'!#REF!"],
  ['Data!A2:A4', 'Data!A2:A6', 'Data!A2:A3'],
  ['Data!A3:A6', 'Data!A5:A8', 'Data!A3:A4'],
  ['Data!A4:A5', 'Data!A6:A7', 'Data!#REF!'],
  ['Data!A5:A9', 'Data!A7:A11', 'Data!A4:A7'],
  ['Data!A2:A3', 'Data!A2:A5', 'Data!A2:A3'],
  ['Data!A6:A9', 'Data!A8:A11', 'Data!A4:A7'],
  ['SUM(Data!5:7)', 'SUM(Data!7:9)', 'SUM(Data!4:5)'],
  ['SUM(Data!$3:$4)', 'SUM(Data!$5:$6)', 'SUM(Data!$3:$3)'],
  ['SUM(Data!3:5)', 'SUM(Data!5:7)', 'SUM(Data!3:3)'],
  ['SUM(Data!A:A)', 'SUM(Data!A:A)', 'SUM(Data!A:A)'],
  ['SUM(Data!A1:A1048576)', 'SUM(Data!A1:A1048576)', 'SUM(Data!A1:A1048576)'],
  [
    'SUM(Data!A1048575:A1048576)',
    'SUM(Data!#REF!)',
    'SUM(Data!A1048573:A1048576)',
  ],
  [
    'Data!A2:INDEX(Data!A:A,6)',
    'Data!A2:INDEX(Data!A:A,6)',
    'Data!A2:INDEX(Data!A:A,6)',
  ],
  [
    'SUM(data!A4,DATA!A5)',
    'SUM(data!A6,DATA!A7)',
    'SUM(data!#REF!,DATA!#REF!)',
  ],
  ['A5', 'A5', 'A5'],
  ['LOG10(10)', 'LOG10(10)', 'LOG10(10)'],
  ['Data!A1048576', 'Data!#REF!', 'Data!A1048574'],
  ['Data!A4:A4', 'Data!A6:A6', 'Data!#REF!'],
  ['Data!A5:A1048576', 'Data!A7:A1048576', 'Data!A4:A1048576'],
  ['Data!A3:A1048576', 'Data!A5:A1048576', 'Data!A3:A1048576'],
  ['Data!A4:A1048576', 'Data!A6:A1048576', 'Data!A4:A1048576'],
  ['Data!A6:A1048576', 'Data!A8:A1048576', 'Data!A4:A1048576'],
  ['SUM(Data!1048575:1048576)', 'SUM(Data!#REF!)', 'SUM(Data!1048573:1048576)'],
  [
    'SUM(Data!1048574:1048575)',
    'SUM(Data!1048576:1048576)',
    'SUM(Data!1048572:1048573)',
  ],
  [
    'Data!A1048574:A1048575',
    'Data!A1048576:A1048576',
    'Data!A1048572:A1048573',
  ],
  ['Data!A1048575', 'Data!#REF!', 'Data!A1048573'],
  ['Data!A1048574', 'Data!A1048576', 'Data!A1048572'],
  ['SUM(Data!3:1048576)', 'SUM(Data!5:1048576)', 'SUM(Data!3:1048576)'],
  ['Data!A4:B5', 'Data!A6:B7', 'Data!#REF!'],
  ['Data!B5:A4', 'Data!A6:B7', 'Data!#REF!'],
  [
    "SUM('Data'!A5,Data!A5:A6)",
    "SUM('Data'!A7,Data!A7:A8)",
    "SUM('Data'!#REF!,Data!A4:A4)",
  ],
  ['Data!$A5:A$6', 'Data!$A7:A$8', 'Data!$A4:A$4'],
];

describe('moving references as Excel does', () => {
  it.each(EXCEL)(
    '%s → %s after insert, %s after delete',
    (formula, inserted, deleted) => {
      expect(shiftFormula(formula, insert, other)).toBe(inserted);
      expect(shiftFormula(formula, remove, other)).toBe(deleted);
    },
  );

  it('moves unqualified references only in formulas on the edited sheet', () => {
    expect(shiftFormula('A5+SUM(A2:A4)', insert, own)).toBe('A7+SUM(A2:A6)');
    expect(shiftFormula('A5+Other!A5', insert, own)).toBe('A7+Other!A5');
    expect(shiftFormula('A5', insert, other)).toBe('A5');
    // Its own sheet's name counts too.
    expect(shiftFormula('Data!A5', insert, own)).toBe('Data!A7');
  });

  it('leaves what is no reference alone', () => {
    for (const formula of [
      'LOG10(A1)',
      '"A5"&A5x',
      'Data!Total',
      'TRUE+XFE5+A0+A1048577',
      'SUM(Table1[Col])',
      '[1]Data!A5',
      "'[1]Data'!A5",
      'Data!$A',
      '$$5',
      '5',
      'A1:B',
      'A1:B2:C3',
      'A1:INDEX(A:A,2):B5',
      "'Data'+1",
      'SUM(XFE1:XFE2)',
    ])
      expect(shiftFormula(formula, insert, own)).toBe(formula);
  });

  it('handles a cell before a function call', () => {
    expect(shiftFormula('A5:INDEX(A:A,6)', insert, own)).toBe(
      'A7:INDEX(A:A,6)',
    );
    expect(shiftFormula('A4:INDEX(A:A,6)', remove, own)).toBe(
      '#REF!:INDEX(A:A,6)',
    );
  });

  it('moves columns the same way', () => {
    const cols: AxisEdit = { axis: 'col', at: 2, count: 1 };
    expect(shiftFormula('B5+$C$1+SUM(A:C)+SUM(3:5)+a1+b2', cols, own)).toBe(
      'C5+$D$1+SUM(A:D)+SUM(3:5)+a1+C2',
    );
    expect(
      shiftFormula('SUM(B:C)+B1', { axis: 'col', at: 2, count: -1 }, own),
    ).toBe('SUM(B:B)+#REF!');
    expect(shiftFormula('XFD1', cols, own)).toBe('#REF!');
  });

  it('refuses references spanning the edited sheet', () => {
    expect(() => shiftFormula('SUM(Data:Other!A1)', insert, other)).toThrow(
      /across sheets/,
    );
    expect(() =>
      shiftFormula("SUM('Other:Last'!A1)+SUM(Other:Data!A1)", insert, other),
    ).toThrow(/across sheets/);
    expect(() =>
      shiftFormula('SUM(Nowhere:Last!A1)+Data!A1', insert, other),
    ).toThrow(/across sheets/);
    expect(shiftFormula('SUM(Other:Last!A1)+Data!A5', insert, other)).toBe(
      'SUM(Other:Last!A1)+Data!A7',
    );
    expect(
      shiftFormula("SUM('It''s'!A5)", insert, { ...other, sheet: "It's" }),
    ).toBe("SUM('It''s'!A7)");
  });

  it('skips formulas that cannot mention the sheet', () => {
    const formula = 'SUM(A1:A9)';
    expect(shiftFormula(formula, insert, other)).toBe(formula);
  });
});

describe('corners', () => {
  it('finds the top-left of more ranges than a call takes arguments', () => {
    const ranges = Array.from({ length: 200_000 }, (_, i) => ({
      top: i + 3,
      left: 200_005 - i,
      bottom: i + 3,
      right: 200_005 - i,
    }));
    expect(topLeft(ranges)).toEqual({ row: 3, col: 6 });
  });
});

describe('positions and spans', () => {
  it('shifts, drops and clips', () => {
    expect(shiftIndex(2, insert)).toBe(2);
    expect(shiftIndex(3, insert)).toBe(5);
    expect(shiftIndex(1_048_575, insert)).toBeUndefined();
    expect(shiftIndex(4, remove)).toBeUndefined();
    expect(shiftIndex(6, remove)).toBe(4);
    expect(shiftSpan(1, 2, insert)).toEqual([1, 2]);
    expect(shiftSpan(2, 3, insert)).toEqual([2, 5]);
    expect(shiftSpan(4, 5, remove)).toBeUndefined();
    expect(shiftSpan(1, 3, remove)).toEqual([1, 3]);
    const range = { top: 2, left: 2, bottom: 4, right: 4 };
    expect(shiftRange(range, insert)).toEqual({
      top: 2,
      left: 2,
      bottom: 6,
      right: 4,
    });
    expect(shiftRange(range, { axis: 'col', at: 3, count: 1 })).toEqual({
      top: 2,
      left: 2,
      bottom: 4,
      right: 5,
    });
    expect(
      shiftRange(range, { axis: 'col', at: 1, count: -5 }),
    ).toBeUndefined();
    expect(
      shiftRange(range, { axis: 'row', at: 2, count: -3 }),
    ).toBeUndefined();
  });
});

describe('formulas read from another cell', () => {
  it('moves relative references only', () => {
    expect(translateFormula('A1+$B$2+B$3+$C4+SUM(D5:E6)', 2, 1)).toBe(
      'B3+$B$2+C$3+$C6+SUM(E7:F8)',
    );
    expect(translateFormula('SUM(1:2)+SUM(A:B)+Other!A1', 1, 1)).toBe(
      'SUM(2:3)+SUM(B:C)+Other!B2',
    );
    expect(translateFormula('A1', 0, 0)).toBe('A1');
    expect(translateFormula('LOG10(1)+"A1"', 5, 5)).toBe('LOG10(1)+"A1"');
  });

  it('turns a reference moved off the sheet into #REF!', () => {
    expect(translateFormula('A1+B2:C3', -1, 0)).toBe('#REF!+B1:C2');
    expect(translateFormula('XFD1', 0, 1)).toBe('#REF!');
    expect(translateFormula('A1048576', 1, 0)).toBe('#REF!');
    expect(translateFormula('A2:INDEX(A:A,1)', -2, 0)).toBe(
      '#REF!:INDEX(A:A,1)',
    );
  });
});

describe('rules over ranges', () => {
  const rule = (
    sqref: string,
    formulas: string[],
    edit: AxisEdit,
    scope = own,
  ) => {
    const moved = shiftRule(
      { ranges: sqref.split(' ').map((t) => parseRange(t)!), formulas },
      edit,
      scope,
    );
    return moved?.map(
      (a) =>
        `${a.ranges.map(formatRange).join(' ')} | ${a.formulas.join(' ; ')}`,
    );
  };

  /**
   * Rules and what Excel made of them (Excel 16.114, 2026-11-11), read
   * cell by cell after inserting rows 3:4 and deleting rows 4:5.
   */
  const EXCEL_RULES: [
    string,
    string[],
    boolean,
    string[] | undefined,
    string[] | undefined,
  ][] = [
    ['C2:C3', ['A2'], true, ['C2:C5 | A2'], undefined],
    ['C4:C10', ['A4>0'], true, ['C6:C12 | A6>0'], ['C4:C8 | A4>0']],
    [
      'D4:D5 E8:E9',
      ['AND(D4>0,$A$5>0,A4>1)'],
      true,
      ['D6:D7 E10:E11 | AND(D6>0,$A$7>0,A6>1)'],
      ['E6:E7 | AND(E6>0,#REF!>0,B6>1)'],
    ],
    ['F5:F6', ['$A$1:$A$6'], true, ['F7:F8 | $A$1:$A$8'], ['F4 | $A$1:$A$4']],
    ['F2', ['A1<9'], true, undefined, undefined],
    ['G4:G5', ['G4<>1'], true, ['G6:G7 | G6<>1'], []],
    ['H2:H10', ['A2>3'], true, ['H2:H12 | A2>3'], ['H2:H8 | A2>3']],
    [
      'J4:J5 K8:K9',
      ['A4>$A$6'],
      true,
      ['J6:J7 K10:K11 | A6>$A$8'],
      ['K6:K7 | B6>$A$4'],
    ],
    [
      'L2:L10',
      ['$A$5', 'A7'],
      true,
      ['L2:L4 | $A$7 ; A9', 'L5:L12 | $A$7 ; A10'],
      ['L2:L3 | #REF! ; A5', 'L4:L8 | #REF! ; A9'],
    ],
    [
      'A1',
      ['Data!$A$4:$A$8'],
      false,
      ['A1 | Data!$A$6:$A$10'],
      ['A1 | Data!$A$4:$A$6'],
    ],
    [
      'A2:A3',
      ['Data!A5>0'],
      false,
      ['A2:A3 | Data!A7>0'],
      ['A2 | Data!#REF!>0', 'A3 | Data!A4>0'],
    ],
    [
      'B1:B3',
      ['Data!$A5>0'],
      false,
      ['B1:B3 | Data!$A7>0'],
      ['B1 | Data!#REF!>0', 'B2:B3 | Data!$A4>0'],
    ],
  ];

  it.each(EXCEL_RULES)('%s %j', (sqref, formulas, isOwn, inserted, deleted) => {
    const scope = isOwn ? own : other;
    expect(
      rule(sqref, formulas, { axis: 'row', at: 3, count: 2 }, scope),
    ).toEqual(inserted);
    expect(rule(sqref, formulas, remove, scope)).toEqual(deleted);
  });

  it('wraps relative references around the sheet', () => {
    expect(wrapFormula('A1+$B$2', -1, -1)).toBe('XFD1048576+$B$2');
    expect(wrapFormula('SUM(A:A)+SUM(1:2)', -1, -1)).toBe(
      'SUM(XFD:XFD)+SUM(1048576:1)',
    );
    expect(wrapFormula('XFD1048576', 1, 1)).toBe('A1');
    // A1 reads the last row: pushed off by the insert, it is #REF!.
    expect(rule('A1:A10', ['A1048576<>A1'], insert)).toEqual([
      'A1 | #REF!<>A1',
      'A2:A4 A6:A12 | A1<>A2',
      'A5 | A2<>A5',
    ]);
  });

  it('moves columns, and ranges without formulas', () => {
    const cols: AxisEdit = { axis: 'col', at: 2, count: -1 };
    // Column A read B (deleted); C and D read D and E, now C and D.
    expect(rule('A1:D2', ['$A1>B1'], cols)).toEqual([
      'A1:A2 | $A1>#REF!',
      'B1:C2 | $A1>C1',
    ]);
    expect(rule('C1:D2', ['C1>0'], cols)).toEqual(['B1:C2 | B1>0']);
    expect(rule('A1:A3 C5', [], remove)).toEqual(['A1:A3 | ']);
    // Rows inserted push the last cells off; a range inside them is
    // clipped at the sheet's end, as a reference is.
    expect(rule('B1048576', [], insert)).toEqual([]);
    // Its first cells read B1 and B2, which stay; the next ones read B3
    // on, which move.
    expect(rule('B1048570:B1048576', ['B1'], insert)).toEqual([
      'B1048572:B1048573 | B1',
      'B1048574:B1048576 | B5',
    ]);
  });

  it('gives each cell its own range where a range end lands in deleted rows', () => {
    // C3 read A3:A6 and reads A3:A4; C4 read A4:A7 and reads A4:A5.
    expect(
      rule('C1:C6', ['SUM(A1:A4)>10'], { axis: 'row', at: 5, count: -2 }),
    ).toEqual([
      'C1 | SUM(A1:A4)>10',
      'C2 | SUM(A2:A4)>10',
      'C3:C4 | SUM(A3:A4)>10',
    ]);
    // A running total's end is the cell's own row: deleted with it.
    expect(rule('C1:C9', ['SUM($A$1:A1)'], remove)).toEqual([
      'C1:C7 | SUM($A$1:A1)',
    ]);
    // Too many pieces are refused: 12,000 kept cells each read their own.
    expect(() =>
      rule('C1:C40000', ['SUM(A1:A20000)'], {
        axis: 'row',
        at: 20001,
        count: -12000,
      }),
    ).toThrow(/would split into more than 10000 pieces/);
    // On another sheet the cells stay; what they read splits the same way.
    expect(rule('B1:B6', ['SUM(Data!A1:A4)'], remove, other)).toEqual([
      'B1 | SUM(Data!A1:A3)',
      // A2:A5, A3:A6 and A4:A7 read A2:A3, A3:A4 and A4:A5.
      'B2:B4 | SUM(Data!A2:A3)',
      'B5 | SUM(Data!A4:A6)',
      'B6 | SUM(Data!A4:A7)',
    ]);
    // A cell split by several references, or several ranges, counts once.
    const many = rule(
      'C1:C6000 C1:C6000',
      ['SUM(Data!A1:A6001)+SUM(Data!B1:B6001)>0'],
      { axis: 'row', at: 1, count: -6000 },
      other,
    )!;
    expect(many).toHaveLength(6000);
    // C1 read A1:A6001, now A1:A1; C6000 read A6000:A12000, now A1:A6000.
    expect([many[0], many[5999]]).toEqual([
      'C1 C1 | SUM(Data!A1:A1)+SUM(Data!B1:B1)>0',
      'C6000 C6000 | SUM(Data!A1:A6000)+SUM(Data!B1:B6000)>0',
    ]);
    // Only cells of the rule that stay count.
    expect(
      rule('C1 C30000', ['SUM($A$1:A1)>10'], {
        axis: 'row',
        at: 1,
        count: -15000,
      }),
    ).toEqual(['C15000 | SUM($A$1:A15000)>10']);
  });

  it('gives each cell its own range where an insert clips a range end', () => {
    // C1 read A1:A1048574 and C2 A2:A1048575: both now end at the last row.
    expect(
      rule('C1:C3', ['SUM(A1:A1048574)>0'], {
        axis: 'row',
        at: 10,
        count: 5,
      }),
    ).toEqual([
      'C1 | SUM(A1:A1048576)>0',
      'C2 | SUM(A2:A1048576)>0',
      'C3 | SUM(A3:A1048576)>0',
    ]);
  });

  it('leaves rules that cannot read the sheet', () => {
    expect(rule('A1:A9', ['Other!A5', 'A5'], insert, other)).toBeUndefined();
    expect(rule('A1:A9', [], insert, other)).toBeUndefined();
    expect(
      shiftRule({ ranges: [], formulas: ['A1'] }, insert, own),
    ).toBeUndefined();
    expect(() => rule('A1', ['SUM(Data:Other!A1)'], insert)).toThrow(
      /across sheets/,
    );
    expect(refusalOf(() => rule('A1', ['SUM(Data:Other!A1)'], insert))).toMatch(
      /across sheets/,
    );
    expect(refusalOf(() => rule('A1', ['A1'], insert))).toBeUndefined();
    expect(() =>
      refusalOf(() => {
        throw new TypeError('bug');
      }),
    ).toThrow(TypeError);
  });
});

describe('moveBlockFormula', () => {
  // A totals row at 6 going to 8, with rows 7 and 8 coming up one, in
  // columns B..D — Excel's own Resize (measured 2026-11-23).
  const move: BlockMove = {
    left: 2,
    right: 4,
    rows: new Map([
      [6, 8],
      [7, 6],
      [8, 7],
    ]),
  };
  const moved = (formula: string, scope = other) =>
    moveBlockFormula(formula, move, scope);

  it('takes a reference to the new place of the cell it reads', () => {
    expect(moved('Data!B6')).toBe('Data!B8');
    expect(moved('Data!$B$6+Data!C8')).toBe('Data!$B$8+Data!C7');
    expect(moved('SUM(Data!B2:B6)')).toBe(
      'SUM(Data!B2:B6)'.replace('B6', 'B8'),
    );
    expect(moved('SUM(Data!B6:D6)')).toBe('SUM(Data!B8:D8)');
    expect(moved('SUM(Data!B7:B9)')).toBe('SUM(Data!B6:B9)');
    expect(moved('B6', own)).toBe('B8');
  });

  it('leaves what the move does not take elsewhere', () => {
    // Outside the band of columns, outside the rows, and a reference
    // whose shape has no row or no column to move.
    expect(moved('Data!A6+Data!E6')).toBe('Data!A6+Data!E6');
    expect(moved('SUM(Data!A6:E6)')).toBe('SUM(Data!A6:E6)');
    expect(moved('SUM(Data!B:B)+SUM(Data!6:6)')).toBe(
      'SUM(Data!B:B)+SUM(Data!6:6)',
    );
    expect(moved('SUM(Data!B1:B9)')).toBe('SUM(Data!B1:B9)');
    expect(moved('Data!B5+Other!B6+LOG10(2)')).toBe(
      'Data!B5+Other!B6+LOG10(2)',
    );
    expect(moved('B6')).toBe('B6');
    expect(moved('SUM(Sales[b])')).toBe('SUM(Sales[b])');
  });

  it('refuses what it cannot move', () => {
    // Both ends move, and the range would read the other way round.
    expect(() => moved('SUM(Data!B6:B8)')).toThrow(/inside out/);
    expect(() => moved('SUM(Data:Other!B6)')).toThrow(/across sheets/);
  });
});

describe('a formula that points at a cell by a reference that moves', () => {
  it('finds one wherever it is, and sees past what is not a reference', () => {
    expect(hasRelativeReference('B1')).toBe(true);
    expect(hasRelativeReference('$B1')).toBe(true);
    expect(hasRelativeReference('B$1')).toBe(true);
    expect(hasRelativeReference('$B$1')).toBe(false);
    // Past the numbers and operators between the words, and past a
    // word that names a function rather than a cell.
    expect(hasRelativeReference('$B$1+1')).toBe(false);
    expect(hasRelativeReference('SUM($B$1,$C$1)')).toBe(false);
    expect(hasRelativeReference('SUM($B$1,C1)')).toBe(true);
    // A word that is no reference at all says nothing of the kind.
    expect(hasRelativeReference('TRUE()')).toBe(false);
    expect(hasRelativeReference('Total')).toBe(false);
  });
});
