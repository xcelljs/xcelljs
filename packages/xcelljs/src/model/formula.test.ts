import { describe, expect, it } from 'vitest';

import { splice } from '../xml';
import {
  checkClosed,
  keepsRefAddress,
  refAddresses,
  toDisplayFormula,
  toStoredFormula,
  tokenize,
} from './formula';

const stored = (formula: string) => toStoredFormula(formula).formula;
const kinds = (formula: string) =>
  tokenize(formula).map((t) => `${t.kind}:${t.text}`);

describe('formula tokens', () => {
  it('splits a formula and joins back to it', () => {
    const formula =
      "SUM('My ''Sheet'!A1:B2, [1]Data!$C$3) & \"a\"\"b\" <> #N/A + {1,2;3,-4} * 1.5E+10 % >= Table1[[#This Row],['[Q1]] @x";
    expect(
      tokenize(formula)
        .map((t) => t.text)
        .join(''),
    ).toBe(formula);
    expect(kinds(formula)).toEqual([
      'word:SUM',
      'open:(',
      "word:'My ''Sheet'!A1:B2",
      'separator:,',
      'space: ',
      'bracket:[1]Data!$C$3',
      'close:)',
      'space: ',
      'operator:&',
      'space: ',
      'string:"a""b"',
      'space: ',
      'operator:<>',
      'space: ',
      'error:#N/A',
      'space: ',
      'operator:+',
      'space: ',
      'open:{',
      'word:1',
      'separator:,',
      'word:2',
      'separator:;',
      'word:3',
      'separator:,',
      'operator:-',
      'word:4',
      'close:}',
      'space: ',
      'operator:*',
      'space: ',
      'word:1.5E+10',
      'space: ',
      'operator:%',
      'space: ',
      'operator:>=',
      'space: ',
      "word:Table1[[#This Row],['[Q1]]",
      'space: ',
      'at:@',
      'word:x',
    ]);
  });

  it('tells the spill operator from error literals', () => {
    expect(kinds('A1#+#REF!+B1 #')).toEqual([
      'word:A1',
      'spill:#',
      'operator:+',
      'error:#REF!',
      'operator:+',
      'word:B1',
      'space: ',
      'error:#',
    ]);
    expect(kinds('[@Col]#&#NAME?&<=')).toEqual([
      'bracket:[@Col]',
      'spill:#',
      'operator:&',
      'error:#NAME?',
      'operator:&',
      'operator:<=',
    ]);
    // An exponent sign belongs only to a number.
    expect(kinds('A1E+1')).toEqual(['word:A1E', 'operator:+', 'word:1']);
    expect(kinds('1E-')).toEqual(['word:1E', 'operator:-']);
  });

  it.each([
    ['"abc', /unclosed string/],
    ["'Sheet!A1", /unclosed quoted name/],
    ['Table1[Col', /unclosed bracket/],
  ])('refuses %s', (formula, error) => {
    expect(() => tokenize(formula)).toThrow(error);
  });
});

describe('stored formulas', () => {
  it.each([
    // Newer functions get their prefix and upper case; others stay.
    ['XLOOKUP(3,B1:B5,C1:C5)', '_xlfn.XLOOKUP(3,B1:B5,C1:C5)'],
    ['xlookup(1, A:A, B:B)', '_xlfn.XLOOKUP(1, A:A, B:B)'],
    ['_xlfn.xlookup(1,A:A,B:B)', '_xlfn.XLOOKUP(1,A:A,B:B)'],
    ['FILTER(A1:A9,B1:B9>0)', '_xlfn._xlws.FILTER(A1:A9,B1:B9>0)'],
    ['_xlfn.SORT(A1:A9)', '_xlfn._xlws.SORT(A1:A9)'],
    ['_xlws.sort(A1:A9)', '_xlfn._xlws.SORT(A1:A9)'],
    [
      'STDEV.S(A1:A9)+stdev.p(A1:A9)',
      '_xlfn.STDEV.S(A1:A9)+_xlfn.STDEV.P(A1:A9)',
    ],
    ['IFERROR(1/0,SUMIFS(A:A,B:B,1))', 'IFERROR(1/0,SUMIFS(A:A,B:B,1))'],
    ['NETWORKDAYS.INTL(A1,B1)', 'NETWORKDAYS.INTL(A1,B1)'],
    ['_xlfn.REGEXTEST(A1,"b")', '_xlfn.REGEXTEST(A1,"b")'],
    ['MyUdf(1)', 'MyUdf(1)'],
    // Text and names that look like functions are left alone.
    ['"XLOOKUP(1)"&XLOOKUP', '"XLOOKUP(1)"&XLOOKUP'],
    ["'XLOOKUP(1)'!A1", "'XLOOKUP(1)'!A1"],
    ['A1+B1', 'A1+B1'],
    // Spill and implicit intersection.
    ['SUM(A1#)', 'SUM(_xlfn.ANCHORARRAY(A1))'],
    ["SUM('Data 1'!B2#)", "SUM(_xlfn.ANCHORARRAY('Data 1'!B2))"],
    ['@A1:A10', '_xlfn.SINGLE(A1:A10)'],
    ['@Rates*2', '_xlfn.SINGLE(Rates)*2'],
    ['@INDEX(A:A,1)+1', '_xlfn.SINGLE(INDEX(A:A,1))+1'],
    ['@A1#', '_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))'],
    ['@[Col]', '_xlfn.SINGLE([Col])'],
    ['Table1[@Col]*2', 'Table1[@Col]*2'],
    // LET and LAMBDA names, by scope.
    ['LET(x,2,x*3)', '_xlfn.LET(_xlpm.x,2,_xlpm.x*3)'],
    [
      'LET(x, 2, y, x+1, x*y)',
      '_xlfn.LET(_xlpm.x, 2, _xlpm.y, _xlpm.x+1, _xlpm.x*_xlpm.y)',
    ],
    [
      'LAMBDA(a,b,a+b)(1,2)',
      '_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)(1,2)',
    ],
    [
      'LET(f,LAMBDA(x,x+1),f(2))',
      '_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(2))',
    ],
    // Outside its scope a name is just a name.
    ['LET(x,1,x)+x', '_xlfn.LET(_xlpm.x,1,_xlpm.x)+x'],
    ['LAMBDA(x,x)(x)', '_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(x)'],
    // Already stored: the same again.
    ['_xlfn.LET(_xlpm.x,2,_xlpm.x*3)', '_xlfn.LET(_xlpm.x,2,_xlpm.x*3)'],
    // A name that is not one word (an expression) is left as written.
    ['LET(A1+1,2,3)', '_xlfn.LET(A1+1,2,3)'],
    [
      'MAP(A1:A3,LAMBDA(v,v*2))',
      '_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))',
    ],
  ])('%s → %s', (input, output) => {
    expect(stored(input)).toBe(output);
    expect(stored(output)).toBe(output);
  });

  it('leaves formulas with nothing to store as they are', () => {
    for (const formula of ['SUM(A1:A9)', 'A1+B1', 'IF(A1>0,"x(",1)'])
      expect(toStoredFormula(formula)).toEqual({ formula, dynamic: false });
    // A function name inside a string only takes the slow path.
    expect(stored('"XLOOKUP(1)"')).toBe('"XLOOKUP(1)"');
  });

  it('marks formulas using a spilling function', () => {
    expect(toStoredFormula('SORT(A1:A9)').dynamic).toBe(true);
    expect(toStoredFormula('SUM(XLOOKUP(1,A:A,B:B))').dynamic).toBe(true);
    expect(toStoredFormula('SUM(A1#)').dynamic).toBe(false);
    expect(toStoredFormula('CONCAT(A1:A2)').dynamic).toBe(false);
    expect(toStoredFormula('A1+1').dynamic).toBe(false);
  });

  it.each([
    ['@(A1)', /"@" must come before/],
    ['@"a"', /"@" must come before/],
    ['@', /"@" must come before/],
    ['[Col]#', /"#" must follow/],
    ['XLOOKUP(A1', /unclosed parenthesis/],
    ['XLOOKUP(A1))', /unmatched \)/],
  ])('refuses %s', (formula, error) => {
    expect(() => toStoredFormula(formula)).toThrow(error);
  });
});

describe('formulas left open', () => {
  it.each([
    ['SUM(B2:B6', 'unclosed parenthesis'],
    ['SUM((A1+1)*2', 'unclosed parenthesis'],
    ['SUM(B2:B6))', 'unmatched )'],
    ['A1)', 'unmatched )'],
    ['{1,2', 'unclosed brace'],
    ['{1,2)', 'unmatched )'],
    ['(1}', 'unmatched }'],
    ['"abc', 'unclosed string'],
    ['"a""', 'unclosed string'],
    ["'Data!A1", 'unclosed quoted name'],
    ["'It''s!A1", 'unclosed quoted name'],
    ['Sales[Qty', 'unclosed bracket'],
    ['Sales[[Qty]', 'unclosed bracket'],
    ["Sales[Qty']", 'unclosed bracket'],
    ["Sales[Qty'", 'unclosed bracket'],
    ['Qty]', 'unmatched ]'],
  ])('refuses %s', (formula, what) => {
    const said = `formula has an ${what}: ${formula}`;
    expect(() => checkClosed(formula)).toThrow(said);
    expect(() => toStoredFormula(formula)).toThrow(said);
  });

  it.each([
    'A1+1',
    'SUM(B2:B6)',
    '"("&A1&")"',
    '"a""(b"',
    '"it\'s"',
    "'My (old) sheet'!A1",
    "'It''s [1'!A1",
    '[1]Data!$A$1+SUM({1,2;3,4})',
    'Sales[[#This Row],[Qty (kg]]*2',
    "Sales['[Qty']]",
    'Sales[5" pipe]',
  ])('lets %s through', (formula) => {
    expect(() => checkClosed(formula)).not.toThrow();
  });
});

describe('displayed formulas', () => {
  it.each([
    ['_xlfn.XLOOKUP(3,B1:B5,C1:C5)', 'XLOOKUP(3,B1:B5,C1:C5)'],
    ['_xlfn._xlws.FILTER(A1:A9,B1:B9>0)', 'FILTER(A1:A9,B1:B9>0)'],
    ['_xlfn.LET(_xlpm.x,2,_xlpm.x*3)', 'LET(x,2,x*3)'],
    ['SUM(_xlfn.ANCHORARRAY(A1))', 'SUM(A1#)'],
    ['_xlfn.SINGLE(INDEX(A:A,1))+1', '@INDEX(A:A,1)+1'],
    ['_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))', '@A1#'],
    // Unknown prefixed names stay, as Excel shows them.
    ['_xlfn.REGEXTEST(A1,"b")', '_xlfn.REGEXTEST(A1,"b")'],
    ['_xlfn.SINGLE(A1,B1)', 'SINGLE(A1,B1)'],
    ['_xlfn.STDEV.S', '_xlfn.STDEV.S'],
    ['"_xlfn.X(1)"', '"_xlfn.X(1)"'],
    ['A1+1', 'A1+1'],
  ])('%s → %s', (input, output) => {
    expect(toDisplayFormula(input)).toBe(output);
  });

  // A file may hold one: nothing checks a formula that is only read.
  it.each([
    ['_xlfn.XLOOKUP(A1', /unclosed parenthesis/],
    ['_xlfn.XLOOKUP(A1))', /unmatched \)/],
  ])('refuses to show %s', (formula, error) => {
    expect(() => toDisplayFormula(formula)).toThrow(error);
  });

  it('shows @ and # only where they read back the same', () => {
    expect(toDisplayFormula('_xlfn.SINGLE(A1:A2*2)')).toBe('SINGLE(A1:A2*2)');
    expect(toDisplayFormula('_xlfn.ANCHORARRAY(INDEX(A:A,1))')).toBe(
      'ANCHORARRAY(INDEX(A:A,1))',
    );
    expect(toDisplayFormula('_xlfn.SINGLE( A1 )')).toBe('@A1');
    expect(toDisplayFormula('_xlfn.SINGLE(INDEX(A:A,1) )')).toBe(
      '@INDEX(A:A,1)',
    );
    expect(toDisplayFormula('_xlfn.SINGLE(INDEX(A:A,1)+1)')).toBe(
      'SINGLE(INDEX(A:A,1)+1)',
    );
    expect(toDisplayFormula('_xlfn.SINGLE()')).toBe('SINGLE()');
    expect(toDisplayFormula('_xlfn.SINGLE( INDEX(A:A,1))')).toBe(
      '@INDEX(A:A,1)',
    );
  });

  it('stores what it shows as it was stored', () => {
    for (const formula of [
      '_xlfn.SINGLE(A1:A2*2)',
      '_xlfn.ANCHORARRAY(INDEX(A:A,1))',
      '_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))',
      '_xlfn.SINGLE(INDEX(A:A,1))+1',
      'SUM(_xlfn.ANCHORARRAY(A1))',
      '_xlfn.LET(_xlpm.x,1,_xlfn.LET(_xlpm.y,_xlpm.x,_xlfn.LAMBDA(_xlpm.z,_xlpm.y+_xlpm.z)(_xlpm.x)))',
      '_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A9))',
      '_xlfn.REGEXTEST(A1,"b")',
      'IFERROR(1/0,9)',
    ])
      expect(stored(toDisplayFormula(formula))).toBe(formula);
  });

  it('turns back what storing did', () => {
    for (const formula of [
      'XLOOKUP(1,A:A,B:B)',
      'LET(x,2,y,x+1,x*y)',
      'SUM(A1#)+@B1:B3',
      'MAP(A1:A3,LAMBDA(v,v*2))',
    ])
      expect(toDisplayFormula(stored(formula))).toBe(formula);
  });
});

describe('keepsRefAddress', () => {
  it.each([
    // Excel 16.118 gave back only the cached number for a cell holding
    // each of these — the formula was gone — where the untouched file
    // gave `=SUM(B2:B4)` (2026-12-22, macOS). A name fares no better
    // than an address.
    '#REF!A1',
    '#REF!A1+1',
    '#REF!$A$1',
    '#REF!Foo',
    'SUM(#REF!B2:B4)',
    'SUM(#REF!A:A)',
    'SUM(#REF!1:1)',
  ])('says yes to %s, whose formula Excel drops', (formula) => {
    expect(keepsRefAddress(formula)).toBe(true);
  });

  it.each([
    // These three came back whole in the same run.
    '#REF!',
    '#REF!+1',
    "'#REF!A'!A1",
    'IF(A1="#REF!x",1,0)',
    // Nothing is against the error here either.
    '#REF! A1',
    "'[1]#REF'!A1",
    'A1+1',
  ])('says no to %s', (formula) => {
    expect(keepsRefAddress(formula)).toBe(false);
  });

  it('says no to a formula it cannot read', () => {
    expect(keepsRefAddress('#REF!A1+"unclosed')).toBe(false);
  });
});

describe('refAddresses', () => {
  it.each([
    ['#REF!A1+1', '#REF!+1'],
    ['SUM(#REF!$A$1:$B$2,#REF!b2)', 'SUM(#REF!,#REF!)'],
    ['SUM(#REF!A:B)', 'SUM(#REF!)'],
    ['SUM(#REF!$1:1)', 'SUM(#REF!)'],
    ['#REF!Foo.Bar*2', '#REF!*2'],
    ['IF(A1="#REF!B1",#REF!C1,"")', 'IF(A1="#REF!B1",#REF!,"")'],
    ['#REF!A1 #REF!', '#REF! #REF!'],
  ])('writes %s as %s', (from, to) => {
    const cuts = refAddresses(from)!.map((one) => ({ ...one, text: '' }));
    expect(splice(from, cuts)).toBe(to);
    expect(keepsRefAddress(to)).toBe(false);
  });

  it.each([
    '#REF!A1#',
    '#REF!Foo(1)',
    '#REF!$A$1:#REF!$B$2',
    '#REF!A1:INDEX(B1:B9,2)',
    '#REF!A1#REF!',
    '#REF!1',
    '#REF!Foo[Bar]',
    'Sheet1!#REF!A1',
    '[1]#REF!A1',
    '#REF!A1+#REF!B1#',
  ])('leaves %s to somebody who knows what it meant', (formula) => {
    expect(refAddresses(formula)).toBeUndefined();
  });
});
