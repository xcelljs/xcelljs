import { describe, expect, it } from 'vitest';

import { fromCoreValidation, toCoreValidation } from './validation';

describe('a rule on the way to the core', () => {
  it('spells out the flags ExcelJS leaves out', () => {
    // ExcelJS writes nothing for a flag it was not given, and the file's
    // default is off; the core's own default is on, so each is named.
    expect(toCoreValidation({ type: 'list', formulae: ['$A$1:$A$9'] })).toEqual(
      {
        type: 'list',
        formula1: '$A$1:$A$9',
        allowBlank: false,
        showInputMessage: false,
        showErrorMessage: false,
      },
    );
  });

  it('takes a list apart only when the whole formula is quoted', () => {
    expect(
      toCoreValidation({ type: 'list', formulae: ['"a,b"'] }),
    ).toMatchObject({ values: ['a', 'b'] });
    // Doubled quotes are one quote, as in a formula.
    expect(
      toCoreValidation({ type: 'list', formulae: ['"a ""b"",c"'] }),
    ).toMatchObject({ values: ['a "b"', 'c'] });
    for (const formula of ['"a,b"&"c"', '$A$1:$A$9', '"a', 'a"'])
      expect(
        toCoreValidation({ type: 'list', formulae: [formula] }),
      ).toMatchObject({ formula1: formula });
    // Only a list has items; the same text elsewhere is a formula.
    expect(
      toCoreValidation({ type: 'custom', formulae: ['"a,b"'] }),
    ).toMatchObject({ formula1: '"a,b"' });
  });

  it('counts a missing type as validating nothing', () => {
    expect(toCoreValidation({}).type).toBe('any');
  });

  it('refuses what is no rule and no bound', () => {
    expect(() => toCoreValidation(null as never)).toThrow(/must be an object/);
    expect(() => toCoreValidation('list' as never)).toThrow(
      /must be an object/,
    );
    expect(() =>
      toCoreValidation({ type: 'whole', formulae: [true as never] }),
    ).toThrow(/must be a number, a formula or a date/);
  });
});

describe('a rule on the way back', () => {
  const base = {
    allowBlank: false,
    showInputMessage: false,
    showErrorMessage: false,
    errorStyle: 'stop',
  } as const;

  it('gives only the flags that are on', () => {
    expect(fromCoreValidation({ type: 'custom', ...base }, 1900)).toEqual({
      type: 'custom',
    });
    expect(
      fromCoreValidation(
        {
          type: 'list',
          values: ['a', 'b'],
          allowBlank: true,
          dropdown: false,
          showInputMessage: true,
          showErrorMessage: true,
          errorStyle: 'warning',
          promptTitle: 'p',
          prompt: 'pp',
          errorTitle: 'e',
          error: 'ee',
        },
        1900,
      ),
    ).toEqual({
      type: 'list',
      formulae: ['"a,b"'],
      allowBlank: true,
      showDropDown: false,
      showInputMessage: true,
      promptTitle: 'p',
      prompt: 'pp',
      showErrorMessage: true,
      errorStyle: 'warning',
      errorTitle: 'e',
      error: 'ee',
    });
  });

  it('reads each bound the way ExcelJS reads it', () => {
    const read = (type: 'whole' | 'decimal' | 'textLength' | 'time') =>
      fromCoreValidation({ type, formula1: '1.5', ...base }, 1900).formulae;
    // A number, and the number that is written: ExcelJS runs `parseInt`
    // over a whole bound, which turns 1.5 into 1 and `'1E2'` into 1.
    expect(read('whole')).toEqual([1.5]);
    expect(read('textLength')).toEqual([1.5]);
    expect(read('decimal')).toEqual([1.5]);
    expect(read('time')).toEqual(['1.5']);
    for (const [formula, value] of [
      ['1E2', 100],
      ['.5', 0.5],
      ['-3', -3],
    ] as const)
      expect(
        fromCoreValidation({ type: 'whole', formula1: formula, ...base }, 1900)
          .formulae,
      ).toEqual([value]);
    expect(
      fromCoreValidation({ type: 'date', formula1: '42370', ...base }, 1900)
        .formulae,
    ).toEqual([new Date(Date.UTC(2016, 0, 1))]);
    // The 1904 system counts from another day.
    expect(
      fromCoreValidation({ type: 'date', formula1: '42370', ...base }, 1904)
        .formulae,
    ).toEqual([new Date(Date.UTC(2020, 0, 2))]);
  });

  it('leaves a bound alone unless the whole text is the number', () => {
    // ExcelJS runs `parseInt` over it, so `'1+A1'` reads back as `1`
    // there and the rule is lost the moment it is written anywhere else.
    for (const formula of ['1+A1', '1 2', '', ' ', '5%'])
      expect(
        fromCoreValidation({ type: 'whole', formula1: formula, ...base }, 1900)
          .formulae,
      ).toEqual([formula]);
    // What is a number still reads as one, spaces and all, as `Number`
    // and `parseFloat` agree there.
    expect(
      fromCoreValidation({ type: 'decimal', formula1: ' 1.5 ', ...base }, 1900)
        .formulae,
    ).toEqual([1.5]);
  });

  it('leaves out the bounds of a rule that validates nothing', () => {
    // A file ExcelJS wrote can hold `<formula1>` under no type, where no
    // reader looks at it; a rule read back has to be one that can be
    // written again.
    expect(
      fromCoreValidation(
        {
          type: 'any',
          formula1: '1',
          formula2: '2',
          ...base,
          showInputMessage: true,
          prompt: 'hi',
        },
        1900,
      ),
    ).toEqual({ type: 'any', showInputMessage: true, prompt: 'hi' });
  });

  it('keeps a date serial that no `Date` can carry', () => {
    // Excel's 1900 system has a day JS has not, 1900-02-29 at serial 60,
    // so a `Date` there comes back one day late.
    for (const serial of ['60', '60.5'])
      expect(
        fromCoreValidation({ type: 'date', formula1: serial, ...base }, 1900)
          .formulae,
      ).toEqual([serial]);
    // The days around it travel fine.
    expect(
      fromCoreValidation({ type: 'date', formula1: '59', ...base }, 1900)
        .formulae,
    ).toEqual([new Date(Date.UTC(1900, 1, 28))]);
    expect(
      fromCoreValidation({ type: 'date', formula1: '61', ...base }, 1900)
        .formulae,
    ).toEqual([new Date(Date.UTC(1900, 2, 1))]);
    // A serial outside Excel's own range is no date either.
    expect(
      fromCoreValidation({ type: 'date', formula1: '-1', ...base }, 1900)
        .formulae,
    ).toEqual(['-1']);
  });

  it('keeps the text when a bound is no number', () => {
    expect(
      fromCoreValidation({ type: 'whole', formula1: '$B$1', ...base }, 1900)
        .formulae,
    ).toEqual(['$B$1']);
    expect(
      fromCoreValidation({ type: 'date', formula1: 'TODAY()', ...base }, 1900)
        .formulae,
    ).toEqual(['TODAY()']);
  });

  it('puts both bounds in one array, in order', () => {
    expect(
      fromCoreValidation(
        {
          type: 'decimal',
          operator: 'between',
          formula1: '1.5',
          formula2: '7',
          ...base,
        },
        1900,
      ),
    ).toEqual({
      type: 'decimal',
      operator: 'between',
      formulae: [1.5, 7],
    });
  });
});
