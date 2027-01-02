import type { ConditionalFormatEntry } from '@xcelljs/core';

import { describe, expect, it } from 'vitest';

import {
  fromCoreConditionalFormats,
  planConditionalFormatting,
  refRanges,
  spliceAt,
} from './conditional-format';

const fill = {
  type: 'pattern' as const,
  pattern: 'solid' as const,
  bgColor: { argb: 'FF00FF00' },
};

const plan = (rules: unknown[], ref = 'A1:A7') =>
  planConditionalFormatting({ ref, rules } as never);

/**
 * ExcelJS 4.4.0's own declarations, as its `index.d.ts` spells them: a
 * rule's `style` is a whole cell style, whose `fill` is the union holding
 * gradients. A value typed that way must go in as it stands — compat
 * refuses a gradient where it is read, not at `tsc`, or a rule carrying
 * nothing but a pattern would be turned away with it.
 */
interface ExcelJsFillGradient {
  type: 'gradient';
  gradient: 'angle' | 'path';
  degree?: number;
  stops: { position: number; color: { argb?: string } }[];
}
interface ExcelJsStyle {
  numFmt?: string;
  font?: { bold?: boolean; name?: string };
  alignment?: { horizontal?: 'center' };
  protection?: { locked?: boolean };
  border?: { left?: { style?: 'thin' } };
  fill?:
    | {
        type: 'pattern';
        pattern: 'solid';
        fgColor?: { argb?: string };
        bgColor?: { argb?: string };
      }
    | ExcelJsFillGradient;
}
interface ExcelJsExpressionRule {
  type: 'expression';
  priority: number;
  style?: Partial<ExcelJsStyle>;
  formulae?: unknown[];
}
interface ExcelJsOptions {
  ref: string;
  rules: ExcelJsExpressionRule[];
}

describe('the types ExcelJS declares', () => {
  it('go in as they stand', () => {
    const rule: ExcelJsExpressionRule = {
      type: 'expression',
      priority: 1,
      formulae: ['A1>1'],
      style: { font: { bold: true } },
    };
    const options: ExcelJsOptions = { ref: 'A1:A7', rules: [rule] };
    expect(planConditionalFormatting(options).rules[0]).toMatchObject({
      type: 'expression',
      formula: 'A1>1',
    });
    // A gradient carries over to the core's shape — a dxf in a file may
    // hold one, so reading must not fail — but the core takes only what
    // Excel's own dialog offers, and that is a pattern.
    const gradient: ExcelJsExpressionRule = {
      type: 'expression',
      priority: 1,
      formulae: ['A1>1'],
      style: {
        fill: {
          type: 'gradient',
          gradient: 'angle',
          degree: 90,
          stops: [{ position: 0, color: { argb: 'FFFF0000' } }],
        },
      },
    };
    expect(
      planConditionalFormatting({ ref: 'A1:A7', rules: [gradient] }).rules[0],
    ).toMatchObject({
      style: {
        fill: {
          type: 'gradient',
          degree: 90,
          stops: [{ position: 0, color: { rgb: 'FFFF0000' } }],
        },
      },
    });
  });
});

describe('the ref a conditional formatting covers', () => {
  it('may be whole columns or rows, said as the cells they hold', () => {
    expect(refRanges('A:C $d:$D 1:3 $2:$2 B2')).toEqual([
      'A1:C1048576',
      'd1:D1048576',
      'A1:XFD3',
      'A2:XFD2',
      'B2',
    ]);
  });

  it('is one range or several, spelled as the file spells them', () => {
    expect(refRanges('A1:E7')).toEqual(['A1:E7']);
    // ExcelJS hands `ref` straight to `sqref`, which separates ranges with
    // spaces (measured 4.4.0, 2026-11-27).
    expect(refRanges('A1:A3 C1:C3')).toEqual(['A1:A3', 'C1:C3']);
    expect(() => refRanges('')).toThrow(/needs a ref/);
    expect(() => refRanges(7 as never)).toThrow(/needs a ref/);
  });
});

describe('the rules compat gives the core', () => {
  it('takes the formula out of `formulae`', () => {
    expect(
      plan([{ type: 'expression', formulae: ['A1>2'], style: { fill } }]).rules,
    ).toEqual([
      { type: 'expression', formula: 'A1>2', style: { fill: toCore(fill) } },
    ]);
  });

  it('takes both ends of a `cellIs`, and its operator', () => {
    expect(
      plan([
        {
          type: 'cellIs',
          operator: 'between',
          formulae: [2, '$Z$1'],
          style: { fill },
        },
      ]).rules[0],
    ).toMatchObject({
      type: 'cellIs',
      operator: 'between',
      formula1: 2,
      formula2: '$Z$1',
    });
    // ExcelJS's own default, which it writes when none is given.
    expect(
      plan([{ type: 'cellIs', formulae: ['1'], style: { fill } }]).rules[0],
    ).toMatchObject({ operator: 'between' });
  });

  it('says which side of the average is not the one', () => {
    // ExcelJS names the side it formats; the core names the other one.
    expect(
      plan([{ type: 'aboveAverage', aboveAverage: false, style: { fill } }])
        .rules[0],
    ).toMatchObject({ type: 'aboveAverage', below: true });
    expect(
      plan([{ type: 'aboveAverage', aboveAverage: true, style: { fill } }])
        .rules[0],
    ).toEqual({ type: 'aboveAverage', style: { fill: toCore(fill) } });
    // The core reads these out of a file; ExcelJS has no shape for them,
    // so compat takes them as well as gives them.
    expect(
      plan([
        {
          type: 'aboveAverage',
          aboveAverage: true,
          equal: true,
          stdDev: 2,
          style: { fill },
        },
      ]).rules[0],
    ).toMatchObject({ equal: true, stdDev: 2 });
  });

  it('turns `cfvo` into thresholds and `color` into colors', () => {
    expect(
      plan([
        {
          type: 'colorScale',
          cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }],
          color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }],
        },
      ]).rules[0],
    ).toEqual({
      type: 'colorScale',
      colors: [{ rgb: 'FFFF0000' }, { rgb: 'FF00FF00' }],
      thresholds: [{ type: 'min' }, { type: 'percentile', value: 50 }],
    });
    expect(
      plan([{ type: 'iconSet', iconSet: '3Arrows', showValue: false }])
        .rules[0],
    ).toEqual({ type: 'iconSet', iconSet: '3Arrows', showValue: false });
    expect(
      plan([{ type: 'dataBar', gradient: true, color: { argb: 'FF638EC6' } }])
        .rules[0],
    ).toEqual({ type: 'dataBar', color: { rgb: 'FF638EC6' } });
  });

  it('counts the top ten when no rank is given', () => {
    // ExcelJS writes `rank="10"` for a rule that names none, and reads it
    // back as 10 (measured 4.4.0, 2026-11-27).
    expect(plan([{ type: 'top10', style: { fill } }]).rules[0]).toMatchObject({
      type: 'top10',
      rank: 10,
    });
  });

  it('takes every data bar field ExcelJS reads back', () => {
    // ExcelJS reads every one of these back out of a file it wrote, so a
    // copy must not be refused for saying what is already true.
    expect(
      plan([
        {
          type: 'dataBar',
          color: { argb: 'FF638EC6' },
          cfvo: [{ type: 'min' }, { type: 'max' }],
          x14Id: '{AE2D8FD3-0630-4313-825D-E94A5ED3F468}',
          gradient: true,
          minLength: 0,
          maxLength: 100,
          border: false,
          negativeBarColorSameAsPositive: true,
          negativeBarBorderColorSameAsPositive: true,
          axisPosition: 'auto',
          direction: 'leftToRight',
        },
      ]).rules[0],
    ).toMatchObject({
      type: 'dataBar',
      gradient: true,
      minLength: 0,
      maxLength: 100,
      negativeColor: 'same',
      direction: 'leftToRight',
    });
    expect(() =>
      plan([
        {
          type: 'dataBar',
          color: { argb: 'FF638EC6' },
          cfvo: [{ type: 'min' }],
        },
      ]),
    ).toThrow(/a data bar takes 2 thresholds, not 1/);
  });

  it('reads ExcelJS’s `operator` as the rule type the file holds', () => {
    // ExcelJS writes `type="containsBlanks" operator="containsBlanks"` for
    // its `containsText` rule with that operator (measured 4.4.0,
    // 2026-11-27), so the operator is the type.
    expect(
      plan([
        { type: 'containsText', operator: 'containsBlanks', style: { fill } },
      ]).rules[0],
    ).toMatchObject({ type: 'containsBlanks' });
    expect(
      plan([{ type: 'beginsWith', text: 'z', style: { fill } }]).rules[0],
    ).toMatchObject({ type: 'beginsWith', text: 'z' });
    // ExcelJS reads `notContainsText` back with the file's own operator.
    expect(
      plan([
        {
          type: 'notContainsText',
          operator: 'notContains',
          text: 'y',
          style: { fill },
        },
      ]).rules[0],
    ).toMatchObject({ type: 'notContainsText', text: 'y' });
    expect(
      plan([{ type: 'duplicateValues', style: { fill } }]).rules[0],
    ).toMatchObject({ type: 'duplicateValues' });
    expect(() =>
      plan([{ type: 'containsText', operator: 'startsWith', style: { fill } }]),
    ).toThrow(/`startsWith` as a conditional format operator/);
    expect(() =>
      plan([{ type: 'beginsWith', operator: 'endsWith', style: { fill } }]),
    ).toThrow(/cannot also be `endsWith`/);
  });

  it('needs the text a text rule looks for', () => {
    expect(() =>
      plan([{ type: 'containsText', text: '', style: { fill } }]),
    ).toThrow(/needs the `text` it looks for/);
    expect(() => plan([{ type: 'endsWith', style: { fill } }])).toThrow(
      /needs the `text` it looks for/,
    );
  });

  it('orders the rules by the number they were given', () => {
    // ExcelJS writes the numbers it is given and leaves the array order
    // alone; Excel applies the lowest number first. The core numbers the
    // rules itself, so the order is what carries.
    const { rules } = plan([
      { type: 'expression', priority: 5, formulae: ['A1>1'], style: { fill } },
      { type: 'expression', priority: 2, formulae: ['A1>2'], style: { fill } },
      { type: 'expression', formulae: ['A1>3'], style: { fill } },
    ]);
    expect(rules.map((rule) => (rule as { formula: string }).formula)).toEqual([
      'A1>2',
      'A1>1',
      // One with no number goes last, as ExcelJS numbers it from the
      // highest it has seen.
      'A1>3',
    ]);
    expect(() =>
      plan([
        {
          type: 'expression',
          priority: 'x',
          formulae: ['A1>1'],
          style: { fill },
        },
      ]),
    ).toThrow(/priority must be a number/);
  });

  it('takes what the core reads out of a file but ExcelJS has no shape for', () => {
    // `stopIfTrue` is in the file and in the core; ExcelJS neither reads
    // nor writes it, so compat takes it as well as gives it.
    expect(
      plan([
        {
          type: 'expression',
          formulae: ['A1>1'],
          stopIfTrue: true,
          style: { fill },
        },
      ]).rules[0],
    ).toMatchObject({ stopIfTrue: true });
    // A colour by theme, which has no `argb`.
    expect(
      plan([
        { type: 'dataBar', gradient: true, color: { theme: 4, tint: 0.4 } },
      ]).rules[0],
    ).toEqual({ type: 'dataBar', color: { theme: 4, tint: 0.4 } });
    // A colour scale with no colours at all: the core refuses it later,
    // and nothing here invents one.
    expect(
      plan([{ type: 'colorScale', cfvo: [{ type: 'min' }] }]).rules[0],
    ).toEqual({
      type: 'colorScale',
      colors: [],
      thresholds: [{ type: 'min' }],
    });
  });

  it('takes a rule that paints nothing', () => {
    // ExcelJS writes a rule with no format at all, which colours
    // nothing; the file says it by leaving the `dxfId` off.
    expect(plan([{ type: 'expression', formulae: ['A1>1'] }]).rules[0]).toEqual(
      { type: 'expression', formula: 'A1>1' },
    );
    // ExcelJS reads a rule's style back with `null` in every slot, and a
    // style of nothing but those is no style either.
    expect(
      plan([
        {
          type: 'expression',
          formulae: ['A1>1'],
          style: { font: null, fill: null, border: null, numFmt: null },
        },
      ]).rules[0],
    ).toEqual({ type: 'expression', formula: 'A1>1' });
    // The three that draw themselves need none.
    expect(
      plan([{ type: 'dataBar', gradient: true, color: { argb: 'FF638EC6' } }])
        .rules[0],
    ).toEqual({ type: 'dataBar', color: { rgb: 'FF638EC6' } });
  });

  it('refuses what the core cannot carry', () => {
    expect(() => planConditionalFormatting(null as never)).toThrow(
      /must be an object/,
    );
    expect(() => plan([])).toThrow(/needs rules/);
    expect(() => planConditionalFormatting({ ref: 'A1' } as never)).toThrow(
      /needs rules/,
    );
    expect(() => plan([null])).toThrow(/rule 0 of a conditional formatting/);
    // A `timePeriod` rule is carried now, with or without a style.
    expect(
      plan([{ type: 'timePeriod', timePeriod: 'today' }]).rules[0],
    ).toEqual({ type: 'timePeriod', timePeriod: 'today' });
    expect(() => plan([{ type: 'whatever' }])).toThrow(
      /does not support `whatever` conditional formatting/,
    );
    expect(() =>
      plan([{ type: 'expression', formulae: ['A1>1'], custom: true }]),
    ).toThrow(/`custom` in a conditional format/);
    // An icon set of one's own making: ExcelJS reads `custom` back as
    // false from a file it wrote, which asks for nothing.
    expect(
      plan([{ type: 'iconSet', iconSet: '3Arrows', custom: false }]).rules[0],
    ).toMatchObject({ type: 'iconSet' });
    // `custom: true` without the icons says nothing can be drawn.
    expect(() =>
      plan([{ type: 'iconSet', iconSet: '3Arrows', custom: true }]),
    ).toThrow(/needs the `icons` it draws/);
    // With them, the rule is the core's own icon set of its own icons.
    expect(
      plan([
        {
          type: 'iconSet',
          iconSet: '3Arrows',
          custom: true,
          icons: [
            { iconSet: '3Symbols', iconId: 0 },
            { iconSet: '3Flags', iconId: 1 },
            { iconSet: '3Stars', iconId: 2 },
          ],
        },
      ]).rules[0],
    ).toMatchObject({
      type: 'iconSet',
      icons: [
        { iconSet: '3Symbols', iconId: 0 },
        { iconSet: '3Flags', iconId: 1 },
        { iconSet: '3Stars', iconId: 2 },
      ],
    });
    // A formula too many says something the rule cannot hold.
    expect(() =>
      plan([
        { type: 'expression', formulae: ['A1>1', 'A1>2'], style: { fill } },
      ]),
    ).toThrow(/reads 1 formula, and 2 were given/);
    expect(() =>
      plan([
        {
          type: 'cellIs',
          operator: 'between',
          formulae: [1, 2, 3],
          style: { fill },
        },
      ]),
    ).toThrow(/reads 2 formulas, and 3 were given/);
    // A text rule is written from its text; ExcelJS hands back the
    // formula it made instead, whoever wrote the file.
    expect(() =>
      plan([
        {
          type: 'containsText',
          operator: 'containsText',
          formulae: ['NOT(ISERROR(SEARCH("x",A1)))'],
          style: { fill },
        },
      ]),
    ).toThrow(/is written from its `text`, not from a formula/);
    expect(() =>
      plan([{ type: 'expression', formulae: 'A1>1', style: { fill } }]),
    ).toThrow(/formulae must be an array/);
    expect(() => plan([{ type: 'expression', style: { fill } }])).toThrow(
      /needs a formula/,
    );
    expect(() => plan([{ type: 'colorScale', cfvo: 'no', color: [] }])).toThrow(
      /cfvo must be an array/,
    );
    expect(() => plan([{ type: 'dataBar' }])).toThrow(/needs a color object/);
  });

  it('carries the style fields Excel’s dialog does not offer', () => {
    const style = (over: Record<string, unknown>) =>
      plan([{ type: 'expression', formulae: ['A1>1'], style: over }]);
    // Excel keeps all four, though its dialog offers none of them
    // (16.115.2, 2026-12-03).
    expect(
      style({
        alignment: { horizontal: 'center', vertical: 'middle' },
        protection: { locked: false },
        font: { name: 'Arial', size: 14 },
      }).rules[0],
    ).toEqual({
      type: 'expression',
      formula: 'A1>1',
      style: {
        font: { name: 'Arial', size: 14 },
        alignment: { horizontal: 'center', vertical: 'center' },
        protection: { locked: false },
      },
    });
    // A field no font of ExcelJS's has is still refused by name.
    expect(() => style({ font: { nope: 1 } })).toThrow(
      /`nope` in a conditional format’s font/,
    );
    // Only nothing at all is nothing asked for: a `false` or a `0`
    // asks for an alignment there is no such thing as, and a list is
    // no alignment either.
    for (const given of [false, 0, '', []])
      for (const field of ['alignment', 'protection'])
        expect(() => style({ [field]: given })).toThrow(/must be an object/);
    // ExcelJS reads a style back with `null` for every part the file does
    // not hold: nothing given is nothing asked for.
    expect(
      style({
        alignment: null,
        protection: null,
        font: null,
        border: null,
        numFmt: null,
        fill,
      }).rules[0],
    ).toEqual({
      type: 'expression',
      formula: 'A1>1',
      style: { fill: toCore(fill) },
    });
    expect(() =>
      plan([{ type: 'expression', formulae: ['A1>1'], style: 'red' }]),
    ).toThrow(/style must be an object/);
    // What draws itself takes no style.
    expect(() =>
      plan([{ type: 'dataBar', color: { argb: 'FF0000FF' }, style: { fill } }]),
    ).toThrow(/draws itself and takes no style/);
  });

  it('takes the number format as a code or as ExcelJS reads one back', () => {
    const numFmt = (given: unknown) =>
      plan([
        { type: 'expression', formulae: ['A1>1'], style: { numFmt: given } },
      ]).rules[0];
    expect(numFmt('0.00')).toMatchObject({ style: { numberFormat: '0.00' } });
    // ExcelJS reads a format back as `{id, formatCode}` and writes that
    // object into the file as `[object Object]` (measured 4.4.0,
    // 2026-11-27); the code is what it means.
    expect(numFmt({ id: 2, formatCode: '0.00' })).toMatchObject({
      style: { numberFormat: '0.00' },
    });
    expect(() => numFmt({ id: 2 })).toThrow(/needs a number format/);
  });

  it('takes a font, a border and a fill as ExcelJS writes them', () => {
    const { rules } = plan([
      {
        type: 'expression',
        formulae: ['A1>1'],
        style: {
          font: { bold: true, underline: true, color: { argb: 'FFFF0000' } },
          border: { left: { style: 'thin' } },
        },
      },
    ]);
    expect(rules[0]).toMatchObject({
      style: {
        font: { bold: true, underline: 'single', color: { rgb: 'FFFF0000' } },
      },
    });
  });
});

describe('the conditional formatting compat reads out of the core', () => {
  const entry = (
    over: Partial<ConditionalFormatEntry>,
  ): ConditionalFormatEntry =>
    ({
      ranges: ['A1:A7'],
      element: 0,
      priority: 1,
      stopIfTrue: false,
      type: 'expression',
      formula: 'A1>1',
      ...over,
    }) as ConditionalFormatEntry;

  it('groups the rules by the element they sit in', () => {
    const groups = fromCoreConditionalFormats([
      entry({}),
      entry({ priority: 2, formula: 'A1>2' }),
      entry({ element: 1, ranges: ['C1:C3'], priority: 3, formula: 'C1>1' }),
    ]);
    expect(groups).toHaveLength(2);
    expect(groups[0]!.rules).toHaveLength(2);
    expect(groups[1]).toEqual({
      ref: 'C1:C3',
      rules: [{ type: 'expression', priority: 3, formulae: ['C1>1'] }],
    });
    // Several ranges come back as the one `ref` ExcelJS takes.
    expect(
      fromCoreConditionalFormats([entry({ ranges: ['A1:A3', 'C1:C3'] })])[0]!
        .ref,
    ).toBe('A1:A3 C1:C3');
  });

  it('is frozen all the way down', () => {
    // ExcelJS hands back the array it writes from, so `push` and
    // `rules[0].style = …` reach its file; here they would change a copy.
    const groups = fromCoreConditionalFormats([entry({})]);
    const loose = groups as unknown as Record<string, unknown>[];
    expect(() => loose.push({})).toThrow(TypeError);
    expect(() => {
      (groups[0]!.rules[0] as unknown as Record<string, unknown>)['priority'] =
        9;
    }).toThrow(TypeError);
  });

  it('gives each kind the shape ExcelJS gives it', () => {
    const one = (over: Partial<ConditionalFormatEntry>) =>
      fromCoreConditionalFormats([entry(over)])[0]!.rules[0]!;
    expect(
      one({
        type: 'cellIs',
        operator: 'between',
        formula1: '1',
        formula2: '2',
      }),
    ).toEqual({
      type: 'cellIs',
      operator: 'between',
      priority: 1,
      formulae: ['1', '2'],
    });
    expect(one({ type: 'cellIs', operator: 'equal', formula1: '1' })).toEqual({
      type: 'cellIs',
      operator: 'equal',
      priority: 1,
      formulae: ['1'],
    });
    expect(
      one({ type: 'top10', rank: 3, percent: false, bottom: true }),
    ).toEqual({
      type: 'top10',
      priority: 1,
      rank: 3,
      percent: false,
      bottom: true,
    });
    expect(one({ type: 'aboveAverage', below: true, equal: true })).toEqual({
      type: 'aboveAverage',
      priority: 1,
      aboveAverage: false,
      equal: true,
    });
    expect(one({ type: 'aboveAverage', stdDev: 2 })).toMatchObject({
      aboveAverage: true,
      stdDev: 2,
    });
    expect(
      one({
        type: 'colorScale',
        colors: [{ rgb: 'FFFF0000' }, {}],
        thresholds: [{ type: 'min' }, { type: 'percent', value: '50' }],
      }),
    ).toEqual({
      type: 'colorScale',
      priority: 1,
      // The file holds a threshold's value as text; ExcelJS reads a number.
      cfvo: [{ type: 'min' }, { type: 'percent', value: 50 }],
      color: [{ argb: 'FFFF0000' }, {}],
    });
    expect(
      one({ type: 'dataBar', color: { rgb: 'FF638EC6' }, showValue: true }),
    ).toEqual({
      type: 'dataBar',
      priority: 1,
      cfvo: [],
      color: { argb: 'FF638EC6' },
      showValue: true,
    });
    expect(
      one({
        type: 'iconSet',
        iconSet: '3Arrows',
        showValue: true,
        reverse: false,
      }),
    ).toMatchObject({ type: 'iconSet', iconSet: '3Arrows', reverse: false });
    // A colour the file gives by theme has no `argb`.
    expect(
      one({ type: 'dataBar', color: { theme: 4 }, showValue: true }),
    ).toMatchObject({ color: { theme: 4 } });
    // A data bar a file left without a colour at all.
    expect(one({ type: 'dataBar', showValue: true })).toMatchObject({
      color: {},
    });
  });

  it('gives a formula threshold the formula, not a number', () => {
    // ExcelJS reads `<cfvo type="formula" val="$Z$1"/>` back as `NaN` and
    // writes `val="NaN"` into the file from it (measured 4.4.0,
    // 2026-11-27), so a rule read through it cannot be copied.
    expect(
      fromCoreConditionalFormats([
        entry({
          type: 'dataBar',
          color: { rgb: 'FF638EC6' },
          showValue: true,
          thresholds: [{ type: 'formula', value: '$Z$1' }, { type: 'max' }],
        }),
      ])[0]!.rules[0]!['cfvo'],
    ).toEqual([{ type: 'formula', value: '$Z$1' }, { type: 'max' }]);
    // A number stays a number, as ExcelJS gives one.
    expect(
      fromCoreConditionalFormats([
        entry({
          type: 'colorScale',
          colors: [],
          thresholds: [
            { type: 'percent', value: '0' },
            { type: 'num', value: '-1.5' },
            { type: 'num', value: '' },
          ],
        }),
      ])[0]!.rules[0]!['cfvo'],
    ).toEqual([
      { type: 'percent', value: 0 },
      { type: 'num', value: -1.5 },
      { type: 'num', value: '' },
    ]);
  });

  it('carries which way a value on the threshold goes', () => {
    // The file says it (`gte="0"`) and ExcelJS neither reads nor writes
    // it, so a rule read through it shows the other icon on that value.
    expect(
      fromCoreConditionalFormats([
        entry({
          type: 'iconSet',
          iconSet: '3Arrows',
          showValue: true,
          thresholds: [
            { type: 'percent', value: '0' },
            { type: 'percent', value: '33', gte: false },
          ],
        }),
      ])[0]!.rules[0]!['cfvo'],
    ).toEqual([
      { type: 'percent', value: 0 },
      { type: 'percent', value: 33, gte: false },
    ]);
    expect(
      plan([
        {
          type: 'iconSet',
          iconSet: '3Arrows',
          cfvo: [
            { type: 'percent', value: 0 },
            { type: 'percent', value: 33, gte: false },
          ],
        },
      ]).rules[0],
    ).toMatchObject({
      thresholds: [
        { type: 'percent', value: 0 },
        { type: 'percent', value: 33, gte: false },
      ],
    });
  });

  it('reads a rule’s gradient fill, which a dxf may carry too', () => {
    const style = fromCoreConditionalFormats([
      entry({
        style: {
          font: { bold: true },
          fill: {
            type: 'gradient',
            degree: 90,
            stops: [
              { position: 0, color: { rgb: 'FFFF0000' } },
              { position: 1, color: { rgb: 'FF0000FF' } },
            ],
          },
        },
      }),
    ])[0]!.rules[0]!.style!;
    expect(style.font).toEqual({ bold: true });
    expect(style.fill).toEqual({
      type: 'gradient',
      gradient: 'angle',
      degree: 90,
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    });
  });

  it('reads a number as Array.prototype.splice reads one', () => {
    // Measured against ExcelJS 4.4.0 on three formattings (2026-11-29):
    // a negative number counts from the end, one past the end takes
    // nothing, a fraction is cut toward zero and `NaN` is the start.
    expect(
      [1, -1, 9, 1.7, NaN, -9, Infinity, -Infinity].map((n) => spliceAt(n, 3)),
    ).toEqual([1, 2, undefined, 1, 0, 0, undefined, 0]);
    expect(spliceAt(0, 0)).toBeUndefined();
  });

  it('reads an Excel 2010 icon set of its own icons', () => {
    // A rule Excel 2007 cannot spell lives in the sheet's `<extLst>`
    // alone; its cells have no `<conditionalFormatting>` of their own,
    // so it comes as a group of its own.
    expect(
      fromCoreConditionalFormats(
        [],
        [
          {
            ranges: 'A1:A7',
            rules: [
              {
                type: 'iconSet',
                id: '{B}',
                priority: 2,
                cfvo: [
                  { type: 'percent', value: '0', gte: undefined },
                  { type: 'percent', value: '50', gte: false },
                  { type: 'formula', value: '$E$1', gte: true },
                ],
                iconSet: {
                  name: '3Stars',
                  reverse: false,
                  showValue: true,
                  custom: true,
                  icons: [{ iconSet: '3Symbols', iconId: 1 }],
                },
              },
            ],
          },
        ],
      ),
    ).toEqual([
      {
        ref: 'A1:A7',
        rules: [
          {
            type: 'iconSet',
            priority: 2,
            x14Id: '{B}',
            cfvo: [
              { type: 'percent', value: 0 },
              { type: 'percent', value: 50, gte: false },
              // A formula threshold keeps its text, as a 2007 one does.
              { type: 'formula', value: '$E$1', gte: true },
            ],
            iconSet: '3Stars',
            reverse: false,
            showValue: true,
            custom: true,
            icons: [{ iconSet: '3Symbols', iconId: 1 }],
          },
        ],
      },
    ]);
  });

  it('reads an Excel 2010 data bar and an icon set that says little', () => {
    expect(
      fromCoreConditionalFormats(
        [],
        [
          {
            ranges: 'A1',
            rules: [
              {
                type: 'dataBar',
                id: undefined,
                priority: undefined,
                cfvo: [{ type: undefined, value: undefined, gte: undefined }],
                dataBar: {
                  minLength: 10,
                  maxLength: 90,
                  showValue: false,
                  border: true,
                  gradient: false,
                  negativeBarColorSameAsPositive: false,
                  negativeBarBorderColorSameAsPositive: false,
                  axisPosition: 'middle',
                  direction: 'rightToLeft',
                  colors: { negativeFillColor: { rgb: 'FFFF0000' } },
                },
              },
              {
                type: 'iconSet',
                id: undefined,
                priority: 3,
                cfvo: [],
                iconSet: {
                  name: undefined,
                  reverse: true,
                  showValue: false,
                  custom: false,
                  icons: [],
                },
              },
            ],
          },
        ],
      )[0]!.rules,
    ).toEqual([
      {
        type: 'dataBar',
        priority: 0,
        cfvo: [{ type: 'num' }],
        minLength: 10,
        maxLength: 90,
        showValue: false,
        border: true,
        gradient: false,
        negativeBarColorSameAsPositive: false,
        negativeBarBorderColorSameAsPositive: false,
        axisPosition: 'middle',
        direction: 'rightToLeft',
        negativeFillColor: { argb: 'FFFF0000' },
      },
      {
        type: 'iconSet',
        priority: 3,
        cfvo: [],
        reverse: true,
        showValue: false,
      },
    ]);
  });

  it('gives a rule with an Excel 2010 half only what that half says', () => {
    const named = entry({ type: 'dataBar', x14Id: '{A}' });
    // No 2010 half under that id: the rule is itself, plus the name.
    expect(fromCoreConditionalFormats([named])[0]!.rules[0]).toEqual({
      type: 'dataBar',
      priority: 1,
      x14Id: '{A}',
      cfvo: [],
      color: {},
      showValue: undefined,
    });
    // One that is no data bar and says no thresholds leaves both alone.
    const twins = new Map([
      [
        '{A}',
        {
          type: 'iconSet',
          id: '{A}',
          priority: undefined,
          cfvo: [],
        },
      ],
    ]);
    expect(fromCoreConditionalFormats([named], [], twins)[0]!.rules[0]).toEqual(
      {
        type: 'dataBar',
        priority: 1,
        x14Id: '{A}',
        cfvo: [],
        color: {},
        showValue: undefined,
      },
    );
  });

  it('gives an Excel 2010 colour that names a theme, not an rgb', () => {
    expect(
      fromCoreConditionalFormats(
        [],
        [
          {
            ranges: 'A1',
            rules: [
              {
                type: 'dataBar',
                id: undefined,
                priority: undefined,
                cfvo: [],
                dataBar: {
                  minLength: 10,
                  maxLength: 90,
                  showValue: true,
                  border: false,
                  gradient: true,
                  negativeBarColorSameAsPositive: false,
                  negativeBarBorderColorSameAsPositive: true,
                  axisPosition: 'automatic',
                  direction: 'context',
                  colors: { axisColor: { theme: 4, tint: -0.25 } },
                },
              },
            ],
          },
        ],
      )[0]!.rules[0]!['axisColor'],
    ).toEqual({ theme: 4, tint: -0.25 });
  });

  it('reads an Excel 2010 rule it has no model for by its type alone', () => {
    expect(
      fromCoreConditionalFormats(
        [],
        [
          {
            ranges: 'B1',
            rules: [
              { type: undefined, id: undefined, priority: undefined, cfvo: [] },
            ],
          },
        ],
      ),
    ).toEqual([
      { ref: 'B1', rules: [{ type: 'unknown', priority: 0, cfvo: [] }] },
    ]);
  });

  it('gives a text rule the type and operator ExcelJS gives it', () => {
    const one = (over: Partial<ConditionalFormatEntry>) =>
      fromCoreConditionalFormats([entry(over)])[0]!.rules[0]!;
    // Measured 4.4.0, 2026-11-27, reading a file xcelljs wrote.
    expect(one({ type: 'containsText', text: 'x' })).toEqual({
      type: 'containsText',
      operator: 'containsText',
      priority: 1,
      text: 'x',
    });
    expect(one({ type: 'notContainsText', text: 'y' })).toMatchObject({
      type: 'notContainsText',
      operator: 'notContains',
    });
    expect(one({ type: 'endsWith', text: 'z' })).toMatchObject({
      type: 'endsWith',
      operator: 'endsWith',
    });
    expect(one({ type: 'containsBlanks' })).toEqual({
      type: 'containsText',
      operator: 'containsBlanks',
      priority: 1,
    });
    for (const type of [
      'notContainsBlanks',
      'containsErrors',
      'notContainsErrors',
    ])
      expect(one({ type } as never)).toMatchObject({
        type: 'containsText',
        operator: type,
      });
    expect(one({ type: 'duplicateValues' })).toEqual({
      type: 'duplicateValues',
      priority: 1,
    });
    expect(one({ type: 'uniqueValues' })).toMatchObject({
      type: 'uniqueValues',
    });
  });

  it('hands a date rule over in the shape ExcelJS reads one', () => {
    // The formula goes in the list ExcelJS puts it in, so the rule can
    // be given straight back to `addConditionalFormatting`.
    expect(
      fromCoreConditionalFormats([
        entry({
          type: 'timePeriod',
          timePeriod: 'lastWeek',
          formula: 'TODAY()',
          stopIfTrue: true,
        }),
      ])[0]!.rules[0],
    ).toEqual({
      type: 'timePeriod',
      priority: 1,
      stopIfTrue: true,
      timePeriod: 'lastWeek',
      formulae: ['TODAY()'],
    });
  });

  it('gives the style back as ExcelJS gives one', () => {
    const style = fromCoreConditionalFormats([
      entry({
        style: {
          font: { bold: true, color: { rgb: 'FFFF0000' } },
          fill: {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { rgb: 'FF00FF00' },
          },
          border: { left: { style: 'thin' } },
          numberFormat: '0.00',
        },
      }),
    ])[0]!.rules[0]!.style!;
    expect(style).toEqual({
      font: { bold: true, color: { argb: 'FFFF0000' } },
      // Excel writes a solid conditional fill into the `bgColor` of the
      // dxf — the opposite slot from a cell's — and the core reads that
      // colour as the pattern's foreground, which is what it paints.
      // ExcelJS says `bgColor` there (measured 4.4.0, 2026-11-27).
      fill: {
        type: 'pattern',
        pattern: 'solid',
        bgColor: { argb: 'FF00FF00' },
      },
      border: { left: { style: 'thin' } },
      numFmt: '0.00',
    });
    // A pattern that is not solid keeps both colours where they were.
    expect(
      fromCoreConditionalFormats([
        entry({
          style: {
            fill: {
              type: 'pattern',
              pattern: 'gray125',
              fgColor: { rgb: 'FF00FF00' },
              bgColor: { rgb: 'FFFF0000' },
            },
          },
        }),
      ])[0]!.rules[0]!.style!.fill,
    ).toMatchObject({ fgColor: { argb: 'FF00FF00' } });
    // A style holding nothing compat reads is an empty style.
    expect(
      fromCoreConditionalFormats([entry({ style: {} })])[0]!.rules[0]!.style,
    ).toEqual({});
  });
});

/** The same fill as the core holds it. */
function toCore(given: typeof fill) {
  return {
    type: given.type,
    pattern: given.pattern,
    bgColor: { rgb: given.bgColor.argb },
  };
}

describe('a name every object answers to', () => {
  it('is not a kind of rule', () => {
    for (const type of ['constructor', 'toString', '__proto__'])
      expect(() => plan([{ type }])).toThrow(
        `does not support \`${type}\` conditional formatting yet`,
      );
  });
});
