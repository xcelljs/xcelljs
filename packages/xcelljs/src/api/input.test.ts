import type { CellStyle } from '../model/style';
import type { CellValue } from '../model/value';
import type { CellInput } from './input';

import { describe, expect, it } from 'vitest';

import { ERROR_CODES } from '../model/value';
import { XcellError } from '../util/errors';
import {
  applyStyle,
  checkSheetViews,
  checkWorkbookViews,
  normalizeColor,
  toCellValue,
  validateStyleInput,
} from './input';

const BASE: CellStyle = Object.freeze({
  numberFormat: 'General',
  font: Object.freeze({ name: 'Calibri', size: 11 }),
  fill: Object.freeze({ type: 'pattern', pattern: 'none' }),
  border: Object.freeze({}),
});

describe('toCellValue', () => {
  it('maps null and undefined to an empty value', () => {
    expect(toCellValue(null)).toEqual({ kind: 'empty' });
    expect(toCellValue(undefined)).toEqual({ kind: 'empty' });
  });

  it('maps plain strings, numbers and booleans', () => {
    expect(toCellValue('')).toEqual({ kind: 'string', value: '' });
    expect(toCellValue('hi')).toEqual({ kind: 'string', value: 'hi' });
    expect(toCellValue(-0.5)).toEqual({ kind: 'number', value: -0.5 });
    expect(toCellValue(false)).toEqual({ kind: 'boolean', value: false });
  });

  it('accepts text up to 32767 characters and no more', () => {
    expect(toCellValue('x'.repeat(32_767))).toMatchObject({ kind: 'string' });
    expect(() => toCellValue('x'.repeat(32_768))).toThrow(XcellError);
    expect(() => toCellValue('x'.repeat(32_768))).toThrow(
      'text is 32768 characters; Excel allows 32767',
    );
  });

  it.each([Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY])(
    'rejects the number %s, plain or as a cell value',
    (n) => {
      expect(() => toCellValue(n)).toThrow(`${n} cannot be stored in a cell`);
      expect(() => toCellValue({ kind: 'number', value: n })).toThrow(
        `${n} cannot be stored in a cell`,
      );
    },
  );

  it('rejects a Date and points to setDate', () => {
    expect(() => toCellValue(new Date() as never)).toThrow(XcellError);
    expect(() => toCellValue(new Date() as never)).toThrow(
      /cell\.setDate\(date, "utc" \| "local"\)/,
    );
  });

  it.each<[string, unknown]>([
    ['no kind', {}],
    ['an unknown kind', { kind: 'hyperlink', value: 'x' }],
    ['a non-string kind', { kind: 1 }],
    ['an array', []],
  ])('rejects an object with %s', (_, input) => {
    expect(() => toCellValue(input as CellInput)).toThrow(
      'not a cell value: expected { kind: ... }',
    );
  });

  it.each<[string, unknown]>([
    ['function', () => 1],
    ['symbol', Symbol('s')],
    ['bigint', 1n],
  ])('rejects a %s', (type, input) => {
    expect(() => toCellValue(input as CellInput)).toThrow(XcellError);
    expect(() => toCellValue(input as CellInput)).toThrow(
      `cannot store a ${type} in a cell`,
    );
  });

  it('passes every cell value kind through, frozen, and a frozen one as it is', () => {
    const values: CellValue[] = [
      { kind: 'empty' },
      { kind: 'number', value: 1 },
      { kind: 'string', value: 's' },
      { kind: 'richText', runs: [{ text: 'r', font: { bold: true } }] },
      { kind: 'boolean', value: true },
      { kind: 'error', code: '#N/A' },
      {
        kind: 'date',
        value: {
          year: 2026,
          month: 1,
          day: 2,
          hour: 0,
          minute: 0,
          second: 0,
          millisecond: 0,
        },
      },
      { kind: 'formula', formula: 'A1+1' },
    ];
    for (const value of values) {
      const kept = toCellValue(value);
      expect(kept).toEqual(value);
      expect(toCellValue(kept)).toBe(kept);
    }
  });

  it('accepts every known error code and rejects others', () => {
    for (const code of ERROR_CODES)
      expect(toCellValue({ kind: 'error', code })).toEqual({
        kind: 'error',
        code,
      });
    expect(() => toCellValue({ kind: 'error', code: '#WHAT?' })).toThrow(
      'unknown error value #WHAT?',
    );
  });
});

describe('normalizeColor', () => {
  it.each([
    ['abcdef', 'FFABCDEF'],
    ['#abcdef', 'FFABCDEF'],
    ['80abcdef', '80ABCDEF'],
    ['#80ABCDEF', '80ABCDEF'],
  ])('turns %s into %s', (rgb, expected) => {
    expect(normalizeColor({ rgb })).toEqual({ rgb: expected });
  });

  it('keeps the other color fields', () => {
    expect(normalizeColor({ rgb: '112233', tint: 0.5 })).toEqual({
      rgb: 'FF112233',
      tint: 0.5,
    });
  });

  it('returns a color without rgb unchanged', () => {
    const theme = { theme: 4, tint: -0.25 };
    expect(normalizeColor(theme)).toBe(theme);
  });

  it.each([
    'red',
    '',
    '#',
    '#12345',
    '1234567',
    '123456789',
    'GGGGGG',
    '##123456',
  ])('rejects %j', (rgb) => {
    expect(() => normalizeColor({ rgb })).toThrow(XcellError);
    expect(() => normalizeColor({ rgb })).toThrow(
      `invalid color "${rgb}": use RRGGBB or AARRGGBB`,
    );
  });
});

describe('applyStyle', () => {
  it('returns an equal copy for an empty change', () => {
    const style = applyStyle(BASE, {});
    expect(style).toEqual(BASE);
    expect(style).not.toBe(BASE);
  });

  it('sets the number format', () => {
    expect(applyStyle(BASE, { numberFormat: '0.00%' }).numberFormat).toBe(
      '0.00%',
    );
  });

  it('merges font fields, normalizes the color and removes undefined fields', () => {
    const bold = applyStyle(BASE, {
      font: { bold: true, color: { rgb: '#ff0000' } },
    });
    expect(bold.font).toEqual({
      name: 'Calibri',
      size: 11,
      bold: true,
      color: { rgb: 'FFFF0000' },
    });
    const plain = applyStyle(bold, { font: { bold: undefined, italic: true } });
    expect(plain.font).toEqual({
      name: 'Calibri',
      size: 11,
      italic: true,
      color: { rgb: 'FFFF0000' },
    });
    expect('bold' in plain.font).toBe(false);
    // Fonts are merged, not replaced.
    expect(applyStyle(BASE, { font: { size: 14 } }).font).toEqual({
      name: 'Calibri',
      size: 14,
    });
  });

  it('replaces the fill and normalizes pattern colors', () => {
    expect(
      applyStyle(BASE, {
        fill: {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { rgb: '1f4e78' },
          bgColor: { rgb: '#00ff00' },
        },
      }).fill,
    ).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { rgb: 'FF1F4E78' },
      bgColor: { rgb: 'FF00FF00' },
    });
    expect(
      applyStyle(BASE, { fill: { type: 'pattern', pattern: 'gray125' } }).fill,
    ).toEqual({ type: 'pattern', pattern: 'gray125' });
    expect(() =>
      applyStyle(BASE, {
        fill: { type: 'pattern', pattern: 'solid', bgColor: { rgb: 'nope' } },
      }),
    ).toThrow(/invalid color "nope"/);
  });

  it('spells a gradient stop’s color as the file does', () => {
    const gradient = {
      type: 'gradient',
      gradient: 'path',
      stops: [
        { position: 0, color: { rgb: '#ff0000' } },
        { position: 1, color: { theme: 4, tint: 0.5 } },
      ],
    } as const;
    expect(applyStyle(BASE, { fill: gradient }).fill).toEqual({
      type: 'gradient',
      gradient: 'path',
      stops: [
        { position: 0, color: { rgb: 'FFFF0000' } },
        { position: 1, color: { theme: 4, tint: 0.5 } },
      ],
    });
    // A color Excel could not read is turned down, as a pattern's is.
    expect(() =>
      applyStyle(BASE, {
        fill: {
          type: 'gradient',
          stops: [{ position: 0, color: { rgb: 'NOPE' } }],
        },
      }),
    ).toThrow(/use RRGGBB or AARRGGBB/);
  });

  it('merges border edges and normalizes the colors being set', () => {
    const boxed = applyStyle(BASE, {
      border: {
        left: { style: 'thin', color: { rgb: '#000000' } },
        top: { style: 'thick' },
        diagonalUp: true,
      },
    });
    expect(boxed.border).toEqual({
      left: { style: 'thin', color: { rgb: 'FF000000' } },
      top: { style: 'thick' },
      diagonalUp: true,
    });
    const changed = applyStyle(boxed, {
      border: { top: undefined, bottom: { style: 'double' } },
    });
    expect(changed.border).toEqual({
      left: { style: 'thin', color: { rgb: 'FF000000' } },
      bottom: { style: 'double' },
      diagonalUp: true,
    });
    expect(() =>
      applyStyle(BASE, {
        border: { right: { style: 'thin', color: { rgb: 'blue' } } },
      }),
    ).toThrow(/invalid color "blue"/);
  });

  it('leaves border edges it is not setting exactly as they were read', () => {
    // Colors read from a file are kept verbatim, even ones xcelljs would not write.
    const fromFile: CellStyle = {
      ...BASE,
      border: {
        right: { style: 'thin', color: { rgb: 'BOGUS' } },
        top: { style: 'thin', color: { rgb: 'FF0000' } },
      },
    };
    const style = applyStyle(fromFile, {
      border: { left: { style: 'thin', color: { rgb: '00ff00' } } },
    });
    expect(style.border).toEqual({
      left: { style: 'thin', color: { rgb: 'FF00FF00' } },
      right: { style: 'thin', color: { rgb: 'BOGUS' } },
      top: { style: 'thin', color: { rgb: 'FF0000' } },
    });
  });

  it('merges alignment and protection, starting from none', () => {
    const aligned = applyStyle(BASE, {
      alignment: { horizontal: 'center', wrapText: true },
      protection: { locked: false },
    });
    expect(aligned.alignment).toEqual({ horizontal: 'center', wrapText: true });
    expect(aligned.protection).toEqual({ locked: false });
    const changed = applyStyle(aligned, {
      alignment: { wrapText: undefined, vertical: 'top' },
      protection: { hidden: true },
    });
    expect(changed.alignment).toEqual({
      horizontal: 'center',
      vertical: 'top',
    });
    expect(changed.protection).toEqual({ locked: false, hidden: true });
    expect(
      applyStyle(changed, { protection: { locked: undefined } }).protection,
    ).toEqual({ hidden: true });
  });

  it('never mutates the current style', () => {
    const current: CellStyle = Object.freeze({
      ...BASE,
      alignment: Object.freeze({ indent: 1 }),
    });
    const next = applyStyle(current, {
      numberFormat: '0',
      font: { bold: true },
      alignment: { indent: 2 },
    });
    expect(current.alignment).toEqual({ indent: 1 });
    expect(current.font).toEqual({ name: 'Calibri', size: 11 });
    expect(next.alignment).toEqual({ indent: 2 });
  });
});

describe('style values that would produce a broken file are refused', () => {
  it.each([
    [{ alignment: { textRotation: 999 } }, /alignment.textRotation/],
    [{ alignment: { textRotation: 181 } }, /alignment.textRotation/],
    [{ alignment: { indent: -1 } }, /alignment.indent: -1/],
    [{ alignment: { indent: 1.5 } }, /an integer from 0 to 250/],
    [{ alignment: { relativeIndent: 16 } }, /relativeIndent/],
    [{ alignment: { readingOrder: 3 } }, /readingOrder/],
    [{ alignment: { horizontal: 'middle' } }, /alignment.horizontal/],
    [{ alignment: { vertical: 'middle' } }, /alignment.vertical/],
    [{ alignment: { wrapText: 'yes' } }, /alignment.wrapText/],
    [{ font: { size: 0 } }, /font.size/],
    [{ font: { size: Number.NaN } }, /font.size/],
    [{ font: { size: 410 } }, /font.size/],
    [{ font: { name: '' } }, /font.name/],
    [{ font: { name: 'x'.repeat(32) } }, /font.name/],
    [{ font: { bold: 1 } }, /font.bold/],
    [{ font: { underline: 'wavy' } }, /font.underline/],
    [{ font: { vertAlign: 'top' } }, /font.vertAlign/],
    [{ font: { scheme: 'body' } }, /font.scheme/],
    [{ font: { family: 15 } }, /font.family/],
    [{ font: { charset: 256 } }, /font.charset/],
    [{ font: { color: { theme: -1 } } }, /font.color.theme/],
    [{ font: { color: { indexed: 0.5 } } }, /font.color.indexed/],
    [{ font: { color: { tint: 2 } } }, /font.color.tint/],
    [{ font: { color: { auto: 'no' } } }, /font.color.auto/],
    [{ font: { color: { rgb: 7 } } }, /font.color.rgb/],
    [{ font: { color: 'red' } }, /font.color/],
    [{ fill: { type: 'image' } }, /fill.type/],
    [{ fill: { type: 'pattern', pattern: 'dots' } }, /fill.pattern/],
    [{ fill: { type: 'pattern', fgColor: { tint: -2 } } }, /fill.fgColor.tint/],
    [
      { fill: { type: 'pattern', bgColor: { theme: 1.5 } } },
      /fill.bgColor.theme/,
    ],
    [{ border: { left: { style: 'wavy' } } }, /border.left.style/],
    [
      { border: { top: { color: { indexed: -3 } } } },
      /border.top.color.indexed/,
    ],
    [{ border: { diagonalUp: 1 } }, /border.diagonalUp/],
    [{ border: { diagonalDown: 'x' } }, /border.diagonalDown/],
    [{ border: { outline: null } }, /border.outline/],
    [{ protection: { locked: 'true' } }, /protection.locked/],
    [{ protection: { hidden: 0 } }, /protection.hidden/],
    [{ numberFormat: '' }, /numberFormat/],
    [{ numberFormat: 'x'.repeat(256) }, /numberFormat/],
    [{ numberFormat: 5 }, /numberFormat/],
    [{ fill: { type: 'gradient', gradient: 'radial' } }, /fill.gradient/],
    [{ fill: { type: 'gradient', degree: 'x' } }, /fill.degree/],
    // Excel will not open a file whose side or stop lies outside 0 to 1
    // (16.115.2 measured, 2026-12-02).
    [{ fill: { type: 'gradient', left: 1.5, stops: [] } }, /fill.left/],
    [{ fill: { type: 'gradient', bottom: -0.5, stops: [] } }, /fill.bottom/],
    [{ fill: { type: 'gradient' } }, /fill.stops/],
    [{ fill: { type: 'gradient', stops: 'A1' } }, /fill.stops/],
    [{ fill: { type: 'gradient', stops: [null] } }, /fill.stops\[0\]/],
    [{ fill: { type: 'gradient', stops: [{}] } }, /fill.stops\[0\].position/],
    [
      {
        fill: {
          type: 'gradient',
          stops: [
            { position: 0, color: { rgb: 'FFFF0000' } },
            { position: 2, color: { rgb: 'FF0000FF' } },
          ],
        },
      },
      /fill.stops\[1\].position/,
    ],
    // Excel will not open a file with a colourless stop either.
    [
      { fill: { type: 'gradient', stops: [{ position: 0 }] } },
      /fill.stops\[0\].color/,
    ],
    [
      {
        fill: {
          type: 'gradient',
          stops: [{ position: 0, color: { tint: 3 } }],
        },
      },
      /fill.stops\[0\].color.tint/,
    ],
  ])('%j', (input, message) => {
    expect(() => applyStyle(BASE, input as never)).toThrow(XcellError);
    expect(() => validateStyleInput(input as never)).toThrow(message);
  });

  it('accepts the edges of every range', () => {
    expect(() =>
      validateStyleInput({
        numberFormat: 'x'.repeat(255),
        font: {
          size: 409,
          family: 14,
          charset: 255,
          name: 'x'.repeat(31),
          color: { theme: 0, tint: -1 },
        },
        alignment: {
          textRotation: 255,
          indent: 250,
          relativeIndent: -15,
          readingOrder: 2,
        },
        fill: {
          type: 'gradient',
          gradient: 'linear',
          degree: 400,
          left: 0,
          right: 1,
          top: 0,
          bottom: 1,
          stops: [
            { position: 0, color: { rgb: 'FFFF0000' } },
            { position: 1, color: { rgb: 'FF0000FF' } },
          ],
        },
        border: { left: undefined, right: { style: 'thin' } },
        protection: { locked: false },
      }),
    ).not.toThrow();
    expect(() =>
      validateStyleInput({ alignment: { textRotation: 180 } }),
    ).not.toThrow();
    expect(() => validateStyleInput({ font: { size: 1 } })).not.toThrow();
  });
});

describe('rich text runs get the same font checks as cells', () => {
  it.each([
    [{ color: { rgb: 'red' } }, /invalid color/],
    [{ family: 999 }, /font.family/],
    [{ size: -1 }, /font.size/],
    [{ underline: 'wavy' }, /font.underline/],
  ])('refuses %j', (font, message) => {
    expect(() =>
      toCellValue({
        kind: 'richText',
        runs: [{ text: 'a' }, { text: 'b', font: font as never }],
      }),
    ).toThrow(message);
  });

  it('normalizes run colors and keeps already-valid values as the same object', () => {
    const value = toCellValue({
      kind: 'richText',
      runs: [{ text: 'a', font: { color: { rgb: '#c00000' } } }],
    });
    expect(value).toEqual({
      kind: 'richText',
      runs: [{ text: 'a', font: { color: { rgb: 'FFC00000' } } }],
    });
    const valid: CellValue = {
      kind: 'richText',
      runs: [{ text: 'a', font: { bold: true, color: { rgb: 'FFC00000' } } }],
    };
    const kept = toCellValue(valid);
    expect(kept).toEqual(valid);
    expect(toCellValue(kept)).toBe(kept);
  });

  it('refuses a hole in a list, which `map` walks past', () => {
    const runs = [{ text: 'a' }];
    runs[2] = { text: 'b' };
    expect(() => toCellValue({ kind: 'richText', runs })).toThrow(
      'rich text run 1 needs text',
    );
    // One at the end is a hole too.
    const short = [{ text: 'a' }];
    short.length = 2;
    expect(() => toCellValue({ kind: 'richText', runs: short })).toThrow(
      'rich text run 1 needs text',
    );
    expect(() =>
      toCellValue({ kind: 'formula', formula: '1', result: null as never }),
    ).toThrow('not a cell value');
    const windows = [{ activeTab: 0 }];
    windows[2] = { activeTab: 0 };
    expect(() => checkWorkbookViews(windows, [])).toThrow(
      'a workbook view must be an object: view 1',
    );
    const views = [{ workbookView: 0 }];
    views[2] = { workbookView: 1 };
    expect(() => checkSheetViews(views, [], 2)).toThrow(
      'a sheet view must be an object',
    );
    expect(() => checkSheetViews([null as never], [], 1)).toThrow(XcellError);
  });

  it('refuses malformed value objects', () => {
    expect(() => toCellValue({ kind: 'richText', runs: [] })).toThrow(
      /at least one run/,
    );
    expect(() =>
      toCellValue({ kind: 'richText', runs: [{ text: 1 as never }] }),
    ).toThrow(/run 0 needs text/);
    expect(() =>
      toCellValue({ kind: 'richText', runs: [{ text: 'x'.repeat(32_768) }] }),
    ).toThrow(/32767/);
    expect(() => toCellValue({ kind: 'string', value: 1 as never })).toThrow(
      /needs text/,
    );
    expect(() =>
      toCellValue({ kind: 'string', value: 'x'.repeat(32_768) }),
    ).toThrow(/32767/);
    expect(() =>
      toCellValue({ kind: 'boolean', value: 'yes' as never }),
    ).toThrow(/true or false/);
    expect(() => toCellValue({ kind: 'number', value: '1' as never })).toThrow(
      /cannot be stored/,
    );
    expect(() => toCellValue({ kind: 'formula', formula: 1 as never })).toThrow(
      /formula text/,
    );
    expect(() =>
      toCellValue({
        kind: 'formula',
        formula: 'A1',
        result: { kind: 'formula', formula: 'B1' } as never,
      }),
    ).toThrow(/cannot be another formula/);
    expect(() =>
      toCellValue({
        kind: 'formula',
        formula: 'A1',
        result: { kind: 'error', code: '#NOPE' },
      }),
    ).toThrow(/unknown error/);
  });

  it('normalizes a formula result and keeps a valid one as the same object', () => {
    const valid: CellValue = {
      kind: 'formula',
      formula: 'A1',
      result: { kind: 'number', value: 1 },
    };
    const kept = toCellValue(valid);
    expect(kept).toEqual(valid);
    expect(toCellValue(kept)).toBe(kept);
    expect(
      toCellValue({
        kind: 'formula',
        formula: 'A1',
        result: {
          kind: 'richText',
          runs: [{ text: 'a', font: { color: { rgb: '00ff00' } } }],
        },
      }),
    ).toMatchObject({
      result: { runs: [{ font: { color: { rgb: 'FF00FF00' } } }] },
    });
  });
});

describe('text and markup that no file can hold', () => {
  it('refuses half a surrogate pair when it is set, not when it is written', () => {
    for (const input of [
      'a\uD800b',
      '\uDC00',
      { kind: 'string', value: '\uD83D' },
      { kind: 'richText', runs: [{ text: 'a' }, { text: '\uD83D' }] },
      { kind: 'formula', formula: '"\uD83D"' },
      {
        kind: 'formula',
        formula: '1',
        result: { kind: 'string', value: '\uD83D' },
      },
    ] as const)
      expect(() => toCellValue(input)).toThrow('half of a surrogate pair');
    expect(toCellValue('😀\u0000')).toEqual({
      kind: 'string',
      value: '😀\u0000',
    });
  });

  it('takes unread markup only as whole elements', () => {
    const extra = '<extLst><ext uri="{A}"/></extLst>';
    expect(applyStyle(BASE, { font: { extra } }).font.extra).toBe(extra);
    expect(applyStyle(BASE, { border: { extra } }).border.extra).toBe(extra);
    for (const given of ['</font><evil/><font>', '<b/', 'x', 5 as never])
      for (const input of [
        { font: { extra: given } },
        { border: { extra: given } },
      ])
        expect(() => applyStyle(BASE, input)).toThrow('whole XML elements');
  });
});
