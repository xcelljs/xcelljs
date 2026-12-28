import { describe, expect, it } from 'vitest';

import { csvField, csvText, isCsvText } from './format';

const plain = { delimiter: ',' };

describe('CSV fields', () => {
  it('quotes only what has to be quoted', () => {
    expect(csvField('abc', plain)).toBe('abc');
    expect(csvField('', plain)).toBe('');
    expect(csvField(' a ', plain)).toBe(' a ');
    expect(csvField('a,b', plain)).toBe('"a,b"');
    expect(csvField('a"b', plain)).toBe('"a""b"');
    expect(csvField('a\nb', plain)).toBe('"a\nb"');
    expect(csvField('a\rb', plain)).toBe('"a\rb"');
    // The delimiter in use is what counts, not the comma.
    expect(csvField('a,b', { delimiter: ';' })).toBe('a,b');
    expect(csvField('a;b', { delimiter: ';' })).toBe('"a;b"');
  });

  it('can put a quote before what Excel would calculate', () => {
    // Excel 16.115 opened a CSV holding `=1+1` and showed 2 (2026-11-25).
    const guarded = { delimiter: ',', escapeFormulas: true };
    expect(csvField('=1+1', guarded)).toBe("'=1+1");
    expect(csvField('+1', guarded)).toBe("'+1");
    expect(csvField('-1', guarded)).toBe("'-1");
    expect(csvField('@SUM(A1)', guarded)).toBe("'@SUM(A1)");
    expect(csvField('a=1', guarded)).toBe('a=1');
    // Excel 16.118 calculated these too (2026-12-23).
    for (const text of ['\uFF1D1+1', '\uFF0B1', '\uFF0D1', '\uFF20A()', '\0=1'])
      expect(csvField(text, guarded)).toBe(`'${text}`);
    // At the start of a file this is the mark, and `=1+1` the field.
    expect(csvField('\uFEFF=1+1', guarded)).toBe("'\uFEFF=1+1");
    // And left these as text.
    for (const text of [' =1+1', '\u200B=1+1', '\u3000=1+1', '{=1+1}'])
      expect(csvField(text, guarded)).toBe(text);
    // The quote counts: a field may be as long as a cell, and no longer.
    const long = (length: number) => '=' + 'a'.repeat(length - 1);
    expect(csvField(long(32_766), guarded)).toHaveLength(32_767);
    expect(() => csvField(long(32_767), guarded)).toThrow(
      "the CSV field is 32768 characters with the ' before it; Excel allows 32767",
    );
    expect(csvField(long(32_767), plain)).toHaveLength(32_767);
    // Off by default: the field is what the workbook held.
    expect(csvField('=1+1', plain)).toBe('=1+1');
  });
});

describe('isCsvText', () => {
  it('is true only for what a quote could be meant as', () => {
    expect(isCsvText({ kind: 'string', value: 'a' })).toBe(true);
    expect(isCsvText({ kind: 'richText', runs: [{ text: 'a' }] })).toBe(true);
    // What a file calls an error is any text at all.
    expect(isCsvText({ kind: 'error', code: '=1+1' })).toBe(true);
    expect(isCsvText({ kind: 'number', value: -3 })).toBe(false);
    expect(isCsvText({ kind: 'boolean', value: true })).toBe(false);
    expect(isCsvText({ kind: 'empty' })).toBe(false);
    // A formula follows its cached result, and has none to follow without.
    expect(
      isCsvText({
        kind: 'formula',
        formula: 'A1',
        result: { kind: 'string', value: '=x' },
      }),
    ).toBe(true);
    expect(
      isCsvText({
        kind: 'formula',
        formula: 'A1',
        result: { kind: 'number', value: 1 },
      }),
    ).toBe(false);
    expect(isCsvText({ kind: 'formula', formula: 'A1' })).toBe(false);
  });
});

describe('csvText', () => {
  it('writes a value as the file holds it', () => {
    expect(csvText({ kind: 'empty' })).toBe('');
    expect(csvText({ kind: 'string', value: 'a' })).toBe('a');
    expect(csvText({ kind: 'number', value: 1.5 })).toBe('1.5');
    expect(csvText({ kind: 'boolean', value: true })).toBe('TRUE');
    expect(csvText({ kind: 'error', code: '#REF!' })).toBe('#REF!');
    expect(
      csvText({
        kind: 'richText',
        runs: [{ text: 'a' }, { text: 'b', font: { bold: true } }],
      }),
    ).toBe('ab');
  });

  it('writes a date the way Excel reads one back', () => {
    // Excel 16.115 read `2026-11-25 13:45:00` as a date and
    // `2026-11-25T13:45:00` as text (ko_KR, 2026-11-25).
    const day = {
      year: 2026,
      month: 11,
      day: 25,
      hour: 0,
      minute: 0,
      second: 0,
      millisecond: 0,
    };
    expect(csvText({ kind: 'date', value: day })).toBe('2026-11-25');
    expect(
      csvText({ kind: 'date', value: { ...day, hour: 13, minute: 45 } }),
    ).toBe('2026-11-25 13:45:00');
  });

  it('writes a formula as its cached result, and nothing without one', () => {
    expect(
      csvText({
        kind: 'formula',
        formula: '1+1',
        result: { kind: 'number', value: 2 },
      }),
    ).toBe('2');
    expect(csvText({ kind: 'formula', formula: '1+1' })).toBe('');
  });
});
