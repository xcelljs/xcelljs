import { describe, expect, it } from 'vitest';

import { fromCoreValue, isHyperlinkValue, toCoreValue } from './value';

const DATE = new Date(Date.UTC(2026, 10, 26, 13, 45));

describe('ExcelJS values to core values', () => {
  it('maps every shape ExcelJS writes', () => {
    expect(toCoreValue(null)).toEqual({ kind: 'empty' });
    expect(toCoreValue(undefined)).toEqual({ kind: 'empty' });
    expect(toCoreValue(7)).toEqual({ kind: 'number', value: 7 });
    expect(toCoreValue('a')).toEqual({ kind: 'string', value: 'a' });
    expect(toCoreValue(false)).toEqual({ kind: 'boolean', value: false });
    expect(toCoreValue({ error: '#N/A' })).toEqual({
      kind: 'error',
      code: '#N/A',
    });
    // A date is read in UTC, as ExcelJS 4.4.0 converts one (2026-11-26).
    expect(toCoreValue(DATE)).toEqual({
      kind: 'date',
      value: {
        year: 2026,
        month: 11,
        day: 26,
        hour: 13,
        minute: 45,
        second: 0,
        millisecond: 0,
      },
    });
  });

  it('maps rich text with and without run fonts', () => {
    expect(
      toCoreValue({
        richText: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
      }),
    ).toEqual({
      kind: 'richText',
      runs: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
    });
  });

  it('maps a formula with and without a cached result', () => {
    expect(toCoreValue({ formula: 'B1+1', result: 7 })).toEqual({
      kind: 'formula',
      formula: 'B1+1',
      result: { kind: 'number', value: 7 },
    });
    expect(toCoreValue({ formula: 'B1+1' })).toEqual({
      kind: 'formula',
      formula: 'B1+1',
    });
  });

  it('takes the text out of a hyperlink value', () => {
    expect(
      toCoreValue({ text: 'site', hyperlink: 'https://example.com' }),
    ).toEqual({ kind: 'string', value: 'site' });
  });

  it('refuses what it cannot write', () => {
    expect(() =>
      toCoreValue({ formula: 'A1', result: { formula: 'B1' } } as never),
    ).toThrow(/result cannot be another formula/);
    expect(() => toCoreValue({ sharedFormula: 'A1' } as never)).toThrow(
      /does not write this value/,
    );
    expect(() => toCoreValue({ sharedString: 3 } as never)).toThrow(
      /does not write this value/,
    );
  });

  it('writes any other object as its JSON, as ExcelJS does', () => {
    // As ExcelJS 4.4.0 wrote them (2027-01-02).
    const text = (value: unknown) => toCoreValue(value as never);
    const string = (value: string) => ({ kind: 'string', value });
    expect(text({ num: 7 })).toEqual(string('{"num":7}'));
    expect(text([1, 2])).toEqual(string('[1,2]'));
    expect(text({})).toEqual(string('{}'));
    expect(text({ text: 'a' })).toEqual(string('{"text":"a"}'));
    expect(text({ toJSON: () => 'z' })).toEqual(string('"z"'));
    expect(text({ ok: 1, error: null })).toEqual(
      string('{"ok":1,"error":null}'),
    );
    expect(text(new String('a'))).toEqual(string('a'));
  });

  it('refuses an object that has no JSON, or is part of a value', () => {
    const ring: Record<string, unknown> = {};
    ring['self'] = ring;
    for (const value of [ring, { a: 1n }, 1n, () => 1, Symbol('a')])
      expect(() => toCoreValue(value as never)).toThrow(/no JSON of its own/);
    expect(() =>
      toCoreValue({ formula: 'A1', result: { a: 1 } } as never),
    ).toThrow(/does not write this value: {"a":1}/);
    expect(() =>
      toCoreValue({ text: { a: 1 }, hyperlink: 'https://e.com' } as never),
    ).toThrow(/does not write this value: {"a":1}/);
  });
});

describe('core values to ExcelJS values', () => {
  it('maps every shape back', () => {
    expect(fromCoreValue({ kind: 'empty' })).toBeNull();
    expect(fromCoreValue({ kind: 'number', value: 7 })).toBe(7);
    expect(fromCoreValue({ kind: 'string', value: 'a' })).toBe('a');
    expect(fromCoreValue({ kind: 'boolean', value: true })).toBe(true);
    expect(fromCoreValue({ kind: 'error', code: '#REF!' })).toEqual({
      error: '#REF!',
    });
    expect(fromCoreValue(toCoreValue(DATE))).toEqual(DATE);
    expect(
      fromCoreValue({
        kind: 'richText',
        runs: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
      }),
    ).toEqual({
      richText: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
    });
  });

  it('maps a formula back, result and all', () => {
    expect(
      fromCoreValue({
        kind: 'formula',
        formula: 'B1+1',
        result: { kind: 'number', value: 7 },
      }),
    ).toEqual({ formula: 'B1+1', result: 7 });
    expect(fromCoreValue({ kind: 'formula', formula: 'B1+1' })).toEqual({
      formula: 'B1+1',
    });
    // A result the file holds as nothing is no result at all.
    expect(
      fromCoreValue({
        kind: 'formula',
        formula: 'B1+1',
        result: { kind: 'empty' },
      }),
    ).toEqual({ formula: 'B1+1' });
  });
});

describe('isHyperlinkValue', () => {
  it('is true only for the {text, hyperlink} shape', () => {
    expect(isHyperlinkValue({ text: 'a', hyperlink: 'b' })).toBe(true);
    expect(isHyperlinkValue({ formula: 'A1' })).toBe(false);
    expect(isHyperlinkValue(null)).toBe(false);
    expect(isHyperlinkValue('a')).toBe(false);
    expect(isHyperlinkValue(DATE)).toBe(false);
  });
});
