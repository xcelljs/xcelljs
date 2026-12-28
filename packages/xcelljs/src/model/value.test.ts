import type { CellValue } from './value';

import { describe, expect, it } from 'vitest';

import { EMPTY, ERROR_CODES, frozenValue, valueToText } from './value';

const date = (hour = 0) => ({
  year: 2024,
  month: 3,
  day: 5,
  hour,
  minute: 0,
  second: 0,
  millisecond: 0,
});

describe('cell values', () => {
  it.each<[CellValue, string]>([
    [EMPTY, ''],
    [{ kind: 'string', value: 'hello' }, 'hello'],
    [{ kind: 'string', value: '' }, ''],
    [
      {
        kind: 'richText',
        runs: [{ text: 'bold', font: { bold: true } }, { text: ' plain' }],
      },
      'bold plain',
    ],
    [{ kind: 'richText', runs: [] }, ''],
    [{ kind: 'number', value: 1.5 }, '1.5'],
    [{ kind: 'number', value: -0.000_001 }, '-0.000001'],
    [{ kind: 'boolean', value: true }, 'TRUE'],
    [{ kind: 'boolean', value: false }, 'FALSE'],
    [{ kind: 'error', code: '#DIV/0!' }, '#DIV/0!'],
    [{ kind: 'error', code: '#FUTURE!' }, '#FUTURE!'],
    [{ kind: 'date', value: date() }, '2024-03-05'],
    [{ kind: 'date', value: date(14) }, '2024-03-05T14:00:00'],
    [
      {
        kind: 'formula',
        formula: 'A1*2',
        result: { kind: 'number', value: 42 },
      },
      '42',
    ],
    [
      {
        kind: 'formula',
        formula: 'A1&"!"',
        result: { kind: 'string', value: 'hi!' },
      },
      'hi!',
    ],
    [{ kind: 'formula', formula: 'NOW()' }, ''],
    [{ kind: 'formula', formula: '', shared: { index: 0 } }, ''],
  ])('%j reads as %j', (value, text) => {
    expect(valueToText(value)).toBe(text);
  });

  it('freezes the shared empty value', () => {
    expect(EMPTY).toEqual({ kind: 'empty' });
    expect(Object.isFrozen(EMPTY)).toBe(true);
  });

  it('knows the error codes Excel writes', () => {
    expect(ERROR_CODES).toContain('#N/A');
    expect(ERROR_CODES).toContain('#SPILL!');
    expect(new Set(ERROR_CODES).size).toBe(ERROR_CODES.length);
    expect(ERROR_CODES.every((code) => code.startsWith('#'))).toBe(true);
  });
});

describe('frozenValue', () => {
  it('freezes every kind all the way down, and gives the same object', () => {
    const date = { year: 2026, month: 1, day: 2 };
    const time = { hour: 0, minute: 0, second: 0, millisecond: 0 };
    const values: CellValue[] = [
      { kind: 'empty' },
      { kind: 'string', value: 'a' },
      { kind: 'number', value: 1 },
      { kind: 'boolean', value: true },
      { kind: 'error', code: '#N/A' },
      { kind: 'date', value: { ...date, ...time } },
      {
        kind: 'richText',
        runs: [{ text: 'a', font: { color: { theme: 1 } } }],
      },
      { kind: 'formula', formula: 'A1', result: { kind: 'number', value: 1 } },
    ];
    const frozen = (value: unknown): boolean =>
      typeof value !== 'object' ||
      value === null ||
      (Object.isFrozen(value) && Object.values(value).every(frozen));
    for (const value of values) {
      expect(frozenValue(value)).toBe(value);
      expect(frozen(value), value.kind).toBe(true);
    }
  });
});
