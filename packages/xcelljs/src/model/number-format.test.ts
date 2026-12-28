import { describe, expect, it } from 'vitest';

import {
  BUILTIN_NUMBER_FORMATS,
  DATE_FORMAT_ID,
  DATE_TIME_FORMAT_ID,
  FIRST_CUSTOM_NUMBER_FORMAT_ID,
  isBuiltinDateFormatId,
  isDateFormatCode,
} from './number-format';

describe('number formats', () => {
  it.each([
    ['yyyy-mm-dd', true],
    ['h:mm AM/PM', true],
    ['[h]:mm:ss', true],
    ['[mm]:ss', true],
    ['[SS]', true],
    ['[$-412]yyyy"년" m"월" d"일"', true],
    ['[$-F800]dddd, mmmm dd, yyyy', true],
    ['dd/mm/yyyy;@', true],
    ['"Date: "yyyy', true],
    ['General', false],
    ['0.00', false],
    ['#,##0.00_);[Red](#,##0.00)', false],
    ['0.00 "days"', false],
    ['"Date:" @', false],
    ['\\d0', false],
    ['0\\', false],
    ['_d0', false],
    ['*d0', false],
    ['0.00E+00', false],
    ['[Red]0', false],
    ['[>=100]0;0', false],
    ['[$€-2]#,##0', false],
    ['[hh', true], // an unclosed bracket runs to the end of the code
    ['[Red', false],
    ['0"unclosed d', false], // an unclosed quote runs to the end of the code
    ['0;dd', false], // only the first section decides
    ['', false],
  ])('%j is a date format: %s', (code, expected) => {
    expect(isDateFormatCode(code)).toBe(expected);
  });

  it('knows the built-in date IDs, including East Asian locale ones', () => {
    expect(
      [14, 22, 27, 36, 45, 46, 47, 50, 58].every(isBuiltinDateFormatId),
    ).toBe(true);
    expect(
      [0, 1, 9, 13, 23, 26, 37, 44, 48, 49, 59, 164].some(
        isBuiltinDateFormatId,
      ),
    ).toBe(false);
  });

  it('agrees with the built-in table about which codes are dates', () => {
    for (const [id, code] of BUILTIN_NUMBER_FORMATS) {
      expect(isDateFormatCode(code)).toBe(isBuiltinDateFormatId(id));
    }
  });

  it('exposes the well-known IDs', () => {
    expect(BUILTIN_NUMBER_FORMATS.get(0)).toBe('General');
    expect(BUILTIN_NUMBER_FORMATS.get(DATE_FORMAT_ID)).toBe('mm-dd-yy');
    expect(BUILTIN_NUMBER_FORMATS.get(DATE_TIME_FORMAT_ID)).toBe('m/d/yy h:mm');
    expect(FIRST_CUSTOM_NUMBER_FORMAT_ID).toBe(164);
    expect(
      [...BUILTIN_NUMBER_FORMATS.keys()].every(
        (id) => id < FIRST_CUSTOM_NUMBER_FORMAT_ID,
      ),
    ).toBe(true);
  });
});
