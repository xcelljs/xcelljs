import { describe, expect, it } from 'vitest';

import { decodeXstring, encodeXstring } from './xstring';

describe('ST_Xstring escaping', () => {
  it.each([
    ['plain', 'plain'],
    ['', ''],
    ['a\u0001b', 'a_x0001_b'],
    ['\u0000', '_x0000_'],
    ['\u0008\u000B\u000C', '_x0008__x000B__x000C_'],
    ['\u000E\u001F', '_x000E__x001F_'],
    ['￾￿', '_xFFFE__xFFFF_'],
    ['tab\tand\nnewline\r', 'tab\tand\nnewline\r'],
    ['한글 �', '한글 �'],
    ['_x0041_', '_x005F_x0041_'],
    ['a_x00e9_b', 'a_x005F_x00e9_b'],
    ['_x005F_', '_x005F_x005F_'],
    ['_x00_ is not an escape', '_x00_ is not an escape'],
    ['_xGGGG_', '_xGGGG_'],
  ])('%j round-trips as %j', (text, encoded) => {
    expect(encodeXstring(text)).toBe(encoded);
    expect(decodeXstring(encoded)).toBe(text);
  });

  it('decodes hex digits in either case', () => {
    expect(decodeXstring('a_x000a_b_x000D_')).toBe('a\nb\r');
    expect(decodeXstring('_x00E9__x00e9_')).toBe('éé');
  });

  it('leaves text without escapes untouched', () => {
    expect(decodeXstring('no escapes _ here x')).toBe('no escapes _ here x');
    expect(decodeXstring('_x12')).toBe('_x12');
  });
});
