import { describe, expect, it } from 'vitest';

import { printable } from './printable';

describe('printable', () => {
  it('spells out what a terminal would act on', () => {
    expect(printable('a\u001B[31m\nb\u009B2J\u007F')).toBe(
      'a\\u001b[31m\\u000ab\\u009b2J\\u007f',
    );
    expect(printable('fdp.\u202Excod\u2066')).toBe('fdp.\\u202excod\\u2066');
  });

  it('leaves text alone, a joined emoji too', () => {
    const text = '매출 — "é" 👩\u200D💻 \\';
    expect(printable(text)).toBe(text);
  });

  it('keeps a JSON string the string it was', () => {
    const value = { name: 'a\n\u009B\u202E"' };
    expect(JSON.parse(printable(JSON.stringify(value)))).toEqual(value);
  });
});
