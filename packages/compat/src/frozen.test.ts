import { describe, expect, it } from 'vitest';

import { deepFreeze } from './frozen';

describe('what compat hands back frozen', () => {
  it('freezes the whole of it, not just the outside', () => {
    const frozen = deepFreeze({
      texts: [{ text: 'x', font: { bold: true } }],
      count: 1,
    });
    const loose = frozen as unknown as {
      texts: { text: string; font: { bold: boolean } }[];
      count: number;
    };
    expect(() => {
      loose.count = 2;
    }).toThrow(TypeError);
    expect(() => {
      loose.texts[0]!.text = 'other';
    }).toThrow(TypeError);
    expect(() => {
      loose.texts[0]!.font.bold = false;
    }).toThrow(TypeError);
    expect(() =>
      loose.texts.push({ text: 'y', font: { bold: false } }),
    ).toThrow(TypeError);
  });

  it('gives back what it was given, whatever that is', () => {
    expect(deepFreeze('x')).toBe('x');
    expect(deepFreeze(null)).toBeNull();
    expect(deepFreeze(undefined)).toBeUndefined();
  });
});
