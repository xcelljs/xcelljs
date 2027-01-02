import { describe, expect, it } from 'vitest';

import { fromCoreColor, fromCoreFont, toCoreColor, toCoreFont } from './font';

describe('colours', () => {
  it('renames the hex form both ways', () => {
    expect(toCoreColor({ argb: 'FF00FF00' })).toEqual({ rgb: 'FF00FF00' });
    // Seven digits are the last six, as Excel shows them.
    expect(toCoreColor({ argb: 'FFC0000' })).toEqual({ rgb: 'FFFC0000' });
    expect(toCoreColor({ argb: '#FF0000' })).toEqual({ rgb: '#FF0000' });
    expect(toCoreColor({ theme: 1, tint: -0.25 })).toEqual({
      theme: 1,
      tint: -0.25,
    });
    expect(fromCoreColor({ rgb: 'FF00FF00' })).toEqual({ argb: 'FF00FF00' });
    expect(fromCoreColor({ indexed: 9 })).toEqual({ indexed: 9 });
    // `auto` is the core's; ExcelJS has no place for it.
    expect(fromCoreColor({ auto: true, theme: 2 })).toEqual({ theme: 2 });
  });
});

describe('fonts', () => {
  it('writes an underline the way each side spells it', () => {
    // ExcelJS 4.4.0 writes `underline: true` for a single underline.
    expect(toCoreFont({ underline: true })).toEqual({ underline: 'single' });
    expect(toCoreFont({ underline: false })).toEqual({ underline: 'none' });
    expect(toCoreFont({ underline: 'double' })).toEqual({
      underline: 'double',
    });
    expect(fromCoreFont({ underline: 'single' })).toEqual({ underline: true });
    expect(fromCoreFont({ underline: 'double' })).toEqual({
      underline: 'double',
    });
  });

  it('carries the rest across untouched', () => {
    const compat = {
      name: 'Calibri',
      size: 12,
      bold: true,
      italic: false,
      strike: true,
      outline: false,
      family: 2,
      charset: 1,
      scheme: 'minor' as const,
      vertAlign: 'superscript' as const,
      color: { argb: 'FF112233' },
    };
    const core = toCoreFont(compat);
    expect(core).toEqual({ ...compat, color: { rgb: 'FF112233' } });
    expect(fromCoreFont(core)).toEqual(compat);
    expect(toCoreFont({})).toEqual({});
    expect(fromCoreFont({})).toEqual({});
  });

  it('leaves out what ExcelJS does not model', () => {
    expect(
      fromCoreFont({
        bold: true,
        shadow: true,
        condense: true,
        extend: true,
        extra: '<x/>',
        vertAlign: 'baseline',
      }),
    ).toEqual({ bold: true });
  });
});
