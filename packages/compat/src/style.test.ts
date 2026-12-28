import { describe, expect, it } from 'vitest';

import {
  fromCoreAlignment,
  fromCoreBorder,
  fromCoreFill,
  replacedProtection,
  toCoreAlignment,
  toCoreBorder,
  toCoreFill,
  toCoreProtection,
} from './style';

describe('alignment', () => {
  it('spells the middle, the reading order and stacked text as ExcelJS does', () => {
    // ExcelJS 4.4.0 reads these back as `middle`, `rtl` and `vertical`
    // (2026-11-26); the file holds `center`, `2` and `255`.
    expect(
      toCoreAlignment({
        vertical: 'middle',
        readingOrder: 'rtl',
        textRotation: 'vertical',
        horizontal: 'center',
        wrapText: true,
      }),
    ).toEqual({
      vertical: 'center',
      readingOrder: 2,
      textRotation: 255,
      horizontal: 'center',
      wrapText: true,
    });
    expect(
      toCoreAlignment({
        vertical: 'top',
        readingOrder: 'ltr',
        textRotation: 45,
      }),
    ).toEqual({ vertical: 'top', readingOrder: 1, textRotation: 45 });
    expect(toCoreAlignment({})).toEqual({
      vertical: undefined,
      readingOrder: undefined,
      textRotation: undefined,
    });
    expect(
      fromCoreAlignment({
        vertical: 'center',
        readingOrder: 2,
        textRotation: 255,
        horizontal: 'left',
      }),
    ).toEqual({
      vertical: 'middle',
      readingOrder: 'rtl',
      textRotation: 'vertical',
      horizontal: 'left',
    });
    expect(
      fromCoreAlignment({ vertical: 'top', readingOrder: 1, textRotation: 45 }),
    ).toEqual({ vertical: 'top', readingOrder: 'ltr', textRotation: 45 });
    // What the core keeps and ExcelJS has no place for is left out.
    expect(
      fromCoreAlignment({
        relativeIndent: 1,
        justifyLastLine: true,
        indent: 2,
      }),
    ).toEqual({ indent: 2 });
  });
});

describe('borders', () => {
  it('splits the diagonal’s direction out, as ExcelJS has it', () => {
    expect(
      toCoreBorder({
        top: { style: 'thin', color: { argb: 'FFFF0000' } },
        diagonal: { style: 'dotted', up: true, down: false },
      }),
    ).toEqual({
      top: { style: 'thin', color: { rgb: 'FFFF0000' } },
      left: undefined,
      bottom: undefined,
      right: undefined,
      diagonal: { style: 'dotted' },
      diagonalUp: true,
      diagonalDown: false,
    });
    expect(
      fromCoreBorder({
        top: { style: 'thin', color: { rgb: 'FFFF0000' } },
        diagonal: { style: 'dotted' },
        diagonalUp: true,
        diagonalDown: false,
        left: {},
      }),
    ).toEqual({
      top: { style: 'thin', color: { argb: 'FFFF0000' } },
      diagonal: { style: 'dotted', up: true, down: false },
    });
    // An edge with nothing in it is no edge; a border with none is none.
    expect(
      fromCoreBorder({
        left: {},
        right: {},
        top: {},
        bottom: {},
        diagonal: {},
      }),
    ).toBeUndefined();
    // A diagonal with no direction of its own carries none either way.
    expect(fromCoreBorder({ diagonal: { style: 'thin' } })).toEqual({
      diagonal: { style: 'thin' },
    });
    expect(toCoreBorder({ diagonal: { style: 'thin' } })).toEqual({
      top: undefined,
      left: undefined,
      bottom: undefined,
      right: undefined,
      diagonal: { style: 'thin' },
      diagonalUp: undefined,
      diagonalDown: undefined,
    });
    expect(toCoreBorder({})).toEqual({
      top: undefined,
      left: undefined,
      bottom: undefined,
      right: undefined,
      diagonal: undefined,
      diagonalUp: undefined,
      diagonalDown: undefined,
    });
  });
});

describe('fills', () => {
  it('renames the colours and refuses a gradient', () => {
    expect(
      toCoreFill({
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF00FF00' },
        bgColor: { theme: 1 },
      }),
    ).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { rgb: 'FF00FF00' },
      bgColor: { theme: 1 },
    });
    expect(fromCoreFill({ type: 'pattern' })).toEqual({
      type: 'pattern',
      pattern: 'none',
    });
    // A pattern with only a background colour, both ways.
    expect(
      toCoreFill({
        type: 'pattern',
        pattern: 'gray125',
        bgColor: { theme: 2 },
      }),
    ).toEqual({ type: 'pattern', pattern: 'gray125', bgColor: { theme: 2 } });
    expect(
      fromCoreFill({
        type: 'pattern',
        pattern: 'gray125',
        bgColor: { theme: 2 },
      }),
    ).toEqual({ type: 'pattern', pattern: 'gray125', bgColor: { theme: 2 } });
  });
});

describe('gradient fills', () => {
  const STOPS = [
    { position: 0, color: { argb: 'FFFF0000' } },
    { position: 1, color: { argb: 'FF0000FF' } },
  ];

  it('carries an angled gradient over as the file spells it', () => {
    // ExcelJS says `angle`; the file's word for it is linear, which it
    // spells by saying nothing (4.4.0 measured, 2026-12-02).
    const core = toCoreFill({
      type: 'gradient',
      gradient: 'angle',
      degree: 45,
      stops: STOPS,
    });
    expect(core).toEqual({
      type: 'gradient',
      degree: 45,
      stops: [
        { position: 0, color: { rgb: 'FFFF0000' } },
        { position: 1, color: { rgb: 'FF0000FF' } },
      ],
    });
    expect(fromCoreFill(core)).toEqual({
      type: 'gradient',
      gradient: 'angle',
      degree: 45,
      stops: STOPS,
    });
  });

  it('says nothing of a gradient the file says nothing about', () => {
    // ExcelJS leaves out `gradient` and `degree` both, for a file that
    // only gave the gradient its stops (4.4.0 measured, 2026-12-02).
    const core = toCoreFill({ type: 'gradient', stops: STOPS });
    expect(core).toEqual({
      type: 'gradient',
      stops: [
        { position: 0, color: { rgb: 'FFFF0000' } },
        { position: 1, color: { rgb: 'FF0000FF' } },
      ],
    });
    expect(fromCoreFill(core)).toEqual({ type: 'gradient', stops: STOPS });
  });

  it('turns a path gradient’s center into the file’s four sides', () => {
    const core = toCoreFill({
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.2, top: 0.3, right: 0.8, bottom: 0.9 },
      stops: STOPS,
    });
    expect(core).toEqual({
      type: 'gradient',
      gradient: 'path',
      left: 0.2,
      right: 0.8,
      top: 0.3,
      bottom: 0.9,
      stops: [
        { position: 0, color: { rgb: 'FFFF0000' } },
        { position: 1, color: { rgb: 'FF0000FF' } },
      ],
    });
    expect(fromCoreFill(core)).toEqual({
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.2, top: 0.3, right: 0.8, bottom: 0.9 },
      stops: STOPS,
    });
  });

  it('leaves a side the file defaults to 0 unsaid, and reads it back', () => {
    // ExcelJS reads the far side from the near one where the file is
    // silent, and writes neither where they are 0 (4.4.0 measured).
    const core = toCoreFill({
      type: 'gradient',
      gradient: 'path',
      center: { left: 1, top: 0 },
      stops: [],
    });
    expect(core).toEqual({
      type: 'gradient',
      gradient: 'path',
      left: 1,
      right: 1,
      stops: [],
    });
    expect(fromCoreFill(core)).toEqual({
      type: 'gradient',
      gradient: 'path',
      center: { left: 1, top: 0 },
      stops: [],
    });
  });

  it('reads the near side as 0 where the file names only the far one', () => {
    expect(
      fromCoreFill({
        type: 'gradient',
        gradient: 'path',
        top: 0.5,
        bottom: 0.5,
        stops: [],
      }),
    ).toEqual({
      type: 'gradient',
      gradient: 'path',
      center: { left: 0, top: 0.5 },
      stops: [],
    });
  });

  it('gives a stop that is only an automatic colour no colour', () => {
    // ExcelJS has no automatic colour and hands such a stop back bare;
    // the core keeps what the file said (4.4.0 measured, 2026-12-02).
    expect(
      fromCoreFill({
        type: 'gradient',
        stops: [{ position: 0, color: { auto: true } }],
      }),
    ).toEqual({ type: 'gradient', stops: [{ position: 0 }] });
  });

  it('names what ExcelJS would drop or break on', () => {
    expect(() =>
      toCoreFill({ type: 'gradient', gradient: 'radial' } as never),
    ).toThrow(/must be 'angle' or 'path'/);
    expect(() => toCoreFill({ type: 'gradient' })).toThrow(/needs stops/);
    expect(() =>
      toCoreFill({ type: 'gradient', gradient: 'path', stops: [] }),
    ).toThrow(/needs a center/);
    // ExcelJS writes only what goes with the kind it was told of, and
    // drops the rest without a word (4.4.0 measured, 2026-12-02).
    expect(() =>
      toCoreFill({ type: 'gradient', degree: 45, stops: [] }),
    ).toThrow(/degree needs gradient/);
    expect(() =>
      toCoreFill({
        type: 'gradient',
        gradient: 'path',
        degree: 45,
        center: { left: 0.5, top: 0.5 },
        stops: [],
      }),
    ).toThrow(/degree needs gradient/);
    expect(() =>
      toCoreFill({
        type: 'gradient',
        gradient: 'angle',
        degree: 30,
        center: { left: 0.5, top: 0.5 },
        stops: [],
      }),
    ).toThrow(/center needs gradient/);
    expect(() =>
      toCoreFill({
        type: 'gradient',
        center: { left: 0.5, top: 0.5 },
        stops: [],
      }),
    ).toThrow(/center needs gradient/);
  });
});

describe('what an alignment and a protection may say', () => {
  it('refuses a field neither of them has', () => {
    expect(() => toCoreAlignment({ nope: 1 } as never)).toThrow(
      /does not support `nope` in an alignment/,
    );
    expect(() => toCoreProtection({ nope: 1 } as never)).toThrow(
      /does not support `nope` in a protection/,
    );
    // Nothing given is nothing asked for, as everywhere else.
    expect(toCoreProtection({ locked: undefined } as never)).toEqual({
      locked: undefined,
    });
    expect(toCoreAlignment({ nope: null } as never)).toEqual({
      nope: null,
      readingOrder: undefined,
      textRotation: undefined,
      vertical: undefined,
    });
  });

  it('refuses a reading order and a lock it cannot write', () => {
    expect(() => toCoreAlignment({ readingOrder: 'wrong' } as never)).toThrow(
      /readingOrder must be 'ltr' or 'rtl', not "wrong"/,
    );
    expect(() => toCoreProtection({ locked: 'yes' } as never)).toThrow(
      /locked must be true or false, not yes/,
    );
  });

  it('refuses anything that is no object at all', () => {
    expect(() => toCoreAlignment('middle' as never)).toThrow(
      /an alignment must be an object/,
    );
    expect(() => toCoreProtection('bogus' as never)).toThrow(
      /a protection must be an object/,
    );
    // A patch given nothing leaves nothing behind, as it did.
    expect(replacedProtection(null)).toEqual({
      locked: undefined,
      hidden: undefined,
    });
  });
});
