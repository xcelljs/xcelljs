import { describe, expect, it } from 'vitest';

import {
  DEFAULT_DIGIT_WIDTH,
  EMU_PER_PIXEL,
  FALLBACK_COLUMN_WIDTH,
  MAX_COLUMN_CHARACTERS,
  characterWidth,
  columnCharacters,
  columnPixels,
  maxColumnWidth,
  widthOfPixels,
} from './units';

/**
 * What Excel 16.115 drew for a stored width, read back on 2026-11-24 with
 * AppleScript: `width of column` (points, which this screen draws one to the
 * pixel) and `column width` (the characters its own box shows, to two
 * decimals). Each table is one default font, whose digit width these numbers
 * pin down: Calibri 11 and Arial 10 both measured 6 pixels, Calibri 14
 * measured 7, Calibri 16, 18, 22, 26 and 30 measured 8, 9, 11, 13 and 15, and
 * Calibri 72 measured 36.
 */
const MEASURED: { digitWidth: number; rows: [number, number, number][] }[] = [
  {
    // Calibri 11 and Arial 10 gave the same numbers.
    digitWidth: 6,
    rows: [
      [0, 0, 0],
      [0.5, 3, 0.27],
      [0.7109375, 4, 0.36],
      [1, 6, 0.55],
      [1.7109375, 10, 0.91],
      [8.7109375, 52, 7.83],
      [9.140625, 55, 8.33],
      [10, 60, 9.17],
      [10.7109375, 64, 9.83],
      [12, 72, 11.17],
      [12.7109375, 76, 11.83],
      [74.7109375, 448, 73.83],
      [75, 450, 74.17],
      [255, 1530, 254.17],
      // Widths this module wrote for 0.5, 1, 8, 12, 12.5 and 40 characters.
      [0.9140625, 5, 0.45],
      [1.83203125, 11, 1],
      [8.83203125, 53, 8],
      [12.83203125, 77, 12],
      [13.33203125, 80, 12.5],
      [40.83203125, 245, 40],
    ],
  },
  {
    // Calibri 14.
    digitWidth: 7,
    rows: [
      [1, 7, 0.58],
      [10, 70, 9.29],
      [100, 700, 99.29],
    ],
  },
  // Calibri 16, 18, 22, 26 and 30: the font sizes that pin the padding down.
  {
    digitWidth: 8,
    rows: [
      [1, 8, 0.62],
      [10, 80, 9.38],
      [100, 800, 99.38],
    ],
  },
  {
    digitWidth: 9,
    rows: [
      [1, 9, 0.56],
      [10, 90, 9.22],
      [100, 900, 99.22],
    ],
  },
  {
    digitWidth: 11,
    rows: [
      [1, 11, 0.61],
      [10, 110, 9.36],
      [100, 1100, 99.36],
    ],
  },
  {
    digitWidth: 10,
    rows: [
      [1, 10, 0.59],
      [10, 100, 9.3],
      [100, 1000, 99.3],
    ],
  },
  {
    digitWidth: 13,
    rows: [
      [1, 13, 0.59],
      [10, 130, 9.31],
      [100, 1300, 99.31],
    ],
  },
  {
    digitWidth: 15,
    rows: [
      [1, 15, 0.63],
      [10, 150, 9.4],
      [100, 1500, 99.4],
    ],
  },
  {
    // Calibri 72: the padding grows with the font, to 19 pixels.
    digitWidth: 36,
    rows: [
      [0, 0, 0],
      [0.5, 18, 0.33],
      [0.7109375, 26, 0.47],
      [1, 36, 0.65],
      [1.7109375, 62, 1.19],
      [8.7109375, 314, 8.19],
      [9.140625, 329, 8.61],
      [10, 360, 9.47],
      [10.7109375, 386, 10.19],
      [12, 432, 11.47],
      [12.7109375, 458, 12.19],
      [74.7109375, 2690, 74.19],
      [75, 2700, 74.47],
      [255, 9180, 254.47],
      // Widths this module wrote for 0.5, 1, 8, 12, 12.5 and 40 characters.
      [0.76171875, 27, 0.49],
      [1.52734375, 55, 1],
      [8.52734375, 307, 8],
      [12.52734375, 451, 12],
      [13.02734375, 469, 12.5],
      [40.52734375, 1459, 40],
    ],
  },
];

const round2 = (value: number) => Math.round(value * 100) / 100;

describe('units', () => {
  it('is DrawingML’s own pixel', () => {
    expect(EMU_PER_PIXEL * 96).toBe(914400);
  });

  it('draws a column as Excel drew it', () => {
    for (const { digitWidth, rows } of MEASURED)
      for (const [width, pixels] of rows)
        expect([digitWidth, width, columnPixels(width, digitWidth)]).toEqual([
          digitWidth,
          width,
          pixels,
        ]);
  });

  it('counts the characters Excel’s own box showed', () => {
    for (const { digitWidth, rows } of MEASURED)
      for (const [width, , characters] of rows)
        expect([
          digitWidth,
          width,
          round2(columnCharacters(width, digitWidth)),
        ]).toEqual([digitWidth, width, characters]);
  });

  it('writes the width a number of characters asks for', () => {
    for (const digitWidth of [6, 7, 36])
      for (const characters of [0, 1, 2, 8, 12, 50, 100, 254])
        expect([
          digitWidth,
          characters,
          round2(
            columnCharacters(
              characterWidth(characters, digitWidth),
              digitWidth,
            ),
          ),
        ]).toEqual([digitWidth, characters, characters]);
    // A count that is not a whole number of pixels comes back as the pixels
    // Excel draws, never more than one of them away.
    for (const digitWidth of [6, 7, 36])
      for (const characters of [0.25, 0.5, 1.5, 12.5, 99.9]) {
        const back = columnCharacters(
          characterWidth(characters, digitWidth),
          digitWidth,
        );
        expect(Math.abs(back - characters)).toBeLessThan(1 / digitWidth);
      }
  });

  it('writes the widths Excel read back as those characters', () => {
    // Written by this module, then opened in Excel 16.115 (2026-11-24): the
    // tables above hold what its own box showed for each of them.
    const asked = [0.5, 1, 8, 12, 12.5, 40];
    expect(asked.map((c) => characterWidth(c, 6))).toEqual([
      0.9140625, 1.83203125, 8.83203125, 12.83203125, 13.33203125, 40.83203125,
    ]);
    expect(asked.map((c) => characterWidth(c, 36))).toEqual([
      0.76171875, 1.52734375, 8.52734375, 12.52734375, 13.02734375, 40.52734375,
    ]);
  });

  it('writes the stored width ECMA-376 works its example with', () => {
    // 8 characters of a 7-pixel digit: 8 * 7 + 5 pixels of padding.
    expect(characterWidth(8, DEFAULT_DIGIT_WIDTH)).toBe(8.7109375);
    expect(columnPixels(8.7109375, DEFAULT_DIGIT_WIDTH)).toBe(61);
    // The column Excel starts a sheet with: 64 pixels, 8.43 characters.
    expect(FALLBACK_COLUMN_WIDTH).toBe(9.140625);
    expect(columnPixels(FALLBACK_COLUMN_WIDTH, DEFAULT_DIGIT_WIDTH)).toBe(64);
    expect(round2(columnCharacters(FALLBACK_COLUMN_WIDTH, 7))).toBe(8.43);
    // The same file on this Mac's narrower digit.
    expect(round2(columnCharacters(FALLBACK_COLUMN_WIDTH, 6))).toBe(8.33);
  });

  it('is the width Excel for Windows defaults a column to, not this Mac’s', () => {
    // Excel 16.115 on macOS defaults a column to a flat 8 characters at every
    // digit width measured, where Windows defaults to 64 pixels — 8.43
    // characters at a 7-pixel digit — so the fallback is wider than this
    // Excel's own column: 55 pixels against 53 at digit width 6, and the
    // [9.140625, 329, 8.61] row above against 307 at 36.
    const macDefault: [number, number][] = [
      [6, 53],
      [7, 61],
      [8, 69],
      [9, 79],
      [10, 87],
      [11, 95],
      [13, 113],
      [15, 129],
      [36, 307],
    ];
    for (const [digitWidth, pixels] of macDefault)
      expect([
        digitWidth,
        columnPixels(characterWidth(8, digitWidth), digitWidth),
      ]).toEqual([digitWidth, pixels]);
    expect(columnPixels(FALLBACK_COLUMN_WIDTH, 6)).toBe(55);
    expect(columnPixels(FALLBACK_COLUMN_WIDTH, 36)).toBe(329);
  });

  it('snaps a width to the pixels a column is drawn in', () => {
    // 12.5 characters is not a whole number of pixels, so Excel reads back
    // what it drew: 12 * 7 + 5 = 92.5 pixels, drawn as 92.
    const width = characterWidth(12.5, DEFAULT_DIGIT_WIDTH);
    expect(columnPixels(width, DEFAULT_DIGIT_WIDTH)).toBe(92);
    expect(round2(columnCharacters(width, DEFAULT_DIGIT_WIDTH))).toBe(12.43);
  });

  it('caps the characters, not the width they are stored as', () => {
    // Excel 16.115 set a column of its own to 255 characters and drew it 1535
    // pixels wide at a digit width of 6 (2026-11-25) — a stored width over
    // the 255 its box stops at — and opened a file holding 300 unrepaired.
    expect(columnPixels(maxColumnWidth(6), 6)).toBe(1535);
    expect(maxColumnWidth(6)).toBe(255.83203125);
    expect(maxColumnWidth(DEFAULT_DIGIT_WIDTH)).toBe(255.7109375);
    expect(columnCharacters(maxColumnWidth(6), 6)).toBe(MAX_COLUMN_CHARACTERS);
  });

  it('measures a width in pixels back', () => {
    expect(widthOfPixels(64, 7)).toBe(9.140625);
    expect(widthOfPixels(0, 7)).toBe(0);
  });
});
