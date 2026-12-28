/**
 * The measurements a spreadsheet mixes, in one place.
 * Drawings are in EMU, row heights in points, and column widths in a
 * unit of their own: multiples of the **maximum digit width** (MDW) of the
 * workbook's default font, in whole device pixels, with the padding Excel
 * leaves around a cell's text folded in.
 *
 * Every function here takes that digit width rather than assuming one: it is
 * not in the file, and it is not a property of the workbook alone — the same
 * file is drawn with a different MDW on a screen of another resolution, so the
 * number of characters Excel shows for a column moves with the reader's device
 * (see {@link DEFAULT_DIGIT_WIDTH}).
 */

/**
 * EMU (English Metric Units) per pixel: DrawingML measures lengths in EMU,
 * 914,400 to the inch, and a pixel is 1/96 inch.
 */
export const EMU_PER_PIXEL = 9525;

/**
 * The maximum digit width of Excel's default font, Calibri 11, in pixels at
 * 96 DPI — the value ECMA-376's own `col@width` text works its example with,
 * and what a Windows screen at 100% gives.
 *
 * It is a default, not a constant of the format. Excel 16.115 on macOS draws
 * the same font at 6 pixels (measured 2026-11-24), so a column whose stored
 * width is 9.140625 reads as 8.43 characters at 96 DPI and as 8.33 there; a
 * workbook whose default font is Calibri 72 measured 36. Set the digit width
 * when you know the font and screen your readers use.
 */
export const DEFAULT_DIGIT_WIDTH = 7;

/**
 * The padding Excel leaves around a column's text, in pixels: a margin on each
 * side and the gridline between columns. ECMA-376 writes this as a fixed 5 —
 * "4 pixels of margin padding (two on each side), plus 1 pixel padding for the
 * gridlines" — but the margins grow with the font: Excel 16.115 measured 5, 5,
 * 5, 7, 7, 7, 9, 9 and 19 pixels at digit widths 6, 7, 8, 9, 10, 11, 13, 15
 * and 36 (2026-11-24). Those nine cover every remainder of a quarter, which is
 * what the simple rules differ on: 8 and 36 rule out `floor + 1`, 9 rules out
 * rounding the quarter, and 10 rules out rounding it to even. Taking the
 * ceiling is the only one of them the measurements leave.
 */
function padding(digitWidth: number): number {
  return 2 * Math.ceil(digitWidth / 4) + 1;
}

/**
 * How wide Excel draws a column whose stored width is `width`, in pixels.
 * This is ECMA-376's own formula for `col@width`, and its rounding is why a
 * width read back from Excel is never quite the one that was written: the
 * drawn width is whole pixels.
 */
export function columnPixels(width: number, digitWidth: number): number {
  return Math.trunc(
    ((256 * width + Math.trunc(128 / digitWidth)) / 256) * digitWidth,
  );
}

/** The stored width that draws a column `pixels` wide, to 1/256 of a digit. */
export function widthOfPixels(pixels: number, digitWidth: number): number {
  return Math.trunc((pixels / digitWidth) * 256) / 256;
}

/**
 * The width Excel's own "Column Width" box shows for a stored width: the
 * number of digits that fit beside the padding. A column narrower than one
 * digit has no room for the padding, and Excel scales it down instead.
 */
export function columnCharacters(width: number, digitWidth: number): number {
  const pixels = columnPixels(width, digitWidth);
  const pad = padding(digitWidth);
  return pixels < digitWidth + pad
    ? pixels / (digitWidth + pad)
    : (pixels - pad) / digitWidth;
}

/** The stored width of a column `characters` digits wide. */
export function characterWidth(characters: number, digitWidth: number): number {
  const pad = padding(digitWidth);
  const pixels =
    characters < 1
      ? characters * (digitWidth + pad)
      : characters * digitWidth + pad;
  return widthOfPixels(pixels, digitWidth);
}

/**
 * Width written for a column given only a style, hidden flag or outline level
 * when the sheet has no `defaultColWidth`: 64 pixels, the width of Excel for
 * Windows' own default column, which at 7 pixels a digit is the
 * 8.43 characters its dialog shows. That figure is the documented one, not
 * measured here.
 *
 * Excel's default column is a platform value, not a formula: Excel 16.115 on
 * macOS draws it a flat 8 characters wide at every digit width measured — 53,
 * 61, 69, 79, 87, 95, 113, 129 and 307 pixels at 6, 7, 8, 9, 10, 11, 13, 15
 * and 36 (2026-11-24) — and 7 pixels is a digit width of both platforms, so
 * no single stored width, and no function of the digit width, matches both.
 * The Windows value is kept, because it is what files in the wild carry. The
 * cost is on a reader who has set a wide digit width: this draws 55 pixels
 * where that Excel's own default column is 53, and 329 where it is 307.
 */
export const FALLBACK_COLUMN_WIDTH = widthOfPixels(64, DEFAULT_DIGIT_WIDTH);

/**
 * Excel's widest column, in characters: the largest number its own "Column
 * Width" box takes.
 *
 * The limit is on that count, not on the number a file stores. The stored
 * width counts the padding in, so the widest column stores more than 255:
 * Excel 16.115 drew a column it had set to 255 characters 1535 pixels wide at
 * a digit width of 6 (2026-11-25), which is a stored width of 255.83, and it
 * opened a file holding a width of 300 without repairing it. So the limit on
 * a stored width is {@link maxColumnWidth}, not this.
 */
export const MAX_COLUMN_CHARACTERS = 255;

/** The stored width of the widest column Excel takes, at a digit width. */
export function maxColumnWidth(digitWidth: number): number {
  return characterWidth(MAX_COLUMN_CHARACTERS, digitWidth);
}
