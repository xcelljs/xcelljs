/**
 * Built-in number formats (ECMA-376 Part 1, 18.8.30). IDs below 164 that a
 * file uses without declaring them refer to this table.
 */
export const BUILTIN_NUMBER_FORMATS: ReadonlyMap<number, string> = new Map([
  [0, 'General'],
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00;(#,##0.00)'],
  [40, '#,##0.00;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
]);

/** First ID available for formats a workbook defines itself. */
export const FIRST_CUSTOM_NUMBER_FORMAT_ID = 164;

/** `14`: Excel's short date. Locale-dependent display; what Excel applies when you type a date. */
export const DATE_FORMAT_ID = 14;
/** `22`: short date with time. */
export const DATE_TIME_FORMAT_ID = 22;

/**
 * Built-in IDs that display dates or times. 27–36 and 50–58 are the
 * locale-specific date formats Excel uses in East Asian locales (Korean,
 * Japanese, Chinese), which have no fixed code in the standard.
 */
const BUILTIN_DATE_IDS = new Set([
  14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
  45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58,
]);

export function isBuiltinDateFormatId(id: number): boolean {
  return BUILTIN_DATE_IDS.has(id);
}

/**
 * Whether a format code displays a date or time. Literal text (`"..."`, `\x`),
 * padding (`_x`, `*x`) and bracketed blocks (`[Red]`, `[$-412]`, `[>=100]`) are
 * ignored, except the elapsed-time blocks `[h]`, `[mm]`, `[ss]`.
 */
export function isDateFormatCode(code: string): boolean {
  let stripped = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      i = end === -1 ? code.length : end;
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      i++;
    } else if (ch === '[') {
      const end = code.indexOf(']', i + 1);
      const block = code.slice(i + 1, end === -1 ? code.length : end);
      if (/^(h+|m+|s+)$/i.test(block)) stripped += block;
      i = end === -1 ? code.length : end;
    } else if (ch === ';') {
      // Only the first section decides; later sections are for negatives, zero and text.
      break;
    } else {
      stripped += ch;
    }
  }
  return /[dmyhs]/i.test(stripped);
}
