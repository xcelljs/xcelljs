/**
 * SpreadsheetML string escaping (ECMA-376 Part 1, 22.9.2.19 ST_Xstring).
 * Characters XML cannot carry are written as `_xHHHH_`; a literal `_xHHHH_`
 * in the text is protected by escaping its underscore as `_x005F_`.
 */

const ESCAPE = /_x([0-9A-Fa-f]{4})_/g;

export function decodeXstring(text: string): string {
  if (!text.includes('_x')) return text;
  return text.replace(ESCAPE, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16)),
  );
}

// Control characters other than tab, LF and CR, plus the two non-characters XML forbids.
const NEEDS_ESCAPE = new RegExp(
  // eslint-disable-next-line no-control-regex -- matching control characters is the point
  '_x[0-9A-Fa-f]{4}_|[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uFFFE\\uFFFF]',
  'g',
);

export function encodeXstring(text: string): string {
  return text.replace(NEEDS_ESCAPE, (match) =>
    match.length === 1
      ? `_x${match.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`
      : `_x005F_${match.slice(1)}`,
  );
}
