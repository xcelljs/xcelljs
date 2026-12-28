/**
 * A line with nothing in it a terminal would act on. A workbook may name
 * a sheet with a line end, a control code (U+009B starts a command as ESC
 * does) or a mark that turns the text around; each is spelled out, the
 * way JSON does it.
 */
export function printable(line: string): string {
  return line.replace(
    /[\p{Cc}\u061C\u200E\u200F\u2028-\u202E\u2066-\u2069]/gu,
    (char) => `\\u${char.charCodeAt(0).toString(16).padStart(4, '0')}`,
  );
}
