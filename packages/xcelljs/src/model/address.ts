import { XcellError } from '../util/errors';

/** Excel's grid limits (ECMA-376 / Excel specifications). */
export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;

/** A cell position. Rows and columns are 1-based, like Excel addresses. */
export interface CellAddress {
  readonly row: number;
  readonly col: number;
}

export interface CellRange {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** `1` → `A`, `28` → `AB`. */
export function columnName(col: number): string {
  if (!Number.isInteger(col) || col < 1 || col > MAX_COLUMNS)
    throw new XcellError(`column out of range: ${col}`);
  let name = '';
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

/** `A` → `1`, `ab` → `28`. Returns `undefined` for anything that is not a column name. */
export function columnIndex(name: string): number | undefined {
  if (name.length === 0 || name.length > 3) return undefined;
  let col = 0;
  for (let i = 0; i < name.length; i++) {
    const code = name.charCodeAt(i) & ~0x20; // upper-case ASCII letters
    if (code < 65 || code > 90) return undefined;
    col = col * 26 + (code - 64);
  }
  return col <= MAX_COLUMNS ? col : undefined;
}

/**
 * Parses `B3` or `$B$3`. Returns `undefined` when the text is not a valid in-grid address.
 * Same grammar as `^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}$`, read without a regex:
 * every cell of a sheet passes through here.
 */
export function parseAddress(text: string): CellAddress | undefined {
  const n = text.length;
  let i = text.charCodeAt(0) === 0x24 /* $ */ ? 1 : 0;
  const letters = i;
  let col = 0;
  for (; i < n; i++) {
    const code = text.charCodeAt(i) & ~0x20; // upper-case ASCII letters
    if (code < 65 || code > 90) break;
    col = col * 26 + (code - 64);
  }
  if (i === letters || i - letters > 3 || col > MAX_COLUMNS) return undefined;
  if (text.charCodeAt(i) === 0x24 /* $ */) i++;
  const digits = i;
  let row = 0;
  for (; i < n; i++) {
    const digit = text.charCodeAt(i) - 0x30;
    if (digit < 0 || digit > 9) return undefined;
    row = row * 10 + digit;
  }
  if (
    i === digits ||
    i - digits > 7 ||
    text.charCodeAt(digits) === 0x30 /* leading 0 */ ||
    row > MAX_ROWS
  )
    return undefined;
  return { row, col };
}

export function formatAddress(address: CellAddress): string {
  if (
    !Number.isInteger(address.row) ||
    address.row < 1 ||
    address.row > MAX_ROWS
  )
    throw new XcellError(`row out of range: ${address.row}`);
  return `${columnName(address.col)}${address.row}`;
}

/** Parses `A1:C3` (in either corner order) or a single `A1`. */
export function parseRange(text: string): CellRange | undefined {
  const colon = text.indexOf(':');
  const a = parseAddress(colon === -1 ? text : text.slice(0, colon));
  const b = colon === -1 ? a : parseAddress(text.slice(colon + 1));
  if (!a || !b) return undefined;
  return {
    top: Math.min(a.row, b.row),
    left: Math.min(a.col, b.col),
    bottom: Math.max(a.row, b.row),
    right: Math.max(a.col, b.col),
  };
}

export function formatRange(range: CellRange): string {
  const start = formatAddress({ row: range.top, col: range.left });
  if (range.top === range.bottom && range.left === range.right) return start;
  return `${start}:${formatAddress({ row: range.bottom, col: range.right })}`;
}

export function rangeContains(range: CellRange, address: CellAddress): boolean {
  return (
    address.row >= range.top &&
    address.row <= range.bottom &&
    address.col >= range.left &&
    address.col <= range.right
  );
}
