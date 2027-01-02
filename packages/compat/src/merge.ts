import type { CellRange } from '@xcelljs/core';

import {
  MAX_COLUMNS,
  MAX_ROWS,
  XcellError,
  parseAddress,
  parseRange,
} from '@xcelljs/core';

/**
 * How ExcelJS names a range: `'A1:B2'`, a pair of corners, four numbers
 * (top, left, bottom, right), any of those in one array, or a range or its
 * model (`{top, left, bottom, right}`) (`Range` in ExcelJS
 * `lib/doc/range.js`). The corners may be the other way round; the
 * range is read as the rectangle between them.
 */
export type RangeArgs = readonly unknown[];

/** A cell as ExcelJS names one in a filter: `'A1'` or `{row, column}`. */
export type FilterCorner = string | { row: number; column: number };

/**
 * A filtered range, as ExcelJS takes one.
 */
export type AutoFilter = string | { from: FilterCorner; to: FilterCorner };

/** The rectangle a filtered range names; nothing else is one. */
export function toFilterRange(filter: AutoFilter): CellRange {
  if (typeof filter === 'string') {
    const range = parseRange(filter);
    if (range) return range;
    throw new XcellError(`invalid range: ${filter}`);
  }
  if (isCorners(filter)) return between(corner(filter.from), corner(filter.to));
  throw new XcellError(
    `@xcelljs/compat takes a filter as 'A1:C1' or { from, to }, not ${JSON.stringify(filter)}`,
  );
}

/** The rectangle these arguments name, with the corners put in order. */
export function toRange(args: RangeArgs): CellRange {
  if (args.length === 1 && Array.isArray(args[0]))
    return toRange(args[0] as RangeArgs);
  if (args.length === 1 && typeof args[0] === 'string') {
    // `parseRange` reads one address as a one-cell range, and puts the
    // corners of `B2:A1` the right way round.
    const range = parseRange(args[0]);
    if (range) return range;
    throw new XcellError(`invalid range: ${args[0]}`);
  }
  if (args.length === 2 && args.every((arg) => typeof arg === 'string')) {
    const [tl, br] = args as [string, string];
    return between(corner(tl), corner(br));
  }
  if (args.length === 4 && args.every((arg) => typeof arg === 'number')) {
    const [top, left, bottom, right] = args as [number, number, number, number];
    // A reference names no cell outside the sheet, and neither do the
    // numbers: `parseRange` turns `A1:XFE1` down, so `1, 1, 1, 16385` is
    // turned down too.
    for (const [what, limit, numbers] of [
      ['row', MAX_ROWS, [top, bottom]],
      ['column', MAX_COLUMNS, [left, right]],
    ] as const)
      for (const value of numbers)
        if (!Number.isInteger(value) || value < 1 || value > limit)
          throw new XcellError(`invalid ${what}: ${value}`);
    return between({ row: top, col: left }, { row: bottom, col: right });
  }
  if (args.length === 1 && isBlock(args[0])) {
    const { top, left, bottom, right } = args[0];
    return toRange([top, left, bottom, right]);
  }
  throw new XcellError(
    `@xcelljs/compat takes a range as 'A1:B2', two corners or four numbers, not ${describe(args)}`,
  );
}

/** Whether a rectangle covers one cell only, which is no merge at all. */
export function isSingle(range: CellRange): boolean {
  return range.top === range.bottom && range.left === range.right;
}

function isBlock(value: unknown): value is CellRange {
  return (
    typeof value === 'object' &&
    value !== null &&
    ['top', 'left', 'bottom', 'right'].every((edge) => edge in value)
  );
}

function isCorners(
  value: unknown,
): value is { from: FilterCorner; to: FilterCorner } {
  return (
    typeof value === 'object' &&
    value !== null &&
    'from' in value &&
    'to' in value
  );
}

function corner(ref: FilterCorner): { row: number; col: number } {
  if (typeof ref !== 'string') {
    const { row, column } = ref;
    for (const [what, value, limit] of [
      ['row', row, MAX_ROWS],
      ['column', column, MAX_COLUMNS],
    ] as const)
      if (!Number.isInteger(value) || value < 1 || value > limit)
        throw new XcellError(`invalid ${what}: ${value}`);
    return { row, col: column };
  }
  const address = parseAddress(ref);
  if (address) return address;
  throw new XcellError(`invalid cell address: ${ref}`);
}

function between(
  a: { row: number; col: number },
  b: { row: number; col: number },
): CellRange {
  return {
    top: Math.min(a.row, b.row),
    left: Math.min(a.col, b.col),
    bottom: Math.max(a.row, b.row),
    right: Math.max(a.col, b.col),
  };
}

function describe(args: RangeArgs): string {
  return args.length === 0
    ? 'nothing'
    : args.map((arg) => JSON.stringify(arg)).join(', ');
}
