import type { CellRange } from '../model/address';
import type { AxisEdit } from '../model/shift';
import type { Edit } from '../xml';
import type { OutlineNode } from './outline';

import { formatRange, parseRange } from '../model/address';
import { shiftRange, topLeft } from '../model/shift';
import { escapeText } from '../xml';
import { type Located, childrenOf, is } from './fragment';
import { editTag, startTagEnd } from './tag';

/**
 * Helpers for elements that apply to a list of ranges (`sqref`): data
 * validations and conditional formats.
 */

/**
 * Whether a rule's formulas mean the same from any cell: numbers, literal
 * lists and absolute references (no tokenizer yet, so anything else counts
 * as relative).
 */
export function anchorFree(formulas: readonly (string | undefined)[]): boolean {
  return formulas.every(
    (formula) => formula === undefined || ANCHOR_FREE.test(formula.trim()),
  );
}

const ANCHOR_FREE = new RegExp(
  [
    /^-?(\d+\.?\d*|\.\d+)(E[+-]?\d+)?$/.source, // a number
    /^"([^"]|"")*"$/.source, // a literal list
    // An absolute cell or range, perhaps on another sheet.
    // A sheet name without quotes holds no operator: `G2>Data!$B$2` reads
    // G2, and `A1:Data!$B$2` starts at A1.
    /^(('([^']|'')+'|(\[\d+\])?[\p{L}\p{M}\p{N}_.\\?]+)!)?\$[A-Z]{1,3}\$\d+(:\$[A-Z]{1,3}\$\d+)?$/u
      .source,
  ].join('|'),
  'iu',
);

/**
 * The cell Excel counts a rule's relative references from: the smallest row
 * and column among its ranges, which need not be a cell of any of them.
 */
export function cornerOf(ranges: readonly CellRange[]): {
  row: number;
  col: number;
} {
  return topLeft(ranges);
}

/** Whether the corner relative references count from stays where it is. */
export function sameAnchor(
  before: readonly CellRange[],
  after: readonly CellRange[],
): boolean {
  const [a, b] = [cornerOf(before), cornerOf(after)];
  return a.row === b.row && a.col === b.col;
}

/** Whether every range of a `sqref` can be read (and so moved). */
export function readableSqref(sqref: string | undefined): boolean {
  return (sqref ?? '')
    .split(/\s+/)
    .every((ref) => ref === '' || parseRange(ref) !== undefined);
}

/** An element whose text may be replaced: where it is, and its start tag. */
export interface TextSlot {
  readonly start: number;
  readonly end: number;
  readonly open: string;
  readonly name: string;
}

/** The slot of `node` in `markup`, its positions counted from `base`. */
export function slotOf(
  markup: string,
  node: OutlineNode,
  base: number,
): TextSlot {
  const open = markup.slice(node.open.start, node.open.end);
  return {
    start: node.open.start - base,
    end: node.close.end - base,
    // An empty formula reads as nothing and is never filled, so a
    // self-closing one is not opened up.
    open,
    name: node.name,
  };
}

/**
 * Where ranges are once `edit` has moved them, taking in the cells it
 * inserts inside them, and without the ones it takes away; as they are
 * without an edit. A check made before an insert reads a rule's cells
 * through this, so that it asks about the copies the insert will make.
 */
export function placedBy(
  ranges: readonly CellRange[],
  edit: AxisEdit | undefined,
): readonly CellRange[] {
  if (!edit) return ranges;
  return ranges.flatMap((range) => {
    const moved = shiftRange(range, edit);
    return moved ? [moved] : [];
  });
}

/** The edit putting `text` into a slot's element. */
export function fillSlot(slot: TextSlot, text: string): Edit {
  return {
    start: slot.start,
    end: slot.end,
    text: `${slot.open}${escapeText(text)}</${slot.name}>`,
  };
}

/**
 * A start tag without its revision ids (`names`, as `Scope.revisionIds`
 * tells them), which a copy of an element may not share with
 * the original.
 */
export function withoutUid(tag: string, names: readonly string[]): string {
  return editTag(
    tag,
    names.map((name) => [name, undefined] as const),
  );
}

export function rangesOf(sqref: string | undefined): CellRange[] {
  const ranges: CellRange[] = [];
  for (const ref of (sqref ?? '').split(/\s+/)) {
    const range = parseRange(ref);
    if (range) ranges.push(range);
  }
  return ranges;
}

export function sqrefOf(ranges: readonly CellRange[]): string {
  return ranges.map(formatRange).join(' ');
}

export function withSqref(xml: string, ranges: readonly CellRange[]): string {
  const end = startTagEnd(xml);
  return (
    editTag(xml.slice(0, end), [['sqref', sqrefOf(ranges)]]) + xml.slice(end)
  );
}

export function overlaps(a: CellRange, b: CellRange): boolean {
  return (
    a.top <= b.bottom &&
    b.top <= a.bottom &&
    a.left <= b.right &&
    b.left <= a.right
  );
}

/** The cells `a` and `b` share, or `undefined` when they do not meet. */
export function intersect(a: CellRange, b: CellRange): CellRange | undefined {
  if (!overlaps(a, b)) return undefined;
  return {
    top: Math.max(a.top, b.top),
    left: Math.max(a.left, b.left),
    bottom: Math.min(a.bottom, b.bottom),
    right: Math.min(a.right, b.right),
  };
}

/** `range` moved `dRow` rows down and `dCol` columns right. */
export function offsetRange(
  range: CellRange,
  dRow: number,
  dCol: number,
): CellRange {
  return {
    top: range.top + dRow,
    left: range.left + dCol,
    bottom: range.bottom + dRow,
    right: range.right + dCol,
  };
}

/** `range` minus `hole`, as up to four rectangles. */
/** What is left of `ranges` outside every range of `holes`. */
export function subtractAll(
  ranges: readonly CellRange[],
  holes: readonly CellRange[],
): CellRange[] {
  return ranges.flatMap((range) => {
    let left = [range];
    for (const hole of holes) {
      // Most holes miss: nothing to cut, nothing to copy.
      if (!left.some((part) => overlaps(part, hole))) continue;
      left = left.flatMap((part) => subtract(part, hole));
      if (left.length === 0) break;
    }
    return left;
  });
}

export function subtract(range: CellRange, hole: CellRange): CellRange[] {
  if (!overlaps(range, hole)) return [range];
  const pieces: CellRange[] = [];
  const top = Math.max(range.top, hole.top);
  const bottom = Math.min(range.bottom, hole.bottom);
  // The piece holding the range's top-left cell (if any is left) comes first.
  if (range.top < hole.top) pieces.push({ ...range, bottom: hole.top - 1 });
  if (range.left < hole.left)
    pieces.push({ top, bottom, left: range.left, right: hole.left - 1 });
  if (range.right > hole.right)
    pieces.push({ top, bottom, left: hole.right + 1, right: range.right });
  if (range.bottom > hole.bottom)
    pieces.push({ ...range, top: hole.bottom + 1 });
  return pieces;
}

/**
 * The same cells in fewer rectangles: those one below the other are joined,
 * then those side by side. No two of `ranges` may overlap.
 */
export function joinRanges(ranges: readonly CellRange[]): CellRange[] {
  const tall = joinAlong(
    ranges,
    (range) => `${range.left}:${range.right}`,
    (a, b) => a.top - b.top,
    (above, below) =>
      above.bottom + 1 === below.top
        ? { ...above, bottom: below.bottom }
        : undefined,
  );
  return joinAlong(
    tall,
    (range) => `${range.top}:${range.bottom}`,
    (a, b) => a.left - b.left,
    (before, after) =>
      before.right + 1 === after.left
        ? { ...before, right: after.right }
        : undefined,
  );
}

/** One direction of {@link joinRanges}: `line` tells which can meet at all. */
function joinAlong(
  ranges: readonly CellRange[],
  line: (range: CellRange) => string,
  order: (a: CellRange, b: CellRange) => number,
  join: (a: CellRange, b: CellRange) => CellRange | undefined,
): CellRange[] {
  const lines = new Map<string, CellRange[]>();
  for (const range of ranges) {
    const key = line(range);
    const held = lines.get(key);
    if (held) held.push(range);
    else lines.set(key, [range]);
  }
  const out: CellRange[] = [];
  for (const held of lines.values()) {
    held.sort(order);
    let last = held[0]!;
    for (const next of held.slice(1)) {
      const both = join(last, next);
      if (!both) out.push(last);
      last = both ?? next;
    }
    out.push(last);
  }
  return out;
}

/**
 * What a rule element may hold: for each modelled element, the children it
 * may have (`undefined`: whatever is below is judged elsewhere).
 */
export type Shapes = Readonly<Record<string, readonly string[] | undefined>>;

/**
 * Whether an element holds anything xcelljs does not model below it:
 * a foreign or unknown element, at any depth outlined. Such content would
 * be lost when the element goes, and copied when it splits.
 */
export function hasExtras(
  element: Located,
  local: string,
  shapes: Shapes,
): boolean {
  const allowed = shapes[local];
  if (allowed === undefined) return false;
  return childrenOf(element).some((child) => {
    const known = allowed.find((name) => is(child, name));
    return known === undefined || hasExtras(child, known, shapes);
  });
}

/**
 * Whether anything but text is written between an element's tags — an
 * element, a comment, CDATA — which rewriting it from its text would
 * lose. `markup` is the text the element's offsets count in.
 */
export function holdsMarkup(markup: string, element: Located): boolean {
  const { open, close } = element.node;
  return open !== close && markup.slice(open.end, close.start).includes('<');
}
