import type { CellRange } from '../model/address';
import type { AxisEdit } from '../model/shift';
import type { Edit } from '../xml';

import { MAX_COLUMNS, MAX_ROWS } from '../model/address';
import { shiftRange } from '../model/shift';
import { splice } from '../xml';
import { getAttribute } from './attributes';
import { children, enter, localIn } from './names';
import { NS_MAIN } from './namespace';
import { outline } from './outline';
import {
  intersect,
  offsetRange,
  rangesOf,
  readableSqref,
  sqrefOf,
  subtract,
} from './ranges';
import { editTag } from './tag';

/**
 * Top-level elements whose children name cells in a `sqref` and nothing
 * else — protected ranges (`<protectedRanges>`) and ignored errors
 * (`<ignoredErrors>`) — following a row or column edit.
 *
 * A protected range covers the cells inserted inside it, as a range
 * reference does; an ignored error does not, so cells inserted inside one
 * split it (Excel leaves the new cells to be checked as any other).
 */

/** The children of the element and which of them name cells of the sheet. */
function listed(markup: string, bindings: ReadonlyMap<string, string>) {
  const root = enter(bindings, outline(markup, 2));
  const all = [...children(root)];
  // Only SpreadsheetML's own children name cells xcelljs may move; another
  // namespace's `sqref` is none of its business.
  const mine = (element: (typeof all)[number]) => {
    const local = localIn(element, NS_MAIN);
    return local === 'protectedRange' || local === 'ignoredError';
  };
  return {
    root,
    named: all.filter(
      (e) => mine(e) && getAttribute(e.node.attributes, 'sqref') !== undefined,
    ),
    others: all.filter(
      (e) => !mine(e) || getAttribute(e.node.attributes, 'sqref') === undefined,
    ),
    foreign: all.filter((e) => !mine(e)),
  };
}

/**
 * Why the element cannot follow an edit, as a phrase to name it with, or
 * `undefined`. Anything written in it that xcelljs does not model may name
 * cells of its own (markup compatibility keeps a fallback's children that
 * way), which would be left where they were written.
 */
export function sqrefsRefusal(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): string | undefined {
  const { named, foreign } = listed(markup, bindings);
  if (foreign.length > 0) return 'holding elements xcelljs does not model';
  if (
    !named.every((e) => readableSqref(getAttribute(e.node.attributes, 'sqref')))
  )
    return 'whose cells cannot be read';
  return undefined;
}

/**
 * The element with the cells of `source` each child names named again
 * `dRow` rows down and `dCol` columns right, for Insert Copied Cells.
 * Excel copies a protected range onto the copies, as it copies what a
 * cell is, and leaves an ignored error off them.
 */
export function copySqrefs(
  markup: string,
  source: CellRange,
  dRow: number,
  dCol: number,
  bindings: ReadonlyMap<string, string>,
): string {
  const { named } = listed(markup, bindings);
  const edits: Edit[] = [];
  for (const child of named) {
    const { node } = child;
    const ranges = rangesOf(getAttribute(node.attributes, 'sqref'));
    const copies = ranges.flatMap((range) => {
      const on = intersect(range, source);
      return on ? [offsetRange(on, dRow, dCol)] : [];
    });
    if (copies.length === 0) continue;
    const tag = markup.slice(node.open.start, node.open.end);
    edits.push({
      start: node.open.start,
      end: node.open.end,
      text: editTag(tag, [['sqref', sqrefOf([...ranges, ...copies])]]),
    });
  }
  return splice(markup, edits);
}

/** The cells an insert makes, as a range of the whole sheet across it. */
function inserted(edit: AxisEdit): CellRange {
  const last = edit.at + edit.count - 1;
  return edit.axis === 'row'
    ? { top: edit.at, bottom: last, left: 1, right: MAX_COLUMNS }
    : { top: 1, bottom: MAX_ROWS, left: edit.at, right: last };
}

/**
 * The element with the ranges of each child moved, or `''` when no child
 * naming cells is left and the element holds nothing else of its own. A
 * child left naming no cell goes, as Excel drops it. `covers` says whether
 * a child covers the cells an insert makes inside its ranges.
 *
 * Where Excel splits a range it writes the pieces in an order of its own,
 * and a delete leaves it pieces it does not put back together; xcelljs
 * keeps each range as it was written, in the order it was written, and
 * splits one only around the cells an insert makes inside it.
 */
export function shiftSqrefs(
  markup: string,
  edit: AxisEdit,
  bindings: ReadonlyMap<string, string>,
  covers: boolean,
): string {
  const { root, named, others } = listed(markup, bindings);
  const edits: Edit[] = [];
  const hole = !covers && edit.count > 0 ? inserted(edit) : undefined;
  let left = 0;
  for (const child of named) {
    const { node } = child;
    let moved = rangesOf(getAttribute(node.attributes, 'sqref')).flatMap(
      (range) => {
        const to = shiftRange(range, edit);
        return to ? [to] : [];
      },
    );
    if (hole) moved = moved.flatMap((range) => subtract(range, hole));
    if (moved.length === 0) {
      edits.push({ start: node.open.start, end: node.close.end, text: '' });
      continue;
    }
    left += 1;
    const tag = markup.slice(node.open.start, node.open.end);
    const written = editTag(tag, [['sqref', sqrefOf(moved)]]);
    if (written !== tag)
      edits.push({ start: node.open.start, end: node.open.end, text: written });
  }
  // Excel drops an element its last child leaves; anything else written in
  // it, or on it, is kept all the same (as in {@link shiftBreaks}).
  const own = root.node.attributes.some(
    ({ name }) => name !== 'xmlns' && !name.startsWith('xmlns:'),
  );
  if (left === 0 && others.length === 0 && !own) return '';
  return splice(markup, edits);
}
