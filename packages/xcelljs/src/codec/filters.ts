import type { AxisEdit } from '../model/shift';
import type { Edit } from '../xml';

import { formatRange, parseRange } from '../model/address';
import { shiftIndex, shiftRange } from '../model/shift';
import { splice } from '../xml';
import { getAttribute } from './attributes';
import { type Located, children, enter, localIn } from './names';
import { NS_MAIN } from './namespace';
import { type OutlineNode, outline } from './outline';
import { editTag } from './tag';

/**
 * Autofilters and sort states (on a sheet or in a table part) following a
 * row or column edit.
 */

const FILTER_ELEMENTS = new Set([
  'autoFilter',
  'filterColumn',
  'filters',
  'filter',
  'dateGroupItem',
  'customFilters',
  'customFilter',
  'top10',
  'dynamicFilter',
  'colorFilter',
  'iconFilter',
  'sortState',
  'sortCondition',
]);

/** The elements of an `<autoFilter>` with the namespace bindings at each, depth first. */
export function filterElements(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): Located[] {
  const found: Located[] = [];
  const visit = (element: Located) => {
    found.push(element);
    for (const child of children(element)) visit(child);
  };
  visit(enter(bindings, outline(markup, Infinity)));
  return found;
}

/** Whether an `<autoFilter>` holds anything that might not follow a row edit. */
export function filterHasExtensions(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): boolean {
  return filterElements(markup, bindings).some(
    (e) => !FILTER_ELEMENTS.has(localIn(e, NS_MAIN) ?? ''),
  );
}

/**
 * An `<autoFilter>` with the `ref` of it, its sort state and sort
 * conditions moved, read decoded; `''` when its own range is deleted. A
 * sort condition whose cells are deleted goes. Elements whose `ref` does not
 * parse keep it. In a table with a totals row, ranges ending on the last data
 * row (`end.before`) end on it after the edit too (`end.after`): rows
 * inserted at the totals row are data rows. On a column edit, each
 * `<filterColumn>` (numbered from the filter's left column, `colId`) follows
 * its column, and goes when its column is deleted.
 */
export function shiftAutoFilter(
  markup: string,
  edit: AxisEdit,
  bindings: ReadonlyMap<string, string>,
  end?: { readonly before: number; readonly after: number },
): string {
  const [root, ...rest] = filterElements(markup, bindings);
  const ownRange = parseRange(getAttribute(root!.node.attributes, 'ref') ?? '');
  const ownMoved = ownRange && shiftRange(ownRange, edit);
  if (ownRange && !ownMoved) return '';
  const edits: Edit[] = [];
  const removed: OutlineNode[] = [];
  for (const element of [root!, ...rest]) {
    const { node } = element;
    const local = localIn(element, NS_MAIN);
    if (local === 'filterColumn' && edit.axis === 'col' && ownMoved) {
      const id = Number(getAttribute(node.attributes, 'colId'));
      if (!Number.isInteger(id) || id < 0) continue;
      const moved = shiftIndex(ownRange!.left + id, edit);
      if (moved === undefined) {
        removed.push(node);
        edits.push({ start: node.open.start, end: node.close.end, text: '' });
      } else if (moved - ownMoved.left !== id) {
        const tag = markup.slice(node.open.start, node.open.end);
        edits.push({
          start: node.open.start,
          end: node.open.end,
          text: editTag(tag, [['colId', String(moved - ownMoved.left)]]),
        });
      }
      continue;
    }
    if (
      local !== 'autoFilter' &&
      local !== 'sortState' &&
      local !== 'sortCondition'
    )
      continue;
    // Inside something already removed.
    if (
      removed.some(
        (r) => node.open.start >= r.open.start && node.close.end <= r.close.end,
      )
    )
      continue;
    const range = parseRange(getAttribute(node.attributes, 'ref') ?? '');
    let moved = range && shiftRange(range, edit);
    if (moved && end && edit.axis === 'row' && range!.bottom === end.before)
      moved = { ...moved, bottom: end.after };
    if (!range || formatRange(range) === (moved && formatRange(moved)))
      continue;
    if (moved) {
      const tag = markup.slice(node.open.start, node.open.end);
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(tag, [['ref', formatRange(moved)]]),
      });
    } else {
      removed.push(node);
      edits.push({ start: node.open.start, end: node.close.end, text: '' });
    }
  }
  return splice(markup, edits);
}
