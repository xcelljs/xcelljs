import type { CellRange } from '../model/address';
import type { AxisEdit, ShiftScope } from '../model/shift';

import {
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  parseRange,
} from '../model/address';
import { shiftFormula, shiftIndex } from '../model/shift';
import { pushAll } from '../util/arrays';
import { WriteError } from '../util/errors';
import { type Edit, splice } from '../xml';
import { getAttribute } from './attributes';
import { textOf } from './fragment';
import {
  type Located,
  type Mentions,
  children,
  enter,
  localIn,
  readMentions,
} from './names';
import { outline } from './outline';
import { fillSlot, slotOf } from './ranges';
import { tagEdit } from './tag';

export const CHART_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
export const CHART_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

const NS_CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

/** Excel 2013's chart extensions, which name cells of their own. */
const NS_CHART_2012 = 'http://schemas.microsoft.com/office/drawing/2012/chart';

/** The relationships a chart part may have for its copy to be made of it. */
const COPIED = new Set([
  'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
  'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride',
]);

/** Whether a chart's relationship leads to a part its copy can take as it is. */
export function copiedChartPart(type: string): boolean {
  return COPIED.has(type);
}

function read(text: string): Located {
  return enter(new Map(), outline(text, Number.MAX_SAFE_INTEGER));
}

function* walk(element: Located): Generator<Located> {
  yield element;
  for (const child of children(element)) yield* walk(child);
}

/**
 * Why a chart part cannot be copied with its sheet, or `undefined`: one
 * that is not a chart xcelljs can read, and one taking its numbers from
 * another workbook (`<c:externalData>`), whose part the copy would share.
 */
export function chartRefusal(text: string): string | undefined {
  let root: Located;
  try {
    root = read(text);
  } catch {
    return 'a chart of it cannot be read';
  }
  if (localIn(root, NS_CHART) !== 'chartSpace')
    return 'a chart of it is of a kind xcelljs does not model';
  for (const element of walk(root)) {
    if (localIn(element, NS_CHART) !== 'externalData') continue;
    return 'a chart of it holds data in a part of its own (externalData), which copying cannot carry yet';
  }
  return undefined;
}

/**
 * A copy of a chart part for a copy of its sheet: the text as it is, its
 * references (`<c:f>`) rewritten by `rename`, so they name the copy where
 * they named the sheet, as Excel does. Elements are found by parsing, by
 * namespace. Check with {@link chartRefusal} first.
 */
export function copiedChartText(
  text: string,
  rename: (formula: string) => string,
): string {
  const edits: Edit[] = [];
  for (const element of walk(read(text))) {
    if (localIn(element, NS_CHART) !== 'f') continue;
    const { node } = element;
    const formula = textOf(text, node);
    const renamed = rename(formula);
    if (renamed === formula) continue;
    if (node.children.length > 0)
      throw new WriteError(
        'a chart reference of it holds elements, which rewriting it would lose',
      );
    edits.push(fillSlot(slotOf(text, node, 0), renamed));
  }
  return splice(text, edits);
}

/**
 * Whether the chart draws a pivot table of `sheet`: a pivot chart names
 * the one it draws in `<c:pivotSource><c:name>`, which is a name of that
 * sheet rather than a reference, so a copy of the sheet would keep naming
 * the original's pivot. Call it on a text {@link copiedChartText} has read.
 *
 * Excel writes the name with the workbook's own file name before the sheet
 * (`[Report.xlsx]Report!PT1`), which xcelljs cannot tell from another
 * workbook's, so a sheet of the name is taken for this one; only an
 * external workbook's index (`[1]Report!PT1`) names a sheet that is not.
 */
export function drawsPivotOf(text: string, sheet: string): boolean {
  for (const element of walk(read(text))) {
    if (localIn(element, NS_CHART) !== 'pivotSource') continue;
    for (const child of children(element)) {
      if (localIn(child, NS_CHART) !== 'name') continue;
      const value = textOf(text, child.node);
      const bang = value.lastIndexOf('!');
      if (bang === -1) continue;
      const prefix = value.slice(0, bang);
      // A name holding spaces is quoted whole, workbook and all.
      const quoted = prefix.startsWith("'") && prefix.endsWith("'");
      let name = quoted ? prefix.slice(1, -1).replace(/''/g, "'") : prefix;
      if (name.startsWith('[')) {
        const close = name.indexOf(']');
        if (close === -1) continue;
        // An index names a workbook of the external links, not this one.
        if (/^[0-9]+$/.test(name.slice(1, close))) continue;
        name = name.slice(close + 1);
      }
      if (name.includes(']')) continue;
      if (name.toLowerCase() === sheet.toLowerCase()) return true;
    }
  }
  return false;
}

/**
 * Whether the element names cells: a chart's reference (`<c:f>`) or one of
 * Excel 2013's extensions, which keep a filtered series' or a data label
 * range's own reference (`<c15:f>`, `<c15:sqref>`).
 */
function namesCells(element: Located): boolean {
  if (localIn(element, NS_CHART) === 'f') return true;
  const local = localIn(element, NS_CHART_2012);
  return local === 'f' || local === 'sqref';
}

const COLUMN = /^\$?([A-Za-z]{1,3})$/;
const ROW = /^\$?([1-9][0-9]{0,6})$/;

/**
 * The range a reference to whole columns or rows names (`$A:$C`, `$1:$3`),
 * which {@link parseRange} does not read, or `undefined`.
 */
function parseAxisRange(text: string): CellRange | undefined {
  const colon = text.indexOf(':');
  if (colon === -1) return undefined;
  const from = text.slice(0, colon);
  const to = text.slice(colon + 1);
  const columns = COLUMN.exec(from);
  if (columns) {
    const other = COLUMN.exec(to);
    const a = columnIndex(columns[1]!);
    const b = other && columnIndex(other[1]!);
    if (a === undefined || b === undefined || b === null) return undefined;
    return {
      top: 1,
      bottom: MAX_ROWS,
      left: Math.min(a, b),
      right: Math.max(a, b),
    };
  }
  const rows = ROW.exec(from);
  const other = rows && ROW.exec(to);
  if (!rows || !other) return undefined;
  const a = Number(rows[1]);
  const b = Number(other[1]);
  if (a > MAX_ROWS || b > MAX_ROWS) return undefined;
  return {
    top: Math.min(a, b),
    bottom: Math.max(a, b),
    left: 1,
    right: MAX_COLUMNS,
  };
}

/**
 * The range a chart reference names on the edited sheet, or `undefined`
 * for one naming another sheet and one that is not a plain `Sheet!range`
 * (a formula, a union): what such a reference reads is worked out from
 * the text it took instead (see {@link shiftChartText}).
 */
function rangeOn(formula: string, sheet: string): CellRange | undefined {
  const bang = formula.lastIndexOf('!');
  if (bang === -1) return undefined;
  const named = formula.slice(bang + 1);
  const range = parseRange(named) ?? parseAxisRange(named);
  if (!range) return undefined;
  const prefix = formula.slice(0, bang);
  const quoted = prefix.startsWith("'") && prefix.endsWith("'");
  const name = quoted ? prefix.slice(1, -1).replace(/''/g, "'") : prefix;
  return name.toLowerCase() === sheet.toLowerCase() ? range : undefined;
}

/**
 * Whether a reference reads a cell the insert made, and so one it has no
 * point cached for: Excel caches the values of cells a copy fills.
 */
function reads(range: CellRange, edit: AxisEdit): boolean {
  const first = edit.at;
  const last = edit.at + edit.count - 1;
  return edit.axis === 'row'
    ? range.top <= last && first <= range.bottom
    : range.left <= last && first <= range.right;
}

/**
 * The edits moving a reference's cached points (`<c:numCache>`,
 * `<c:strCache>`) along with it, as Excel moves them: a point of a deleted
 * cell goes, as does one pushed off the sheet, the points after an insert
 * take the index of the cell they are now at (leaving the inserted cells
 * with no point), and `<c:ptCount>` takes the length of the range as it
 * reads now, when that length changed: a count saying something else is
 * the part's to say.
 *
 * Only a reference naming one line of cells (a column for a row edit, a row
 * for a column edit) is moved, since any other names its points in an order
 * xcelljs does not model; one left reading nothing (`#REF!`) keeps the
 * points it had, as Excel keeps them.
 */
function cacheEdits(
  text: string,
  element: Located,
  before: CellRange,
  after: CellRange,
  edit: AxisEdit,
): Edit[] {
  const row = edit.axis === 'row';
  const across = row ? before.right - before.left : before.bottom - before.top;
  if (across !== 0) return [];
  const start = row ? before.top : before.left;
  const moved = row ? after.top : after.left;
  const was =
    (row ? before.bottom - before.top : before.right - before.left) + 1;
  const count = (row ? after.bottom - after.top : after.right - after.left) + 1;
  const edits: Edit[] = [];
  for (const cache of children(element))
    for (const point of children(cache)) {
      const local = localIn(point, NS_CHART);
      const { node } = point;
      if (local === 'ptCount') {
        // A reference reading as many cells as it read keeps the count
        // written, which is the part's to say.
        if (was !== count)
          edits.push(tagEdit(text, node, [['val', String(count)]]));
        continue;
      }
      if (local !== 'pt') continue;
      const index = Number(getAttribute(node.attributes, 'idx'));
      if (!Number.isInteger(index) || index < 0) continue;
      const at = shiftIndex(start + index, edit);
      if (at === undefined) {
        edits.push({ start: node.open.start, end: node.close.end, text: '' });
        continue;
      }
      if (at - moved !== index)
        edits.push(tagEdit(text, node, [['idx', String(at - moved)]]));
    }
  return edits;
}

/**
 * A chart part's text with every reference moved by `edit` (see
 * {@link namesCells}) and the points each had cached moved with it (see
 * {@link cacheEdits}), and what the part says apart from its references
 * (`rest`): a caller refuses an edit the rest still names, since such a
 * reference would be left reading cells that have moved.
 *
 * `grew` says an insert left a reference reading cells it has no point
 * cached for. The cells an insert makes are empty, so Excel leaves their
 * points out too; a caller filling them (Insert Copied Cells) refuses,
 * since xcelljs does not write cached points of its own yet.
 */
export function shiftChartText(
  text: string,
  edit: AxisEdit,
  scope: ShiftScope,
): { readonly text: string; readonly rest: Mentions; readonly grew: boolean } {
  const edits: Edit[] = [];
  const cut: Edit[] = [];
  let grew = false;
  let root: Located;
  try {
    root = read(text);
  } catch {
    // A part that cannot be read holds no reference xcelljs can move: what
    // it says is all left to be refused, as it is searched as text.
    return { text, rest: readMentions(text), grew: false };
  }
  for (const element of walk(root)) {
    const kids = children(element);
    const reference = kids.find((child) => localIn(child, NS_CHART) === 'f');
    for (const child of kids) {
      if (!namesCells(child)) continue;
      const { node } = child;
      const formula = textOf(text, node);
      const moved = shiftFormula(formula, edit, scope);
      if (moved !== formula) {
        if (node.children.length > 0)
          throw new WriteError(
            'a chart reference of it holds elements, which rewriting it would lose',
          );
        edits.push(fillSlot(slotOf(text, node, 0), moved));
      }
      // A range of the edited sheet is read as the cells it names: its
      // cells can move although the range does not, when it reaches the
      // sheet's last row or column and the text it takes is the text it
      // had. Any other reference is read as the text it took.
      const before = rangeOn(formula, scope.sheet);
      const after = before && rangeOn(moved, scope.sheet);
      if (before && after) {
        if (edit.count > 0 && reads(after, edit)) grew = true;
        if (child === reference)
          pushAll(edits, cacheEdits(text, element, before, after, edit));
      } else if (moved !== formula && edit.count > 0) grew = true;
      // Read for the rest: an element holding elements is no plain
      // reference, so what it says is left to be refused.
      if (node.children.length === 0)
        cut.push({ start: node.open.start, end: node.close.end, text: '' });
    }
  }
  return {
    text: splice(text, edits),
    rest: readMentions(splice(text, cut)),
    grew,
  };
}
