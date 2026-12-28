import type { CellRange } from '../model/address';
import type { AxisEdit } from '../model/shift';
import type { OutlineNode } from './outline';

import {
  MAX_COLUMNS,
  MAX_ROWS,
  formatRange,
  parseRange,
} from '../model/address';
import { shiftIndex, shiftRange } from '../model/shift';
import { type Edit, splice } from '../xml';
import { getAttribute } from './attributes';
import {
  type Located,
  type Mentions,
  attributeIn,
  children,
  enter,
  localIn,
  readMentions,
} from './names';
import {
  NS_MAIN,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
} from './namespace';
import { outline } from './outline';
import { isRevisionNamespace } from './scope';
import { editTag, tagEdit } from './tag';

export const PIVOT_TABLE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable';
export const PIVOT_CACHE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition';
export const PIVOT_CACHE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
export const PIVOT_TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';

function read(text: string): Located {
  return enter(new Map(), outline(text, Number.MAX_SAFE_INTEGER));
}

function* walk(element: Located): Generator<Located> {
  yield element;
  for (const child of children(element)) yield* walk(child);
}

/**
 * A pivot cache's text with the range it takes its data from
 * (`<cacheSource><worksheetSource ref sheet>`) moved by `edit`, and what the
 * part says apart from the sources it moved (`rest`): a caller refuses an
 * edit the rest still names, since such a source would be left reading cells
 * that have moved.
 *
 * Checked against Excel: the range moves as any range
 * does, and the cache's fields and records are left as they are, stale until
 * the pivot is refreshed. A delete taking every cell of the range leaves it
 * as written, where a formula would be left reading `#REF!`.
 *
 * A source naming a table or a defined name (`name`) is left alone: the
 * table and the name follow the edit themselves, and the source keeps
 * naming them.
 */
export function shiftPivotCacheText(
  text: string,
  edit: AxisEdit,
  sheet: string,
): { readonly text: string; readonly rest: Mentions } {
  let root: Located;
  try {
    root = read(text);
  } catch {
    // A part that cannot be read holds no source xcelljs can move: what it
    // says is all left to be refused, as it is searched as text.
    return { text, rest: readMentions(text) };
  }
  const edits: Edit[] = [];
  const cut: Edit[] = [];
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'worksheetSource') continue;
    const { node } = element;
    const named = getAttribute(node.attributes, 'sheet');
    if (named?.toLowerCase() !== sheet.toLowerCase()) continue;
    // A source relating to a part of its own (`r:id`) reads a sheet of
    // another workbook, which this edit does not touch: it is left as it
    // is, and left to be refused like any other source xcelljs does not
    // move.
    if (
      attributeIn(element, NS_RELATIONSHIPS, 'id') !== undefined ||
      attributeIn(element, NS_RELATIONSHIPS_STRICT, 'id') !== undefined
    )
      continue;
    const reference = getAttribute(node.attributes, 'ref');
    if (reference !== undefined) {
      const range = parseRange(reference);
      // A range xcelljs cannot read is left to be refused.
      if (!range) continue;
      const moved = shiftRange(range, edit);
      // Excel leaves a range whose cells are all deleted as it is written.
      if (moved) {
        const written = formatRange(moved);
        if (written !== reference)
          edits.push(tagEdit(text, node, [['ref', written]]));
      }
    }
    cut.push({ start: node.open.start, end: node.close.end, text: '' });
  }
  return { text: splice(text, edits), rest: readMentions(splice(text, cut)) };
}

/**
 * Where a pivot table is on its sheet: the range its `<location ref>`
 * says (`range`), the cells Excel treats it as holding (`extent`), and
 * every `<location>` to be rewritten when it moves.
 *
 * Office reads `ref` as the pivot *without* its page (filter) fields
 * ([MS-OI29500] §18.10.1.49), which sit above it: `rowPageCount` rows of
 * them and then one blank row, all of which Excel holds as part of the
 * pivot. `extent` is `range` grown up over those lines.
 */
interface Place {
  readonly range: CellRange;
  readonly extent: CellRange;
  readonly nodes: readonly OutlineNode[];
}

/** A place that cannot be moved, and why. */
interface Unplaced {
  readonly refusal: string;
}

/**
 * Whether a pivot table holds page (filter) fields: `<location>` says how
 * many lines they take, which a part may leave out, and `<pageFields>`
 * holds one `<pageField>` for each.
 */
function hasPageFields(root: Located): boolean {
  for (const element of walk(root))
    if (localIn(element, NS_MAIN) === 'pageField') return true;
  return false;
}

/** What one `<location>` says. */
interface Written {
  readonly range: CellRange;
  readonly rows: number;
  readonly columns: number;
  readonly node: OutlineNode;
}

/**
 * Where a pivot table part puts it, or why it cannot be moved. A part may
 * hold several `<location>` elements — one in each branch of a
 * compatibility block (`mc:AlternateContent`) — and all of them are
 * rewritten together; ones that disagree are refused rather than half
 * moved.
 */
function placeOf(root: Located): Place | Unplaced {
  const written: Written[] = [];
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'location') continue;
    const { node } = element;
    const range = parseRange(getAttribute(node.attributes, 'ref') ?? '');
    if (!range)
      return {
        refusal:
          'a pivot table of it does not say where it is in a way xcelljs reads',
      };
    const count = (name: string) =>
      Number(getAttribute(node.attributes, name) ?? '0');
    const rows = count('rowPageCount');
    const columns = count('colPageCount');
    const whole = (one: number) => Number.isInteger(one) && one >= 0;
    if (!whole(rows) || !whole(columns))
      return {
        refusal:
          'a pivot table of it does not say how many lines its page fields (filters) take in a way xcelljs reads',
      };
    written.push({ range, rows, columns, node });
  }
  const first = written[0];
  if (!first)
    return {
      refusal:
        'a pivot table of it does not say where it is in a way xcelljs reads',
    };
  const same = (other: Written) =>
    formatRange(other.range) === formatRange(first.range) &&
    other.rows === first.rows &&
    other.columns === first.columns;
  if (!written.every(same))
    return {
      refusal:
        'a pivot table of it says it is in more than one place, which xcelljs does not move',
    };
  const nodes = written.map((one) => one.node);
  const { range, rows, columns } = first;
  if (rows === 0 && columns === 0 && !hasPageFields(root))
    return { range, extent: range, nodes };
  // Excel reckons the page fields from `rowPageCount` alone — a part
  // saying two rows of them holds two, however many `<pageField>` it
  // writes (Excel 16.115, 2026-11-19) — so one that leaves the count out
  // says nothing about where its filters are.
  if (rows === 0)
    return {
      refusal:
        'a pivot table of it holds page fields (filters) without saying how many rows they take',
    };
  const top = range.top - rows - 1;
  if (top < 1)
    return {
      refusal:
        'a pivot table of it holds page fields (filters) that would sit above the first row',
    };
  // A page field is drawn as a pair of cells, its name and what it is set
  // to, so a row of them takes two columns. Several rows of them side by
  // side (`colPageCount`), and a row reaching past the columns the pivot
  // itself takes, are left alone: xcelljs has not measured what Excel
  // does with either.
  if (columns > 1 || range.right - range.left + 1 < 2)
    return {
      refusal:
        'a pivot table of it holds page fields (filters) reaching past the columns it is on',
    };
  return { range, extent: { ...range, top }, nodes };
}

/**
 * Where a pivot table goes: it holds the cells it is drawn on, so it moves
 * whole, keeping the rows and columns it takes. A range reference behaves
 * differently at the sheet's edge, where its end stays on the last row or
 * column instead (see {@link shiftRange}); checked against Excel, which
 * moves a pivot ending on the last row up when a row above it is deleted,
 * while the range a cache reads grows there. `undefined` when it would no
 * longer fit on the sheet.
 */
function placedBy(range: CellRange, edit: AxisEdit): CellRange | undefined {
  const row = edit.axis === 'row';
  const start = shiftIndex(row ? range.top : range.left, edit);
  if (start === undefined) return undefined;
  const span = row ? range.bottom - range.top : range.right - range.left;
  const end = start + span;
  if (end > (row ? MAX_ROWS : MAX_COLUMNS)) return undefined;
  return row
    ? { ...range, top: start, bottom: end }
    : { ...range, left: start, right: end };
}

/** Whether the edit takes or splits a line of cells the range holds. */
function cuts(range: CellRange, edit: AxisEdit): boolean {
  const [first, last] =
    edit.axis === 'row' ? [range.top, range.bottom] : [range.left, range.right];
  // An insert at the first line pushes the whole of it down or right.
  if (edit.count > 0) return edit.at > first && edit.at <= last;
  return edit.at <= last && edit.at - edit.count - 1 >= first;
}

/**
 * A copy of a pivot table part for a copy of its sheet: the text as it is,
 * without the revision ids (`uid` attributes in Excel's revision
 * namespaces) the original holds, which name that one. Everything else is
 * kept, as Excel's copy keeps it: the copy reads the same cache, sits on
 * the same cells, and carries the same pivot table name, which is the
 * sheet's to hold rather than the workbook's.
 */
export function copiedPivotTableText(text: string): string {
  const edits: Edit[] = [];
  for (const element of walk(read(text))) {
    const { node } = element;
    const values = element.node.attributes
      .map((a) => a.name)
      .filter((name) => {
        const colon = name.indexOf(':');
        return (
          colon !== -1 &&
          !name.startsWith('xmlns:') &&
          name.endsWith(':uid') &&
          isRevisionNamespace(element.bindings.get(name.slice(0, colon)))
        );
      })
      .map((name) => [name, undefined] as [string, undefined]);
    if (values.length > 0)
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(text.slice(node.open.start, node.open.end), values),
      });
  }
  return splice(text, edits);
}

/**
 * Whether a pivot table sits on any of the rows or columns `first` to
 * `last` of its sheet, which copying them would copy. One whose place
 * cannot be read counts as sitting there, to be refused.
 */
export function pivotOn(
  text: string,
  axis: 'row' | 'col',
  first: number,
  last: number,
): boolean {
  let place: Place | Unplaced;
  try {
    place = placeOf(read(text));
  } catch {
    return true;
  }
  if ('refusal' in place) return true;
  // The page fields above the pivot are part of it, so rows holding them
  // are rows it sits on.
  const { extent } = place;
  return axis === 'row'
    ? first <= extent.bottom && extent.top <= last
    : first <= extent.right && extent.left <= last;
}

/**
 * A pivot table's text with the place it takes on its own sheet
 * (`<location ref>`) moved by `edit`, or why it cannot follow one. The
 * offsets it keeps there (`firstHeaderRow`, `firstDataRow`, `firstDataCol`)
 * are read from the start of the range and stay as they are.
 *
 * Checked against Excel: an edit above or to the left
 * of a pivot moves it, one below or to the right leaves it, and one cutting
 * through it is refused — Excel refuses it too, with an error for an insert
 * and by doing nothing for a delete. A pivot holding page fields (filters)
 * follows each the same way, counting the filter lines above its `ref` as
 * its own (see {@link Place}). Call this for the sheet the pivot is on; an edit of the sheet it reads moves the cache instead (see
 * {@link shiftPivotCacheText}).
 */
export function shiftPivotTableText(
  text: string,
  edit: AxisEdit,
): { readonly text: string } | { readonly refusal: string } {
  let place: Place | Unplaced;
  try {
    place = placeOf(read(text));
  } catch {
    return { refusal: 'a pivot table of it cannot be read' };
  }
  if ('refusal' in place) return place;
  // The page fields and the blank line under them are the pivot's as much
  // as the cells `ref` names, so the whole of it decides whether the edit
  // cuts through one: Excel declines an insert between the filters and the
  // table, and a delete taking a filter line, exactly as it declines one
  // inside the table (Excel 16.115, 2026-11-19).
  if (cuts(place.extent, edit))
    return { refusal: 'the edit would cut through a pivot table of it' };
  const whole = placedBy(place.extent, edit);
  if (!whole)
    return {
      refusal: 'the edit would take the cells a pivot table of it is on',
    };
  // What is written moves with the whole: the filter lines keep their
  // place above it.
  const down = whole.top - place.extent.top;
  const written = formatRange({
    top: place.range.top + down,
    bottom: place.range.bottom + down,
    left: whole.left,
    right: whole.right,
  });
  if (written === formatRange(place.range)) return { text };
  return {
    text: splice(
      text,
      place.nodes.map((node) => tagEdit(text, node, [['ref', written]])),
    ),
  };
}
