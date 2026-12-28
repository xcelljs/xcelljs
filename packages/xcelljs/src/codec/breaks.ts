import type { AxisEdit } from '../model/shift';
import type { Edit, XmlAttribute } from '../xml';
import type { Located } from './names';

import { MAX_COLUMNS, MAX_ROWS } from '../model/address';
import { shiftIndex } from '../model/shift';
import { XcellError } from '../util/errors';
import { splice } from '../xml';
import { getAttribute, isTrue, unsignedIntOf } from './attributes';
import { children, enter, localIn } from './names';
import { NS_MAIN } from './namespace';
import { outline } from './outline';
import { editTag } from './tag';

/**
 * Page breaks (`<rowBreaks>`, `<colBreaks>`) following a row or column edit.
 *
 * A break's `id` is the row or column it falls after, counted from 0, so a
 * break written `id="4"` lies above row 5 and follows that row. `min` and
 * `max` say how far it reaches along the other axis, counted the same way;
 * an ordinary break reaches the whole sheet (`max="16383"` for a row break,
 * `max="1048575"` for a column break) and nothing of the other axis moves it.
 */

/** The `<brk>` elements of a breaks element. */
function marks(markup: string, bindings: ReadonlyMap<string, string>) {
  const root = enter(bindings, outline(markup, 2));
  const all = [...children(root)];
  const isBrk = (e: Located) => localIn(e, NS_MAIN) === 'brk';
  return {
    root,
    brks: all.filter(isBrk),
    others: all.filter((e) => !isBrk(e)),
  };
}

/**
 * Why the breaks cannot follow an edit, as a phrase to name them with, or
 * `undefined`. Anything written in the element that xcelljs does not model
 * may be a break of its own (markup compatibility keeps a fallback's
 * children that way), which would be left where it was written.
 */
export function breaksRefusal(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): string | undefined {
  return marks(markup, bindings).others.length > 0
    ? 'holding elements xcelljs does not model'
    : undefined;
}

/** How far a break of `axis` reaches when it reaches the whole sheet. */
const reach = (axis: AxisEdit['axis']) =>
  axis === 'row' ? MAX_COLUMNS - 1 : MAX_ROWS - 1;

/**
 * Whether every break of `markup` reaches the whole sheet across `axis`,
 * the axis its `min` and `max` count (the one its breaks are *not* on). A
 * break reaching only part of it is left to be refused: Excel moves such a
 * break's reach with an edit of that axis and drops the break when the
 * edit touches where it starts, which xcelljs does not model.
 *
 * Reaching *past* the last row or column is reaching the whole sheet:
 * ExcelJS writes `max="16838"` for a row break, where the last column is
 * `16383`, and Excel 16.115.2 counts that break like any other (measured
 * 2026-12-04). A reach the schema does not spell is no reach at all, so
 * it is refused as a partial one is.
 */
export function breaksReachAll(
  markup: string,
  axis: AxisEdit['axis'],
  bindings: ReadonlyMap<string, string>,
): boolean {
  const { brks } = marks(markup, bindings);
  return brks.every((brk) => {
    const { attributes } = brk.node;
    const to = unsignedIntOf(getAttribute(attributes, 'max') ?? '0');
    return (
      unsignedIntOf(getAttribute(attributes, 'min') ?? '0') === 0 &&
      to !== undefined &&
      to >= reach(axis)
    );
  });
}

/**
 * Whether the breaks element says anything of its own beyond the two
 * counts: such an element is not xcelljs's to drop when its last break
 * goes, any more than one holding something it does not model.
 */
function hasOwnAttributes(root: Located): boolean {
  return root.node.attributes.some(
    ({ name }) =>
      name !== 'count' &&
      name !== 'manualBreakCount' &&
      name !== 'xmlns' &&
      !name.startsWith('xmlns:'),
  );
}

/**
 * A breaks element with each break moved by an edit of the axis its breaks
 * are on, or `''` when none is left and the element holds nothing else. A
 * break of a deleted row or column
 * goes, and so does one an insert pushes past the sheet, as Excel drops
 * them; `count` and `manualBreakCount` are written afresh. A break whose
 * `id` xcelljs cannot read is left as it is, and counted as it is.
 */
export function shiftBreaks(
  markup: string,
  edit: AxisEdit,
  bindings: ReadonlyMap<string, string>,
): string {
  const { root, brks, others } = marks(markup, bindings);
  const edits: Edit[] = [];
  let count = 0;
  let manual = 0;
  for (const brk of brks) {
    const { node } = brk;
    // The schema reads a break without an `id` as one after the first
    // row or column, which moves like any other.
    const id = Number(getAttribute(node.attributes, 'id') ?? '0');
    if (Number.isInteger(id) && id >= 0) {
      const moved = shiftIndex(id + 1, edit);
      if (moved === undefined) {
        edits.push({ start: node.open.start, end: node.close.end, text: '' });
        continue;
      }
      if (moved - 1 !== id)
        edits.push({
          start: node.open.start,
          end: node.open.end,
          text: editTag(markup.slice(node.open.start, node.open.end), [
            ['id', String(moved - 1)],
          ]),
        });
    }
    count += 1;
    if (isTrue(getAttribute(node.attributes, 'man'))) manual += 1;
  }
  // Excel drops an element its last break leaves, but one holding anything
  // else (an extension, say) keeps that, which is not xcelljs's to lose:
  // anything written in it, and anything on it beyond the two counts.
  if (count === 0 && others.length === 0 && !hasOwnAttributes(root)) return '';
  const { open } = root.node;
  const tag = markup.slice(open.start, open.end);
  // Counts the element did not have are none of xcelljs's to write.
  const counted = editTag(
    tag,
    (
      [
        ['count', String(count)],
        ['manualBreakCount', String(manual)],
      ] as const
    ).filter(
      ([name]) => getAttribute(root.node.attributes, name) !== undefined,
    ),
  );
  if (counted !== tag)
    edits.push({ start: open.start, end: open.end, text: counted });
  return splice(markup, edits);
}

/** The element the page breaks of `axis` are written in. */
export const breaksElement = (axis: AxisEdit['axis']) =>
  axis === 'row' ? 'rowBreaks' : 'colBreaks';

/**
 * The most page breaks Excel holds on one axis of one sheet: "Page
 * breaks: 1,026 horizontal and vertical" (Excel specifications and
 * limits, support.microsoft.com, read 2026-12-04). The binary format
 * says the same of a sheet's rows — `HorizontalPageBreaks.cbrk` "MUST be
 * less than or equal to 1026" (MS-XLS 2.4.142) — so the figure is each
 * axis's own, not the two together.
 */
export const MAX_PAGE_BREAKS = 1026;

/**
 * One page break, as the file holds it (`CT_Break`). `after` is the row
 * or column the page breaks after, counted from 0; `from` and `to` are
 * the first and last of the *other* axis it reaches, counted the same
 * way. A break reaching the whole sheet runs from 0 to the last column
 * (a row break) or the last row (a column break).
 */
export interface PageBreak {
  readonly after: number;
  readonly from: number;
  readonly to: number;
  /** Whether a person put the break there, rather than the page size. */
  readonly manual: boolean;
  /** Whether a PivotTable made it (`pt`). */
  readonly pivot: boolean;
}

/**
 * A page break to write: a row or column on its own, which reaches the
 * whole sheet and is a manual break, or one that says its own reach.
 */
export type PageBreakInput =
  | number
  | {
      readonly after: number;
      readonly from?: number | undefined;
      readonly to?: number | undefined;
      readonly manual?: boolean | undefined;
      readonly pivot?: boolean | undefined;
    };

/**
 * What a `<brk>` says, or `undefined` where its `id` is no row or column.
 * The attributes it leaves out are their schema defaults, which are `0`
 * for `id`, `min` and `max` and `false` for `man` (CT_Break; Schema
 * Central, datypic.com, read 2026-12-04) — so a bare `<brk/>` is a break
 * above the first row reaching the first column alone.
 */
function breakOf(attributes: readonly XmlAttribute[]): PageBreak | undefined {
  const read = (name: string) =>
    unsignedIntOf(getAttribute(attributes, name) ?? '0');
  const after = read('id');
  const from = read('min');
  const to = read('max');
  if (after === undefined || from === undefined || to === undefined)
    return undefined;
  return {
    after,
    from,
    to,
    manual: isTrue(getAttribute(attributes, 'man')),
    pivot: isTrue(getAttribute(attributes, 'pt')),
  };
}

/** What tells one break from another: two breaks alike are one break. */
const keyOf = (brk: PageBreak) =>
  `${brk.after}:${brk.from}:${brk.to}:${brk.manual ? 1 : 0}:${brk.pivot ? 1 : 0}`;

/**
 * The page breaks of `markup`, in order: each says the row or column it
 * falls after and how far across it reaches. A break xcelljs cannot read
 * is left out, and two breaks saying the same thing read as one.
 */
export function readBreaks(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): PageBreak[] {
  const seen = new Map<string, PageBreak>();
  for (const brk of marks(markup, bindings).brks) {
    const held = breakOf(brk.node.attributes);
    if (held !== undefined) seen.set(keyOf(held), held);
  }
  return [...seen.values()].sort(
    (a, b) => a.after - b.after || a.from - b.from,
  );
}

/** A `<brk>` as Excel writes one. */
const brkTag = (name: string, brk: PageBreak) =>
  `<${name} id="${brk.after}"${brk.from === 0 ? '' : ` min="${brk.from}"`}` +
  ` max="${brk.to}"${brk.manual ? ' man="1"' : ''}` +
  `${brk.pivot ? ' pt="1"' : ''}/>`;

/**
 * A `<rowBreaks>` or `<colBreaks>` holding `breaks`, or `''` for none.
 */
export function breaksMarkup(
  axis: AxisEdit['axis'],
  breaks: readonly PageBreak[],
  qualify: (local: string) => string,
): string {
  if (breaks.length === 0) return '';
  const element = qualify(breaksElement(axis));
  const brk = qualify('brk');
  const body = breaks.map((one) => brkTag(brk, one)).join('');
  const manual = breaks.filter((one) => one.manual).length;
  return (
    `<${element} count="${breaks.length}"` +
    ` manualBreakCount="${manual}">${body}</${element}>`
  );
}

/**
 * `markup` holding `breaks` and nothing else of xcelljs's, or `''` where
 * nothing is left to write. A break the element already says is left
 * exactly as it was written — its own attributes, `pt` among them, and
 * whatever is written around it — so only the breaks that come and go
 * are touched; one xcelljs cannot read is left alone and counted as it
 * stands. With no element yet, one is written afresh.
 */
export function writeBreaks(
  markup: string | undefined,
  axis: AxisEdit['axis'],
  breaks: readonly PageBreak[],
  ns: {
    readonly bindings: ReadonlyMap<string, string>;
    qualify: (local: string) => string;
  },
): string {
  if (markup === undefined || markup === '')
    return breaksMarkup(axis, breaks, (local) => ns.qualify(local));
  const { root, brks, others } = marks(markup, ns.bindings);
  const wanted = new Map(breaks.map((one) => [keyOf(one), one]));
  const edits: Edit[] = [];
  let count = 0;
  let manual = 0;
  for (const brk of brks) {
    const { node } = brk;
    const held = breakOf(node.attributes);
    // One xcelljs cannot read may be a break of its own; it is left
    // where it was written rather than taken for one of these.
    if (held !== undefined && !wanted.delete(keyOf(held))) {
      edits.push({ start: node.open.start, end: node.close.end, text: '' });
      continue;
    }
    count += 1;
    if (held?.manual ?? isTrue(getAttribute(node.attributes, 'man')))
      manual += 1;
  }
  for (const one of wanted.values()) {
    count += 1;
    if (one.manual) manual += 1;
  }
  if (count === 0 && others.length === 0 && !hasOwnAttributes(root)) return '';
  // The breaks it does not have yet go at the end, where Excel writes
  // one, spelled the way the element holding them is.
  const { open, close, name } = root.node;
  const colon = name.indexOf(':');
  const brk = (colon === -1 ? '' : name.slice(0, colon + 1)) + 'brk';
  const added = [...wanted.values()].map((one) => brkTag(brk, one)).join('');
  // Unlike a break that only follows an edit, a break written here is
  // one the caller asked for, so the counts are made to say so even
  // where the element left them out: a reader takes a missing `count`
  // for no breaks at all.
  const counts = [
    ['count', String(count)],
    ['manualBreakCount', String(manual)],
  ] as const;
  const tag = markup.slice(open.start, open.end);
  if (added === '' || close.start !== open.start) {
    if (added !== '')
      edits.push({ start: close.start, end: close.start, text: added });
    const counted = editTag(tag, counts);
    if (counted !== tag)
      edits.push({ start: open.start, end: open.end, text: counted });
  } else {
    // One written as a single tag is opened as it was written, so what
    // it says of itself stays; nothing can go inside it as it stands.
    const opened = editTag(`${tag.slice(0, -2)}>`, counts);
    edits.push({
      start: open.start,
      end: open.end,
      text: `${opened}${added}</${name}>`,
    });
  }
  return splice(markup, edits);
}

/**
 * The breaks to write, each said once and in order. A break falls after
 * `0` to one short of its axis — `0` is above the first row — and reaches
 * from `0` to one short of the other axis, the whole sheet unless it is
 * told otherwise. A reach that ends before it starts is written as it is
 * said: ExcelJS writes one for `addPageBreak(5, 2)` and Excel takes the
 * file without repairing it (16.115.2, 2026-12-04).
 */
export function checkPageBreaks(
  axis: 'row' | 'column',
  breaks: readonly PageBreakInput[],
  max: number,
  across: number,
  held: readonly PageBreak[] = [],
  others = 0,
): PageBreak[] {
  if (!Array.isArray(breaks))
    throw new TypeError(`${axis} page breaks must be an array`);
  // A break the sheet already holds goes back as it stands: it is kept
  // byte for byte, and refusing it would turn reading a file and adding
  // one break into an error — ExcelJS writes `max="16838"`, which is no
  // column of Excel's, and such a file is the one most often read here.
  const kept = new Set(held.map(keyOf));
  const seen = new Map<string, PageBreak>();
  // A counted loop, so that a hole in the array is a break that says
  // nothing rather than one nobody looks at.
  for (let at = 0; at < breaks.length; at++) {
    const said: PageBreakInput | undefined = breaks[at];
    if (typeof said === 'number' || said === undefined) {
      seen.set(
        ...entry(axis, max, across, kept, {
          after: said as number,
          from: 0,
          to: across - 1,
          manual: true,
          pivot: false,
        }),
      );
      continue;
    }
    if (said === null || typeof said !== 'object')
      throw new TypeError(
        `a ${axis} page break must be a ${axis} number or an object saying one`,
      );
    const manual = said.manual ?? true;
    const pivot = said.pivot ?? false;
    for (const [name, flag] of [
      ['manual', manual],
      ['pivot', pivot],
    ] as const)
      if (typeof flag !== 'boolean')
        throw new TypeError(`a page break's \`${name}\` must be true or false`);
    seen.set(
      ...entry(axis, max, across, kept, {
        after: said.after,
        from: said.from ?? 0,
        to: said.to ?? across - 1,
        manual,
        pivot,
      }),
    );
  }
  const out = [...seen.values()].sort(
    (a, b) => a.after - b.after || a.from - b.from,
  );
  // The breaks xcelljs cannot read stay in the element and are written
  // in its `count`, so Excel's limit is on them too.
  const total = out.length + others;
  if (total > MAX_PAGE_BREAKS)
    throw new XcellError(
      `a sheet holds ${MAX_PAGE_BREAKS} ${axis} page breaks, not ${total}`,
    );
  return out;
}

/**
 * How many `<brk>` elements of `markup` xcelljs cannot read: they are
 * left where they were written and counted as they stand, so they take
 * up room under Excel's limit.
 */
export function unreadableBreaks(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): number {
  return marks(markup, bindings).brks.filter(
    (brk) => breakOf(brk.node.attributes) === undefined,
  ).length;
}

/**
 * Whether a section holds a breaks element inside markup compatibility
 * (`mc:AlternateContent`), where xcelljs does not reach: reading it
 * would miss the breaks and writing would leave the sheet with two
 * breaks elements. Unlike {@link holdsControls}, which asks whether a
 * wrapper holds *nothing but* controls, this asks whether one holds the
 * element at all — a wrapper around both `<rowBreaks>` and `<colBreaks>`
 * puts each of them out of reach.
 */
export function holdsBreaks(
  markup: string,
  local: string,
  bindings: ReadonlyMap<string, string>,
): boolean {
  let root: Located;
  try {
    root = enter(new Map(bindings), outline(markup, MC_DEPTH));
  } catch {
    return false;
  }
  const reads = (element: Located): boolean =>
    localIn(element, NS_MAIN) === local ||
    // Only markup compatibility's own wrappers hold the choices.
    (localIn(element, NS_MC) !== undefined && children(element).some(reads));
  return reads(root);
}

/** `mc:AlternateContent` > `mc:Choice`/`mc:Fallback` > the element. */
const MC_DEPTH = 3;
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** One break by its key, looked over unless the sheet already holds it. */
function entry(
  axis: 'row' | 'column',
  max: number,
  across: number,
  kept: ReadonlySet<string>,
  brk: PageBreak,
): [string, PageBreak] {
  const key = keyOf(brk);
  if (kept.has(key)) return [key, brk];
  const { after } = brk;
  if (!Number.isInteger(after) || after < 0 || after >= max)
    throw new XcellError(
      `a ${axis} page break falls after ${axis} 0 to ${max - 1}, not ${String(after)}`,
    );
  const other = axis === 'row' ? 'column' : 'row';
  for (const [name, reach] of [
    ['from', brk.from],
    ['to', brk.to],
  ] as const)
    if (!Number.isInteger(reach) || reach < 0 || reach >= across)
      throw new XcellError(
        `a ${axis} page break reaches ${other} 0 to ${across - 1}, not \`${name}\` ${String(reach)}`,
      );
  return [key, brk];
}
