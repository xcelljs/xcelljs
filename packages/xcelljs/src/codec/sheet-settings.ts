import type { Color } from '../model/style';
import type { Spelling } from './namespace';

import { parseRange } from '../model/address';
import { escapeAttribute } from '../xml';
import { splice } from '../xml';
import { getAttribute, isTrue } from './attributes';
import {
  attributeList,
  childrenOf,
  editStartTag,
  element,
  firstChild,
  insertChildren,
  is,
  rootOf,
} from './fragment';
import { outline } from './outline';
import { Scope } from './scope';
import { parseColor } from './style-xml';
import { setAttribute } from './styles';

/**
 * Small top-level worksheet elements xcelljs edits in place: the
 * autofilter range and the outline summary position (`<sheetPr>`). Each
 * reads the current markup and returns new markup, changing only what it
 * models and keeping everything else as written. The sheet's views, panes
 * included, are `codec/sheet-views.ts`.
 */

/** The autofilter range, or `undefined` when there is none. */
export function readAutoFilter(markup: string | undefined): string | undefined {
  return markup && getAttribute(outline(markup, 0).attributes, 'ref');
}

/**
 * `<autoFilter>` over `ref`, or `''` to remove it. A new range takes the
 * old one's filter criteria (`<filterColumn>`, `<sortState>`) with it, as
 * their column positions would not line up; the same range again changes
 * nothing, and other attributes and children stay either way.
 */
export function writeAutoFilter(
  markup: string | undefined,
  ns: Spelling,
  ref: string | undefined,
): string {
  if (!ref) return '';
  if (!markup)
    return element(
      Scope.of(ns),
      'autoFilter',
      ` ref="${escapeAttribute(ref)}"`,
    );
  const root = rootOf(markup, 1, ns);
  const { open } = root.node;
  // The filter is already over these cells, so nothing about it changes
  // — not even the reference, which a file may spell `$A$1:$B$3`.
  if (sameCells(getAttribute(root.node.attributes, 'ref'), ref)) return markup;
  return splice(markup, [
    {
      start: open.start,
      end: open.end,
      text: setAttribute(markup.slice(open.start, open.end), 'ref', ref),
    },
    ...childrenOf(root)
      .filter((c) => is(c, 'filterColumn') || is(c, 'sortState'))
      .map(({ node }) => ({
        start: node.open.start,
        end: node.close.end,
        text: '',
      })),
  ]);
}

/** Whether two references name the same rectangle, `$` and all. */
function sameCells(a: string | undefined, b: string): boolean {
  if (a === b) return true;
  // A file's reference may name no cells, or none at all.
  const one = a === undefined ? undefined : parseRange(a);
  if (one === undefined) return false;
  // `b` is a reference the core itself wrote out.
  const other = parseRange(b)!;
  return (
    one.top === other.top &&
    one.left === other.left &&
    one.bottom === other.bottom &&
    one.right === other.right
  );
}

/** Where outline (group) summary rows and columns sit. */
export interface OutlineSummary {
  /** Summary rows below their detail rows (Excel's default). */
  readonly below: boolean;
  /** Summary columns right of their detail columns (Excel's default). */
  readonly right: boolean;
}

export function readOutlineSummary(
  markup: string | undefined,
  ns: Spelling,
): OutlineSummary {
  const pr = markup
    ? firstChild(rootOf(markup, 1, ns), 'outlinePr')
    : undefined;
  const flag = (name: string) => {
    const value = pr && getAttribute(pr.node.attributes, name);
    return value === undefined || isTrue(value);
  };
  return { below: flag('summaryBelow'), right: flag('summaryRight') };
}

/**
 * `<sheetPr>` with `<outlinePr>`'s summary attributes set. Other attributes
 * and children stay.
 */
export function writeOutlineSummary(
  markup: string | undefined,
  ns: Spelling,
  summary: OutlineSummary,
): string {
  return writeSheetPrChild(
    markup,
    ns,
    'outlinePr',
    new Map([
      ['summaryBelow', summary.below ? '1' : '0'],
      ['summaryRight', summary.right ? '1' : '0'],
    ]),
  );
}

/** The colour of the sheet's tab (`<sheetPr><tabColor>`), or `undefined`. */
export function readTabColor(
  markup: string | undefined,
  ns: Spelling,
): Color | undefined {
  const child = markup
    ? firstChild(rootOf(markup, 1, ns), 'tabColor')
    : undefined;
  return child && parseColor(child.node);
}

/** Every attribute CT_Color may carry, so a new colour clears the old one's. */
const COLOR_ATTRIBUTES = ['auto', 'indexed', 'rgb', 'theme', 'tint'] as const;

/**
 * `<sheetPr>` with the tab coloured, or with no `<tabColor>` at all for
 * `undefined`. Everything else in `<sheetPr>` stays as written.
 */
export function writeTabColor(
  markup: string | undefined,
  ns: Spelling,
  color: Color | undefined,
): string {
  const text = (value: string | number | boolean | undefined) =>
    value === undefined
      ? undefined
      : typeof value === 'boolean'
        ? value
          ? '1'
          : '0'
        : String(value);
  return writeSheetPrChild(
    markup,
    ns,
    'tabColor',
    new Map(COLOR_ATTRIBUTES.map((name) => [name, text(color?.[name])])),
  );
}

/** CT_SheetPr's children, in order. */
const SHEET_PR_CHILDREN = ['tabColor', 'outlinePr', 'pageSetUpPr'] as const;
type SheetPrChild = (typeof SHEET_PR_CHILDREN)[number];

/** The attributes of a child of `<sheetPr>` (`pageSetUpPr`, …). */
export function readSheetPrChild(
  markup: string | undefined,
  ns: Spelling,
  local: SheetPrChild,
): ReadonlyMap<string, string> {
  const child = markup ? firstChild(rootOf(markup, 1, ns), local) : undefined;
  return new Map(child?.node.attributes.map((a) => [a.name, a.value]));
}

/**
 * `<sheetPr>` with attributes of one child set (or removed, for
 * `undefined`). A missing child goes in CT_SheetPr order; the other
 * attributes and children stay. A child left with **no** attributes goes
 * too — `<tabColor/>` is not "no tab colour" — and `<sheetPr>` with
 * nothing left inside it goes with it.
 */
export function writeSheetPrChild(
  markup: string | undefined,
  ns: Spelling,
  local: SheetPrChild,
  changes: ReadonlyMap<string, string | undefined>,
): string {
  const newChild = (scope: Scope) =>
    attributeList(changes) ? element(scope, local, attributeList(changes)) : '';
  if (!markup) {
    const child = newChild(Scope.of(ns));
    return child ? element(Scope.of(ns), 'sheetPr', '', () => child) : '';
  }
  const root = rootOf(markup, 1, ns);
  const found = firstChild(root, local);
  if (found) {
    const { open, close } = found.node;
    if (emptied(found.node.attributes, changes))
      return withoutChild(markup, ns, open.start, close.end);
    const tag = editStartTag(markup.slice(open.start, open.end), changes);
    return markup.slice(0, open.start) + tag + markup.slice(open.end);
  }
  const xml = newChild(root.scope);
  // After the last present child that comes before it.
  const before = SHEET_PR_CHILDREN.slice(0, SHEET_PR_CHILDREN.indexOf(local));
  const previous = childrenOf(root)
    .filter((c) => before.some((name) => is(c, name)))
    .pop()?.node;
  if (previous)
    return (
      markup.slice(0, previous.close.end) +
      xml +
      markup.slice(previous.close.end)
    );
  return insertChildren(markup, root.node, xml, true);
}

/**
 * Whether the changes leave the child with no attributes at all. A
 * namespace declaration is not one of them: it is there for the element's
 * own name, so `<s:tabColor xmlns:s="…" rgb="…"/>` is emptied by taking
 * the colour off, and keeping it would leave a `<tabColor>` that reads
 * back as the automatic colour rather than as no colour at all.
 */
function emptied(
  attributes: readonly { readonly name: string }[],
  changes: ReadonlyMap<string, string | undefined>,
): boolean {
  for (const value of changes.values()) if (value !== undefined) return false;
  return attributes.every(
    (a) =>
      a.name === 'xmlns' || a.name.startsWith('xmlns:') || changes.has(a.name),
  );
}

/**
 * `<sheetPr>` without the child at `[start, end)`. The element itself
 * goes only when nothing is left inside it — a comment there keeps it,
 * since dropping it would lose what the file says.
 */
function withoutChild(
  markup: string,
  ns: Spelling,
  start: number,
  end: number,
): string {
  const left = markup.slice(0, start) + markup.slice(end);
  const root = rootOf(left, 1, ns);
  const { open, close, attributes } = root.node;
  // `<sheetPr>` held a child a moment ago, so it is never self-closing here.
  const inside = left.slice(open.end, close.start);
  return attributes.length === 0 && inside === '' ? '' : left;
}
