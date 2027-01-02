import type { Located } from './fragment';
import type { Spelling } from './namespace';

import { columnName } from '../model/address';
import { WriteError } from '../util/errors';
import { splice } from '../xml';
import { getAttribute, isTrue } from './attributes';
import {
  attributeList,
  childrenOf,
  editStartTag,
  element,
  insertChildren,
  is,
  rootOf,
} from './fragment';
import { outline } from './outline';
import { Scope } from './scope';

/**
 * The sheet's views (`<sheetViews>`): one per window the workbook opens
 * in, each saying how the sheet is shown there — what is frozen or
 * split, where it is scrolled to, the zoom, and what is drawn. Every
 * edit changes only what xcelljs models and keeps the rest of the
 * markup as written.
 */

/** A quarter of a view split in two directions. */
export type PaneCorner = 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight';

const CORNERS: readonly string[] = [
  'topLeft',
  'topRight',
  'bottomLeft',
  'bottomRight',
];

/** How a sheet is drawn in Page Break Preview or Page Layout. */
export type SheetLayout = 'normal' | 'pageBreakPreview' | 'pageLayout';

/** The split of a view: panes frozen in place, or panes that scroll. */
export interface SheetPane {
  /** Frozen panes keep their cells in view; a plain split scrolls each quarter. */
  readonly frozen: boolean;
  /**
   * Where the split is, left to right: the number of **columns** kept in
   * view when frozen, and twentieths of a point when not (CT_Pane).
   */
  readonly x: number;
  /** The same downwards: rows when frozen, twentieths of a point when not. */
  readonly y: number;
  /** The cell at the top left of the pane below and right of the split. */
  readonly topLeftCell: string | undefined;
  /** The quarter being worked in. */
  readonly active: PaneCorner;
}

/** Rows and columns kept in view above and left of the scrolling area. */
export interface Freeze {
  readonly rows: number;
  readonly columns: number;
}

/** One `<sheetView>`: how the sheet is shown in one window. */
export interface SheetView {
  /** Which of the workbook's views this one is for. */
  readonly workbookView: number;
  /** Whether this sheet's tab is the one picked in that window. */
  readonly selected: boolean;
  /** Columns running right to left. */
  readonly rightToLeft: boolean;
  readonly showGridLines: boolean;
  /** The row numbers and column letters down the side and across the top. */
  readonly showHeadings: boolean;
  /** The ruler, which only Page Layout draws. */
  readonly showRuler: boolean;
  /** Zoom of the current layout, as a percentage. */
  readonly zoom: number;
  /** Zoom of the normal layout, kept while another layout is shown. */
  readonly normalZoom: number;
  readonly layout: SheetLayout;
  /** The cell at the top left of the view, where nothing is split. */
  readonly topLeftCell: string | undefined;
  readonly pane: SheetPane | undefined;
  /** The cell being worked in, in the active pane. */
  readonly activeCell: string | undefined;
}

/**
 * A view to write: what is left out, or left `undefined`, is written as
 * the file's own default.
 */
export interface SheetViewInput {
  readonly workbookView?: number | undefined;
  readonly selected?: boolean | undefined;
  readonly rightToLeft?: boolean | undefined;
  readonly showGridLines?: boolean | undefined;
  readonly showHeadings?: boolean | undefined;
  readonly showRuler?: boolean | undefined;
  readonly zoom?: number | undefined;
  readonly normalZoom?: number | undefined;
  readonly layout?: SheetLayout | undefined;
  readonly topLeftCell?: string | undefined;
  readonly pane?:
    | {
        readonly frozen?: boolean | undefined;
        readonly x?: number | undefined;
        readonly y?: number | undefined;
        readonly topLeftCell?: string | undefined;
        readonly active?: PaneCorner | undefined;
      }
    | undefined;
  readonly activeCell?: string | undefined;
}

/** Every `<sheetView>` of the sheet, in file order. */
export function readSheetViews(
  markup: string | undefined,
  ns: Spelling,
): SheetView[] {
  if (!markup) return [];
  return childrenOf(rootOf(markup, 3, ns))
    .filter((child) => is(child, 'sheetView'))
    .map((child) => {
      const attributes = child.node.attributes;
      const shown = (name: string) => {
        const value = getAttribute(attributes, name);
        return value === undefined || isTrue(value);
      };
      const zoom = (name: string) => {
        const value = getAttribute(attributes, name);
        return value === undefined ? 100 : Number(value);
      };
      const written = childrenOf(child).find((one) => is(one, 'pane'));
      const state = written && getAttribute(written.node.attributes, 'state');
      const pane: SheetPane | undefined = written && {
        frozen: state === 'frozen' || state === 'frozenSplit',
        x: Number(getAttribute(written.node.attributes, 'xSplit') ?? 0),
        y: Number(getAttribute(written.node.attributes, 'ySplit') ?? 0),
        topLeftCell: getAttribute(written.node.attributes, 'topLeftCell'),
        active: cornerOf(getAttribute(written.node.attributes, 'activePane')),
      };
      const active = pane?.active ?? 'topLeft';
      // The cell being worked in is the one the active pane's selection
      // names; the other panes keep their own, which nothing here says.
      const selection = childrenOf(child).find(
        (one) =>
          is(one, 'selection') &&
          (getAttribute(one.node.attributes, 'pane') ?? 'topLeft') === active,
      );
      const layout = getAttribute(attributes, 'view');
      return {
        workbookView: Number(getAttribute(attributes, 'workbookViewId') ?? 0),
        selected: isTrue(getAttribute(attributes, 'tabSelected') ?? '0'),
        rightToLeft: isTrue(getAttribute(attributes, 'rightToLeft') ?? '0'),
        showGridLines: shown('showGridLines'),
        showHeadings: shown('showRowColHeaders'),
        showRuler: shown('showRuler'),
        zoom: zoom('zoomScale'),
        normalZoom: zoom('zoomScaleNormal'),
        layout:
          layout === 'pageBreakPreview' || layout === 'pageLayout'
            ? layout
            : 'normal',
        topLeftCell: getAttribute(attributes, 'topLeftCell'),
        pane,
        activeCell:
          selection && getAttribute(selection.node.attributes, 'activeCell'),
      };
    });
}

/**
 * The sheet's views with its tab picked in none of them, or `undefined`
 * where it is picked in none already. Nothing else of a view is touched.
 */
export function unpickedViews(
  markup: string | undefined,
  ns: Spelling,
): string | undefined {
  if (!markup) return undefined;
  const edits = childrenOf(rootOf(markup, 3, ns)).flatMap((child) => {
    const { attributes, open } = child.node;
    if (
      !is(child, 'sheetView') ||
      !isTrue(getAttribute(attributes, 'tabSelected') ?? '0')
    )
      return [];
    const text = editStartTag(
      markup.slice(open.start, open.end),
      new Map([['tabSelected', undefined]]),
    );
    return [{ start: open.start, end: open.end, text }];
  });
  return edits.length === 0 ? undefined : splice(markup, edits);
}

/**
 * The sheet's views with the first one frozen as asked (or unfrozen for
 * `undefined`), which is how both `frozen` setters say it: freezing is a
 * view's pane, so one writer says the whole of `<sheetViews>`.
 */
export function frozenViews(
  held: readonly SheetView[],
  freeze: Freeze | undefined,
): SheetViewInput[] | undefined {
  const pane = freezePane(freeze);
  // Nothing to freeze and nothing frozen: there is nothing to say, so the
  // views are not written at all and a plain split stays where it is.
  if (pane === undefined && held[0]?.pane?.frozen !== true) return undefined;
  // The cell being worked in is the first unfrozen one, as Excel has it;
  // unfreezing leaves the cell where it was.
  const first: SheetViewInput = {
    ...(held[0] ?? {}),
    pane,
    activeCell: pane?.topLeftCell ?? held[0]?.activeCell,
  };
  return [first, ...held.slice(1)];
}

/** The `<pane>` of a view frozen that way, as Excel writes one. */
function freezePane(freeze: Freeze | undefined): SheetViewInput['pane'] {
  if (freeze === undefined || freeze.rows + freeze.columns === 0)
    return undefined;
  const { rows, columns } = freeze;
  return {
    frozen: true,
    x: columns,
    y: rows,
    topLeftCell: `${columnName(columns + 1)}${rows + 1}`,
    // Excel's own: with only columns frozen the top right is worked in.
    active: rows && columns ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight',
  };
}

/** What the first view's pane holds in place, or `undefined`. */
export function frozenOf(views: readonly SheetView[]): Freeze | undefined {
  const pane = views[0]?.pane;
  return pane?.frozen ? { rows: pane.y, columns: pane.x } : undefined;
}

function cornerOf(written: string | undefined): PaneCorner {
  return CORNERS.includes(written ?? '') ? (written as PaneCorner) : 'topLeft';
}

/**
 * `<sheetViews>` saying what those views say. A view the sheet already
 * has is edited where it stands — its attributes, its `<pane>` and the
 * selection of the active pane — so anything else it holds stays;
 * further views are added and the ones past the end go. Views that say
 * nothing at all leave no `<sheetViews>` behind.
 */
export function writeSheetViews(
  markup: string | undefined,
  ns: Spelling,
  views: readonly SheetViewInput[],
): string {
  if (!markup) {
    const written = views.map((view) => newView(Scope.of(ns), view)).join('');
    return written
      ? element(Scope.of(ns), 'sheetViews', '', () => written)
      : '';
  }
  const root = rootOf(markup, 3, ns);
  const held = childrenOf(root).filter((child) => is(child, 'sheetView'));
  // CT_SheetViews wants a view, so with none left there is no element to
  // write — and whatever else it holds would go with it. Asked before
  // anything is written, so a refusal leaves the sheet byte for byte.
  if (views.length === 0 && childrenOf(root).length > held.length)
    throw new WriteError(
      'cannot take every sheet view off: <sheetViews> holds elements xcelljs does not model, which would go with it',
    );
  // Back to front, so the places of the ones before stay where they are.
  let out = markup;
  for (let at = held.length - 1; at >= 0; at--) {
    const view = held[at]!;
    const { start, end } = {
      start: view.node.open.start,
      end: view.node.close.end,
    };
    const input = views[at];
    out =
      out.slice(0, start) +
      (input === undefined
        ? ''
        : editView(out.slice(start, end), view.scope, input)) +
      out.slice(end);
  }
  const added = views
    .slice(held.length)
    .map((view) => newView(root.scope, view))
    .join('');
  if (added) {
    // After the views already there and before anything else, which is
    // where CT_SheetViews has them (sheetView, then extLst).
    const now = rootOf(out, 3, ns);
    const next = childrenOf(now).find((child) => !is(child, 'sheetView'));
    out =
      next === undefined
        ? insertChildren(out, now.node, added)
        : out.slice(0, next.node.open.start) +
          added +
          out.slice(next.node.open.start);
  }
  // An empty `<sheetViews>` is not allowed (CT_SheetViews wants one).
  return outline(out, 1).children.length > 0 ? out : '';
}

/** The markup of one `<sheetView>` with what the input says written on it. */
function editView(markup: string, scope: Scope, input: SheetViewInput): string {
  const start = outline(markup, 0);
  let out =
    editStartTag(
      markup.slice(start.open.start, start.open.end),
      viewAttributes(input),
    ) + markup.slice(start.open.end);
  const held = { node: outline(out, 1), scope };
  const children = childrenOf(held);
  const pane = children.find((one) => is(one, 'pane'));
  // The selections of panes the view no longer has say nothing. The ones
  // whose panes are still there keep what they say — only the pane being
  // worked in is told which cell that is, below.
  const corners = cornersOf(input.pane);
  const edits = children
    .filter((one) => is(one, 'selection') && !corners.has(selectionCorner(one)))
    .map((one) => ({
      start: one.node.open.start,
      end: one.node.close.end,
      text: '',
    }));
  if (pane !== undefined)
    edits.push(
      input.pane === undefined
        ? { start: pane.node.open.start, end: pane.node.close.end, text: '' }
        : {
            start: pane.node.open.start,
            end: pane.node.open.end,
            text: editStartTag(
              out.slice(pane.node.open.start, pane.node.open.end),
              paneAttributes(
                input.pane,
                getAttribute(pane.node.attributes, 'state'),
              ),
            ),
          },
    );
  out = splice(out, edits);
  // CT_SheetView's order: pane, selection, pivotSelection, extLst — so a
  // pane the view did not have goes in before everything else, and it is
  // given a selection of its own, as ExcelJS writes one.
  const fresh = pane === undefined ? input.pane : undefined;
  if (fresh !== undefined)
    out = insertChildren(out, outline(out, 0), paneMarkup(scope, fresh), true);
  out = putSelection(
    out,
    scope,
    input.pane?.active ?? 'topLeft',
    input.activeCell,
    fresh !== undefined,
  );
  return collapsed(out);
}

/** The corners a view with that split has panes in. */
function cornersOf(pane: SheetViewInput['pane']): ReadonlySet<PaneCorner> {
  if (pane === undefined) return new Set<PaneCorner>(['topLeft']);
  const corners = new Set<PaneCorner>(['topLeft', pane.active ?? 'topLeft']);
  if (pane.x) corners.add('topRight');
  if (pane.y) corners.add('bottomLeft');
  if (pane.x && pane.y) corners.add('bottomRight');
  return corners;
}

/** The corner a `<selection>` is of; one naming no pane is of the top left. */
function selectionCorner(selection: Located): PaneCorner {
  return cornerOf(getAttribute(selection.node.attributes, 'pane'));
}

/** The element written as one tag when nothing is left inside it. */
function collapsed(markup: string): string {
  const node = outline(markup, 0);
  return node.open !== node.close &&
    markup.slice(node.open.end, node.close.start) === ''
    ? `${markup.slice(0, node.open.end - 1)}/>`
    : markup;
}

/**
 * The view's markup with the selection of `corner` naming that cell. A
 * selection already there keeps everything else it says, so the ranges
 * picked in it stay; it is taken off when nothing is left for it to say.
 * `sqref` and `activeCellId` go with the cell — an index into ranges
 * that are no longer there would name nothing.
 */
function putSelection(
  markup: string,
  scope: Scope,
  corner: PaneCorner,
  activeCell: string | undefined,
  add: boolean,
): string {
  const root = outline(markup, 1);
  const children = childrenOf({ node: root, scope });
  const found = children.find(
    (one) => is(one, 'selection') && selectionCorner(one) === corner,
  );
  if (found === undefined) {
    if (activeCell === undefined && !add) return markup;
    const selection = selectionMarkup(scope, corner, activeCell);
    const last = children.filter(
      (one) => is(one, 'pane') || is(one, 'selection'),
    );
    const before = last[last.length - 1];
    return before === undefined
      ? insertChildren(markup, root, selection, true)
      : markup.slice(0, before.node.close.end) +
          selection +
          markup.slice(before.node.close.end);
  }
  const { open, close } = found.node;
  // The cell it already names is the cell it is being told to name.
  if (getAttribute(found.node.attributes, 'activeCell') === activeCell)
    return markup;
  const tag = editStartTag(
    markup.slice(open.start, open.end),
    new Map([
      ['activeCell', activeCell],
      ['sqref', activeCell],
      ['activeCellId', undefined],
    ]),
  );
  // A selection left saying nothing at all is not worth keeping.
  return /^<[^\s/>]+\s+[^\s/>]/.test(tag)
    ? markup.slice(0, open.start) + tag + markup.slice(open.end)
    : markup.slice(0, open.start) + markup.slice(close.end);
}

/** A `<sheetView>` the sheet does not have yet. */
function newView(scope: Scope, input: SheetViewInput): string {
  const attributes = attributeList(viewAttributes(input));
  const inner = (held: Scope) =>
    input.pane === undefined
      ? input.activeCell === undefined
        ? ''
        : selectionMarkup(held, 'topLeft', input.activeCell)
      : paneMarkup(held, input.pane) +
        selectionMarkup(held, input.pane.active ?? 'topLeft', input.activeCell);
  // A view with nothing inside it is written as one tag, as Excel writes it.
  return inner(scope.element('sheetView').inner)
    ? element(scope, 'sheetView', attributes, inner)
    : element(scope, 'sheetView', attributes);
}

/** What a view's start tag says, by attribute name. */
function viewAttributes(
  input: SheetViewInput,
): ReadonlyMap<string, string | undefined> {
  const off = (shown: boolean | undefined) =>
    shown === false ? '0' : undefined;
  const zoom = (given: number | undefined) =>
    given === undefined || given === 100 ? undefined : String(given);
  return new Map([
    ['workbookViewId', String(input.workbookView ?? 0)],
    ['tabSelected', input.selected ? '1' : undefined],
    ['rightToLeft', input.rightToLeft ? '1' : undefined],
    ['showRuler', off(input.showRuler)],
    ['showRowColHeaders', off(input.showHeadings)],
    ['showGridLines', off(input.showGridLines)],
    ['zoomScale', zoom(input.zoom)],
    ['zoomScaleNormal', zoom(input.normalZoom)],
    [
      'view',
      input.layout === undefined || input.layout === 'normal'
        ? undefined
        : input.layout,
    ],
    ['topLeftCell', input.topLeftCell],
  ]);
}

/** What a `<pane>` says, by attribute name. */
function paneAttributes(
  pane: NonNullable<SheetViewInput['pane']>,
  state: string | undefined,
): ReadonlyMap<string, string | undefined> {
  const corner = pane.active ?? 'topLeft';
  return new Map([
    ['xSplit', pane.x ? String(pane.x) : undefined],
    ['ySplit', pane.y ? String(pane.y) : undefined],
    ['topLeftCell', pane.topLeftCell],
    ['activePane', corner === 'topLeft' ? undefined : corner],
    // A pane the file calls `frozenSplit` is frozen and keeps that word.
    [
      'state',
      pane.frozen
        ? state === 'frozenSplit'
          ? 'frozenSplit'
          : 'frozen'
        : undefined,
    ],
  ]);
}

function paneMarkup(
  scope: Scope,
  pane: NonNullable<SheetViewInput['pane']>,
): string {
  return element(scope, 'pane', attributeList(paneAttributes(pane, undefined)));
}

function selectionMarkup(
  scope: Scope,
  corner: PaneCorner,
  activeCell: string | undefined,
): string {
  return element(
    scope,
    'selection',
    attributeList(
      new Map([
        ['pane', corner === 'topLeft' ? undefined : corner],
        ['activeCell', activeCell],
        ['sqref', activeCell],
      ]),
    ),
  );
}
