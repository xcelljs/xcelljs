import type {
  PaneCorner,
  SheetView,
  SheetViewLike,
  WindowVisibility,
  WorkbookView,
  WorkbookViewLike,
} from '@xcelljs/core';

import { XcellError, columnName } from '@xcelljs/core';

/**
 * A sheet's views the ExcelJS way (`ws.views`): one object per window,
 * with the split written flat on it (`state`, `xSplit`, `ySplit`) and
 * what is drawn beside it. The core says the same thing with a `pane`
 * of its own, so this is the shape being carried across.
 */

/** What every view says, whatever its state (ExcelJS's `WorksheetViewCommon`). */
export interface ViewCommon {
  workbookViewId: number;
  rightToLeft: boolean;
  showRuler: boolean;
  showRowColHeaders: boolean;
  showGridLines: boolean;
  zoomScale: number;
  zoomScaleNormal: number;
  activeCell?: string;
}

/** A view with nothing split. */
export interface ViewNormal {
  state: 'normal';
  style?: 'pageBreakPreview' | 'pageLayout';
  /**
   * The cell the view is scrolled to. ExcelJS drops this one where the
   * view is not split; compat writes it (apps/docs/migration.md).
   */
  topLeftCell?: string;
}

/** A view with rows or columns frozen in place. */
export interface ViewFrozen {
  state: 'frozen';
  /** ExcelJS declares only this one here, though a file may say either. */
  style?: 'pageBreakPreview';
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
}

/** A view split into panes that scroll on their own. */
export interface ViewSplit {
  state: 'split';
  style?: 'pageBreakPreview' | 'pageLayout';
  /** Twentieths of a point from the left, as the file counts them. */
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
  activePane?: PaneCorner;
}

/** A view as ExcelJS reads one back. */
export type ViewModel = ViewCommon & (ViewNormal | ViewFrozen | ViewSplit);

/** A view as ExcelJS takes one: everything may be left out. */
export type ViewLike = Partial<ViewCommon> &
  Partial<ViewNormal | ViewFrozen | ViewSplit> & {
    /** Whether this sheet's tab is the one picked in that window. */
    tabSelected?: boolean;
    state?: 'normal' | 'frozen' | 'split';
    style?: 'pageBreakPreview' | 'pageLayout';
    xSplit?: number;
    ySplit?: number;
    topLeftCell?: string;
    activePane?: PaneCorner;
  };

/** What a view may say; anything else is refused by name. */
const VIEW_KEYS: readonly string[] = [
  'workbookViewId',
  'rightToLeft',
  'state',
  'showRuler',
  'showRowColHeaders',
  'showGridLines',
  'zoomScale',
  'zoomScaleNormal',
  'xSplit',
  'ySplit',
  'topLeftCell',
  'activePane',
  'activeCell',
  'style',
  'tabSelected',
];

/** `{topLeftCell}` where there is one, and nothing where there is not. */
function cellOf(cell: string | undefined): { topLeftCell?: string } {
  return cell === undefined ? {} : { topLeftCell: cell };
}

/** One view of the core's, as ExcelJS hands it back. */
export function fromCoreView(view: SheetView): ViewModel {
  const { pane } = view;
  return {
    workbookViewId: view.workbookView,
    rightToLeft: view.rightToLeft,
    state: (pane === undefined
      ? 'normal'
      : pane.frozen
        ? 'frozen'
        : 'split') as 'normal',
    ...(pane === undefined ? {} : { xSplit: pane.x, ySplit: pane.y }),
    // The pane's cell where there is a pane, and the view's own where
    // there is none — ExcelJS reads only the pane's, and gives nothing
    // for a view that is not split.
    ...cellOf(pane?.topLeftCell ?? view.topLeftCell),
    ...(pane !== undefined && !pane.frozen ? { activePane: pane.active } : {}),
    showRuler: view.showRuler,
    showRowColHeaders: view.showHeadings,
    showGridLines: view.showGridLines,
    zoomScale: view.zoom,
    zoomScaleNormal: view.normalZoom,
    ...(view.activeCell === undefined ? {} : { activeCell: view.activeCell }),
    // ExcelJS declares only `pageBreakPreview` on a frozen view, and a
    // file may say `pageLayout` there all the same; what the file says
    // is what is given (apps/docs/migration.md).
    ...(view.layout === 'normal'
      ? {}
      : { style: view.layout as 'pageBreakPreview' }),
  };
}

/** The first cell below and right of a freeze. */
function pastFreeze(x: number, y: number): string {
  return `${columnName(x + 1)}${y + 1}`;
}

/**
 * One ExcelJS view as the core takes it. `held` is the view the sheet has
 * at that place: what ExcelJS's shape cannot say — the tab being picked,
 * and the cell a split view is scrolled to — is carried from it, since
 * dropping it would lose what the file says (apps/docs/migration.md).
 */
export function toCoreView(
  given: ViewLike,
  at: number,
  held?: SheetView,
): SheetViewLike {
  if (given === null || typeof given !== 'object')
    throw new XcellError(`a worksheet view must be an object: view ${at}`);
  const others = Object.keys(given).filter((key) => !VIEW_KEYS.includes(key));
  if (others.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${others
        .map((key) => `\`${key}\``)
        .join(
          ', ',
        )} on a worksheet view yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  const common: SheetViewLike = {
    ...(given.workbookViewId === undefined
      ? {}
      : { workbookView: given.workbookViewId }),
    ...(given.tabSelected === undefined
      ? held?.selected
        ? { selected: true }
        : {}
      : { selected: given.tabSelected }),
    ...(given.rightToLeft === undefined
      ? {}
      : { rightToLeft: given.rightToLeft }),
    ...(given.showGridLines === undefined
      ? {}
      : { showGridLines: given.showGridLines }),
    ...(given.showRowColHeaders === undefined
      ? {}
      : { showHeadings: given.showRowColHeaders }),
    ...(given.showRuler === undefined ? {} : { showRuler: given.showRuler }),
    ...(given.zoomScale === undefined ? {} : { zoom: given.zoomScale }),
    ...(given.zoomScaleNormal === undefined
      ? {}
      : { normalZoom: given.zoomScaleNormal }),
    ...(given.style === undefined ? {} : { layout: given.style }),
    ...(given.activeCell === undefined ? {} : { activeCell: given.activeCell }),
  };
  const x = given.xSplit ?? 0;
  const y = given.ySplit ?? 0;
  // A split view's `topLeftCell` is the pane's in ExcelJS's shape, so the
  // view's own is nothing it can say; the file keeps it.
  const scrolled =
    held?.topLeftCell === undefined ? {} : { topLeftCell: held.topLeftCell };
  if (given.state === 'frozen') {
    const was = held?.pane;
    // A view read from the sheet names the first cell past its freeze.
    // Where the freeze has moved since, that is not a place it was
    // scrolled to, and would show rows of the freeze twice.
    const told =
      was !== undefined &&
      (was.x !== x || was.y !== y) &&
      given.topLeftCell === pastFreeze(was.x, was.y)
        ? undefined
        : given.topLeftCell;
    return {
      ...common,
      ...scrolled,
      pane: {
        frozen: true,
        x,
        y,
        // ExcelJS names the first cell below and right of the freeze
        // when nothing else is named.
        topLeftCell: told ?? pastFreeze(x, y),
        // Its own rule, which leaves a freeze with no columns at the
        // bottom left (measured 4.4.0, 2026-11-30).
        active: x && y ? 'bottomRight' : x ? 'topRight' : 'bottomLeft',
      },
    };
  }
  if (given.state === 'split')
    return {
      ...common,
      ...scrolled,
      pane: {
        frozen: false,
        x,
        y,
        ...(given.topLeftCell === undefined
          ? {}
          : { topLeftCell: given.topLeftCell }),
        active: given.activePane ?? 'topLeft',
      },
    };
  // Anything else is a normal view, as ExcelJS reads it. Where ExcelJS
  // drops the cell such a view is scrolled to, the core writes it.
  return {
    ...common,
    ...(given.topLeftCell === undefined
      ? {}
      : { topLeftCell: given.topLeftCell }),
  };
}

/**
 * A workbook's windows the ExcelJS way (`wb.views`): one object per
 * window, with the window's place and size written flat on it. The core
 * says the same thing and a few things more — how wide the tab bar is,
 * whether the window is minimized, which scroll bars it draws — which
 * ExcelJS cannot say and compat carries across rather than losing.
 */

/** A window as ExcelJS reads one back. */
export interface BookViewModel {
  x: number;
  y: number;
  width: number;
  height: number;
  visibility: WindowVisibility;
  activeTab?: number;
  firstSheet?: number;
}

/** A window as ExcelJS takes one: everything may be left out. */
export interface BookViewLike {
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  visibility?: WindowVisibility;
  activeTab?: number;
  firstSheet?: number;
}

/** What a window may say; anything else is refused by name. */
const BOOK_VIEW_KEYS: readonly string[] = [
  'x',
  'y',
  'width',
  'height',
  'visibility',
  'activeTab',
  'firstSheet',
];

/** What the core carries that ExcelJS's shape cannot say. */
const BOOK_VIEW_KEPT = [
  'tabRatio',
  'minimized',
  'showHorizontalScroll',
  'showVerticalScroll',
  'showSheetTabs',
  'autoFilterDateGrouping',
] as const;

/**
 * One window of the core's, as ExcelJS hands it back: what the file does
 * not say is filled in with what ExcelJS reads for it — nothing for the
 * tab picked and the first tab shown, and `0`, `25000`, `10000` and
 * `visible` for the rest (measured 4.4.0, 2026-12-01).
 */
export function fromCoreBookView(view: WorkbookView): BookViewModel {
  return {
    x: view.x ?? 0,
    y: view.y ?? 0,
    width: view.width ?? 25000,
    height: view.height ?? 10000,
    visibility: view.visibility ?? 'visible',
    ...(view.activeTab === undefined ? {} : { activeTab: view.activeTab }),
    ...(view.firstSheet === undefined ? {} : { firstSheet: view.firstSheet }),
  };
}

/**
 * The windows a caller hands over, read once each: own keys stay own
 * keys, so a window saying something it should not is still refused by
 * name, and what a class says through a getter is read here and kept
 * where nothing asks that getter again.
 */
export function toldBookViews(views: readonly BookViewLike[]): BookViewLike[] {
  if (!Array.isArray(views))
    throw new XcellError('workbook views must be an array');
  return views.map(toldBookView);
}

function toldBookView(given: BookViewLike): BookViewLike {
  if (given === null || typeof given !== 'object') return given;
  const told: Record<string, unknown> = {};
  const held = given as unknown as Record<string, unknown>;
  // Its own keys stay its own, and stay as plain or as hidden as they
  // were, so reading a window already read says the same thing again.
  for (const [key, how] of Object.entries(
    Object.getOwnPropertyDescriptors(given),
  ))
    Object.defineProperty(told, key, {
      value: held[key],
      enumerable: how.enumerable === true,
      writable: true,
      configurable: true,
    });
  for (const key of BOOK_VIEW_KEYS)
    if (!(key in told) && held[key] !== undefined)
      // Said somewhere else — a class of the window's, a getter, a
      // proxy — and read here, the once. Not a key of its own, as it
      // was not one of the given window's: what a window may say is
      // checked by name over those.
      Object.defineProperty(told, key, {
        value: held[key],
        enumerable: false,
        writable: true,
        configurable: true,
      });
  return told as BookViewLike;
}

/**
 * One window as ExcelJS hands back what it was told: read from the
 * reading above by name, so a value a class said through a getter is
 * given back as plainly as one written on the window itself.
 */
export function saidBookView(told: BookViewLike): BookViewLike {
  const held = told as unknown as Record<string, unknown>;
  const said: Record<string, unknown> = {};
  for (const key of BOOK_VIEW_KEYS)
    if (held[key] !== undefined) said[key] = held[key];
  return said as BookViewLike;
}

/**
 * One ExcelJS window as the core takes it. ExcelJS writes a window's
 * place and size whatever it was given, falling back to `0`, `12000` and
 * `24000` — not the numbers it reads with — and says nothing of a window
 * that is visible (measured 4.4.0, 2026-12-01). `held` is the window the
 * workbook has at that place: what ExcelJS's shape cannot say is carried
 * from it, since dropping it would lose what the file says
 * (apps/docs/migration.md).
 */
export function toCoreBookView(
  given: BookViewLike,
  at: number,
  held?: WorkbookView,
): WorkbookViewLike {
  if (given === null || typeof given !== 'object')
    throw new XcellError(`a workbook view must be an object: view ${at}`);
  const others = Object.keys(given).filter(
    (key) => !BOOK_VIEW_KEYS.includes(key),
  );
  if (others.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${others
        .map((key) => `\`${key}\``)
        .join(
          ', ',
        )} on a workbook view yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  const kept: WorkbookViewLike = {};
  for (const key of BOOK_VIEW_KEPT)
    if (held?.[key] !== undefined) Object.assign(kept, { [key]: held[key] });
  return {
    ...kept,
    // ExcelJS's own fallbacks, which it reaches for `0` as well as for
    // nothing at all.
    x: given.x || 0,
    y: given.y || 0,
    width: given.width || 12000,
    height: given.height || 24000,
    ...(given.visibility === undefined || given.visibility === 'visible'
      ? {}
      : { visibility: given.visibility }),
    ...(given.activeTab === undefined ? {} : { activeTab: given.activeTab }),
    ...(given.firstSheet === undefined ? {} : { firstSheet: given.firstSheet }),
  };
}

/** Whether two lists of the core's windows say the same thing. */
export function sameCoreViews(
  one: readonly WorkbookView[],
  other: readonly WorkbookView[],
): boolean {
  return (
    one.length === other.length &&
    one.every((view, at) =>
      BOOK_VIEW_FIELDS.every((key) => Object.is(view[key], other[at]![key])),
    )
  );
}

/** Every field of a window the core reads. */
const BOOK_VIEW_FIELDS = [
  'x',
  'y',
  'width',
  'height',
  'firstSheet',
  'activeTab',
  'tabRatio',
  'visibility',
  'minimized',
  'showHorizontalScroll',
  'showVerticalScroll',
  'showSheetTabs',
  'autoFilterDateGrouping',
] as const satisfies readonly (keyof WorkbookView)[];
