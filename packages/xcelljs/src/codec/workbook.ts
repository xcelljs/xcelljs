import type { CellRange } from '../model/address';
import type { DateSystem } from '../model/date';
import type { XmlAttribute } from '../xml';
import type { Edit } from '../xml';
import type { OutlineNode } from './outline';

import { columnName } from '../model/address';
import { pushAll } from '../util/arrays';
import { SpreadsheetError, WriteError } from '../util/errors';
import { XML_DECLARATION, escapeAttribute, escapeText } from '../xml';
import { splice } from '../xml';
import { getAttribute, isTrue } from './attributes';
import { commentsIn, textOf } from './fragment';
import {
  NS_MAIN,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
  Spelling,
} from './namespace';
import { outline } from './outline';
import { Scope } from './scope';
import { appendChildren } from './styles';
import { editTag, opened } from './tag';

/** The `r:id` of an element, honouring a relationships prefix declared on the element itself. */
function relationshipIdOf(
  attributes: readonly XmlAttribute[],
  ns: Spelling,
): string | undefined {
  const prefixes = new Set<string>();
  if (ns.relationshipsPrefix !== undefined)
    prefixes.add(ns.relationshipsPrefix);
  for (const a of attributes) {
    if (
      a.name.startsWith('xmlns:') &&
      (a.value === NS_RELATIONSHIPS || a.value === NS_RELATIONSHIPS_STRICT)
    )
      prefixes.add(a.name.slice(6));
  }
  for (const prefix of prefixes) {
    const value = attributes.find((a) => a.name === `${prefix}:id`)?.value;
    if (value !== undefined) return value;
  }
  return undefined;
}

/** Whether a sheet has a tab: a `veryHidden` one only VBA shows again. */
export type SheetState = 'visible' | 'hidden' | 'veryHidden';

export interface SheetEntry {
  /** What the workbook calls it; renaming a sheet writes it anew. */
  name: string;
  readonly sheetId: number;
  /** Relationship id (`r:id`) of the sheet part. */
  readonly relationshipId: string;
  /** Whether it has a tab; hiding a sheet says so where it stands. */
  state: SheetState;
}

/**
 * One `<definedName>` the workbook gives a formula: a name a formula may
 * use in place of a range or a value. Excel's built-in names (`_xlnm.`,
 * the print area and print titles among them) are not these — the print
 * settings own those.
 */
export interface DefinedName {
  readonly name: string;
  /** What the name stands for, as the file writes it, without a leading `=`. */
  readonly formula: string;
  /** The sheet the name belongs to, or `undefined` for the whole workbook. */
  readonly sheet: string | undefined;
  /** Whether Excel's Name Manager leaves it out of its list. */
  readonly hidden: boolean;
}

/** How a window is shown; a hidden one is still in the file. */
export type WindowVisibility = 'visible' | 'hidden' | 'veryHidden';

/**
 * One `<workbookView>`: a window the workbook opens in — where it sits on
 * screen, which tab is picked in it, and what it draws.
 *
 * Every field is what the file says and nothing where the file is silent,
 * so writing back what was read changes no bytes. The standard's own
 * defaults apply to a field nobody says: `visible`, not minimized, both
 * scroll bars and the sheet tabs drawn, `tabRatio` 600, `firstSheet` and
 * `activeTab` 0, and date grouping in autofilters on. The window's place
 * and size have no default — Excel puts the window where it likes.
 */
export interface WorkbookView {
  /** Twips from the left of the screen (`xWindow`), which may be negative. */
  readonly x: number | undefined;
  /** Twips from the top (`yWindow`). */
  readonly y: number | undefined;
  readonly width: number | undefined;
  readonly height: number | undefined;
  /** The leftmost tab shown, counting from 0. */
  readonly firstSheet: number | undefined;
  /** The tab picked in this window, counting from 0. */
  readonly activeTab: number | undefined;
  /** How much of the bar along the bottom the tabs take, in thousandths. */
  readonly tabRatio: number | undefined;
  readonly visibility: WindowVisibility | undefined;
  readonly minimized: boolean | undefined;
  readonly showHorizontalScroll: boolean | undefined;
  readonly showVerticalScroll: boolean | undefined;
  readonly showSheetTabs: boolean | undefined;
  /** Whether autofilter menus group dates by year, month and day. */
  readonly autoFilterDateGrouping: boolean | undefined;
}

/**
 * A window to write: what is left out, or left `undefined`, is written as
 * the file's own default — that is, the attribute goes. Anything else the
 * element holds stays as it is written.
 */
export type WorkbookViewLike = Partial<WorkbookView>;

/** Every field of a window, in the order CT_BookView writes them. */
const VIEW_FIELDS = [
  ['visibility', 'visibility'],
  ['minimized', 'minimized'],
  ['showHorizontalScroll', 'showHorizontalScroll'],
  ['showVerticalScroll', 'showVerticalScroll'],
  ['showSheetTabs', 'showSheetTabs'],
  ['x', 'xWindow'],
  ['y', 'yWindow'],
  ['width', 'windowWidth'],
  ['height', 'windowHeight'],
  ['tabRatio', 'tabRatio'],
  ['firstSheet', 'firstSheet'],
  ['activeTab', 'activeTab'],
  ['autoFilterDateGrouping', 'autoFilterDateGrouping'],
] as const satisfies readonly (readonly [keyof WorkbookView, string])[];

/** A window saying nothing at all, for filling in what was left out. */
const EMPTY_VIEW: WorkbookView = {
  x: undefined,
  y: undefined,
  width: undefined,
  height: undefined,
  firstSheet: undefined,
  activeTab: undefined,
  tabRatio: undefined,
  visibility: undefined,
  minimized: undefined,
  showHorizontalScroll: undefined,
  showVerticalScroll: undefined,
  showSheetTabs: undefined,
  autoFilterDateGrouping: undefined,
};

/** One `<workbookView>` as its attributes say it. */
function readView(attributes: readonly XmlAttribute[]): WorkbookView {
  const number = (name: string) => {
    const written = getAttribute(attributes, name);
    if (written === undefined) return undefined;
    const value = Number(written);
    // A window saying something that is not a number says nothing: the
    // file keeps the attribute, and nobody is told a number it has not got.
    return Number.isFinite(value) ? value : undefined;
  };
  const flag = (name: string) => {
    const written = getAttribute(attributes, name);
    return written === undefined ? undefined : isTrue(written);
  };
  const visibility = getAttribute(attributes, 'visibility');
  return {
    x: number('xWindow'),
    y: number('yWindow'),
    width: number('windowWidth'),
    height: number('windowHeight'),
    firstSheet: number('firstSheet'),
    activeTab: number('activeTab'),
    tabRatio: number('tabRatio'),
    visibility:
      visibility === undefined
        ? undefined
        : visibility === 'hidden' || visibility === 'veryHidden'
          ? visibility
          : 'visible',
    minimized: flag('minimized'),
    showHorizontalScroll: flag('showHorizontalScroll'),
    showVerticalScroll: flag('showVerticalScroll'),
    showSheetTabs: flag('showSheetTabs'),
    autoFilterDateGrouping: flag('autoFilterDateGrouping'),
  };
}

/** Refuses a word for a sheet's tab that Excel has no meaning for. */
export function checkSheetState(state: SheetState): void {
  if (state !== 'visible' && state !== 'hidden' && state !== 'veryHidden')
    throw new WriteError(
      `a sheet is 'visible', 'hidden' or 'veryHidden', not ${JSON.stringify(state)}`,
    );
}

/** What a `<sheet>` says of its tab; one saying nothing has one. */
function stateOf(attributes: readonly XmlAttribute[]): SheetState {
  const state = getAttribute(attributes, 'state');
  return state === 'hidden' || state === 'veryHidden' ? state : 'visible';
}

/** What a window says, as attributes; `undefined` takes one off. */
function viewAttributes(
  view: WorkbookViewLike,
): (readonly [string, string | undefined])[] {
  return VIEW_FIELDS.map(([key, attribute]) => {
    const value = view[key];
    if (value === undefined) return [attribute, undefined] as const;
    if (typeof value === 'boolean')
      return [attribute, value ? '1' : '0'] as const;
    return [attribute, String(value)] as const;
  });
}

/** Child order of `<workbook>` (CT_Workbook), for inserting a missing `<workbookPr>`. */
const AFTER_WORKBOOK_PR = [
  'workbookProtection',
  'bookViews',
  'sheets',
  'functionGroups',
  'externalReferences',
  'definedNames',
  'calcPr',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
];

/** Child order of `<workbook>` (CT_Workbook), for inserting a missing `<bookViews>`. */
const AFTER_BOOK_VIEWS = AFTER_WORKBOOK_PR.slice(
  AFTER_WORKBOOK_PR.indexOf('bookViews') + 1,
);

/** Child order of `<workbook>` (CT_Workbook), for inserting a missing `<calcPr>`. */
const AFTER_CALC_PR = [
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
];

/**
 * The workbook part (`xl/workbook.xml`): sheet list, date system and
 * calculation properties. Writing splices only what changed.
 */
export class WorkbookPart {
  readonly sheets: SheetEntry[] = [];
  private dates: DateSystem;
  /** What the file counts in, so that putting it back changes nothing. */
  private readonly datesWere: DateSystem;
  private readonly addedSheets: SheetEntry[] = [];
  /**
   * The `<sheet>` element each sheet the file came with was read from,
   * in the order the file has them: what a written `localSheetId`
   * counts. A sheet taken out stays here, so the ones after it are
   * still where the file put them.
   */
  private readonly sheetSources = new Map<SheetEntry, OutlineNode>();
  /** Sheets the file came with that are called something else now. */
  private readonly renamedSheets = new Map<SheetEntry, string>();
  /** Whether a sheet went out or moved, which moves what counts their places. */
  private placesChanged = false;
  /** Whether the sheets stand in another order than the file has them in. */
  private sheetsMoved = false;
  /** The windows the code asked for, which replace the ones the file says. */
  private wantedViews: WorkbookViewLike[] | undefined;
  /** What the file says, what the code asked for, and what writing needs. */
  private readonly calcOnLoad: boolean;
  private calcWanted: boolean | undefined;
  private calcNeeded = false;
  /**
   * New values of sheet-level built-in names (`_FilterDatabase`,
   * `Print_Area`, `Print_Titles`) by name and sheet index; `undefined`
   * removes the name.
   */
  private readonly builtInNames = new Map<
    string,
    { name: BuiltInName; index: number; value: string | undefined }
  >();

  /**
   * Names the code has set or taken out, by the sheet they belong to and
   * the name ignoring case — which is how Excel tells two names apart.
   * A `formula` of `undefined` takes the name out.
   */
  private readonly userNames = new Map<string, NameChange>();

  /** New formulas of defined names read from the file (moved by a structural edit). */
  private readonly nameFormulas = new Map<OutlineNode, string>();

  /** Copies of defined names read from the file, for a copied sheet. */
  private readonly copiedNames: CopiedName[] = [];

  private constructor(
    private readonly source: string,
    readonly ns: Spelling,
    private readonly root: OutlineNode,
    private readonly children: Map<string, OutlineNode>,
  ) {
    const workbookPr = children.get('workbookPr');
    const date1904 = workbookPr?.attributes.find(
      (a) => a.name === 'date1904',
    )?.value;
    this.dates = date1904 === '1' || date1904 === 'true' ? 1904 : 1900;
    this.datesWere = this.dates;
    const calcPr = children.get('calcPr');
    const full = calcPr?.attributes.find(
      (a) => a.name === 'fullCalcOnLoad',
    )?.value;
    this.calcOnLoad = full === '1' || full === 'true';
  }

  /** Whether dates are counted from 1900 or from 1904 (`workbookPr@date1904`). */
  get dateSystem(): DateSystem {
    return this.dates;
  }

  /**
   * Counts dates the other way. Every date already stored is held as a
   * date rather than as its number, so the ones xcelljs writes follow;
   * the caller sees to the rest (`Workbook.dateSystem`).
   */
  setDateSystem(system: DateSystem): void {
    this.dates = system;
  }

  /** Whether the workbook counts in something other than what it said. */
  private get datesChanged(): boolean {
    return this.dates !== this.datesWere;
  }

  /** Whether Excel is asked to recalculate everything as it opens the file. */
  get fullCalcOnLoad(): boolean {
    return this.calcNeeded || (this.calcWanted ?? this.calcOnLoad);
  }

  /** Says whether Excel should recalculate on open, as the code wants it. */
  setFullCalculation(on: boolean): void {
    this.calcWanted = on;
  }

  /** Whether what is wanted differs from what the file already says. */
  private get calcChanged(): boolean {
    return this.fullCalcOnLoad !== this.calcOnLoad;
  }

  static parse(text: string): WorkbookPart {
    const root = outline(text, 2);
    const ns = Spelling.fromRoot(root.name, root.attributes);
    if (!ns.is(root.name, 'workbook'))
      throw new SpreadsheetError(
        `workbook part root is <${root.name}>, expected <workbook>`,
      );
    const children = new Map<string, OutlineNode>();
    const inside = Scope.of(ns).enter(root.attributes);
    for (const child of root.children) {
      // By the namespace in effect at the element, not by the prefix the
      // root happens to use: a child may declare its own (openpyxl does).
      const local = inside.enter(child.attributes).local(child.name);
      if (local && !children.has(local)) children.set(local, child);
    }
    const part = new WorkbookPart(text, ns, root, children);
    const sheets = children.get('sheets');
    // Inside `<sheets>`, whose own declarations are in effect there: a
    // tab spelled with another prefix for the same namespace is still
    // a tab, and dropping it would lose a whole sheet without a word.
    const among =
      sheets === undefined ? inside : inside.enter(sheets.attributes);
    for (const node of sheets?.children ?? []) {
      if (among.enter(node.attributes).local(node.name) !== 'sheet') continue;
      const get = (name: string) =>
        node.attributes.find((a) => a.name === name)?.value;
      const name = get('name');
      const relationshipId = relationshipIdOf(node.attributes, ns);
      if (name === undefined || relationshipId === undefined)
        throw new SpreadsheetError('<sheet> needs name and r:id');
      const entry: SheetEntry = {
        name,
        sheetId: Number(get('sheetId') ?? 0),
        relationshipId,
        state: stateOf(node.attributes),
      };
      part.sheets.push(entry);
      part.sheetSources.set(entry, node);
    }
    return part;
  }

  static create(): WorkbookPart {
    return WorkbookPart.parse(
      `${XML_DECLARATION}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}">` +
        '<workbookPr defaultThemeVersion="164011"/>' +
        '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16384" windowHeight="8192"/></bookViews>' +
        '<sheets/><calcPr calcId="191029"/></workbook>',
    );
  }

  /**
   * How many windows the workbook opens in (`<bookViews>`), which is what
   * a sheet view's `workbookViewId` counts from 0. A workbook that names
   * none still opens in one. Custom views are not these: they are named
   * by their own ids, not by this number.
   */
  get windows(): number {
    return Math.max(1, (this.wantedViews ?? this.viewNodes()).length);
  }

  /** The `<workbookView>` elements of `<bookViews>`, in file order. */
  private viewNodes(): OutlineNode[] {
    const bookViews = this.children.get('bookViews');
    if (!bookViews) return [];
    // A window may be written with a prefix declared on `<bookViews>` or
    // on the window itself, so each name is judged by the namespace in
    // effect where it stands — missing one would write a second window
    // beside it rather than changing the one that is there.
    const inside = Scope.of(this.ns)
      .enter(this.root.attributes)
      .enter(bookViews.attributes);
    return bookViews.children.filter(
      (node) =>
        inside.enter(node.attributes).local(node.name) === 'workbookView',
    );
  }

  /**
   * The windows the workbook opens in (`<bookViews>`), as the file says
   * them. Excel writes one; a file may say none, and then the workbook
   * still opens in a window Excel places itself.
   */
  get views(): WorkbookView[] {
    const wanted = this.wantedViews;
    const held = this.viewNodes().map((node) => readView(node.attributes));
    if (wanted === undefined) return held;
    // What was asked for is what the workbook now says, with the file's
    // own defaults for the fields it leaves out.
    return wanted.map((view) => ({ ...EMPTY_VIEW, ...view }));
  }

  /**
   * Says what windows the workbook opens in. A window it already has is
   * changed where it stands, so anything else that element holds stays;
   * further ones are added and the ones past the end go. An empty list
   * takes `<bookViews>` off altogether, since CT_BookViews wants a window.
   */
  setViews(views: readonly WorkbookViewLike[]): void {
    this.wantedViews = views.map((view) => ({ ...view }));
  }

  /** Whether sheet `entry` is shown or hidden other than the file has it. */
  isRestated(entry: SheetEntry): boolean {
    const node = this.sheetSources.get(entry);
    return entry.state !== (node ? stateOf(node.attributes) : 'visible');
  }

  private get visibilityChanged(): boolean {
    return this.sheets.some((entry) => this.isRestated(entry));
  }

  /**
   * Refuses a workbook whose every sheet has been hidden: Excel shows one
   * again as it opens it (16.118.1 measured, 2027-01-02). Asked as the
   * workbook is written and not as a sheet is hidden, since a hidden sheet
   * may well be added before the one that is shown. A file that came so is
   * let through: the file says it, not us.
   */
  checkShown(): void {
    if (
      this.visibilityChanged &&
      this.sheets.every((entry) => entry.state !== 'visible')
    )
      throw new WriteError(
        'a workbook needs a sheet that is not hidden, and every sheet of this one is',
      );
  }

  /**
   * The windows to write. Excel shows a hidden sheet again where a window
   * has its tab picked — saying nothing picks the first one — so once a
   * sheet has been hidden here, such a window picks the nearest tab shown
   * (16.118.1 measured, 2027-01-02). It is worked out as the workbook is
   * written, so hiding a sheet and showing it again changes nothing.
   */
  private get writtenViews(): readonly WorkbookViewLike[] | undefined {
    if (!this.visibilityChanged) return this.wantedViews;
    const views = this.views;
    let moved = false;
    const settled = (views.length === 0 ? [EMPTY_VIEW] : views).map((view) => {
      const picked = view.activeTab ?? 0;
      // A tab that is not there is for `viewEdits` to refuse.
      const state = this.sheets[picked]?.state;
      if (state === undefined || state === 'visible') return view;
      moved = true;
      return { ...view, activeTab: this.shownTab(picked) };
    });
    return moved ? settled : this.wantedViews;
  }

  /** Whether the windows to write differ from the ones the file says. */
  private get viewsChanged(): boolean {
    const wanted = this.writtenViews;
    if (wanted === undefined) return false;
    const held = this.viewNodes().map((node) => readView(node.attributes));
    if (held.length !== wanted.length) return true;
    return wanted.some((view, at) =>
      VIEW_FIELDS.some(
        ([key]) => !Object.is(view[key] ?? undefined, held[at]![key]),
      ),
    );
  }

  get isModified(): boolean {
    return (
      this.addedSheets.length > 0 ||
      this.renamedSheets.size > 0 ||
      this.visibilityChanged ||
      this.placesChanged ||
      this.datesChanged ||
      this.calcChanged ||
      this.viewsChanged ||
      this.builtInNames.size > 0 ||
      this.userNames.size > 0 ||
      this.nameFormulas.size > 0 ||
      this.copiedNames.length > 0
    );
  }

  /**
   * The names Excel gives a copy of sheet `fromIndex`: a copy of each of
   * the sheet's own names (built-in ones such as the print area included),
   * and a name of its own for each workbook name that refers to the sheet
   * (unless the sheet has its own of that name); `rename` rewrites their
   * formulas for the copy, and may throw. Nothing is changed: give the plan
   * to {@link copyNames} once the copy is there.
   */
  planNames(fromIndex: number, rename: (formula: string) => string): NamePlan {
    const builtIns: [BuiltInName, string][] = [];
    for (const name of BUILT_IN_NAMES) {
      const value = this.builtInName(name, fromIndex);
      if (value !== undefined) builtIns.push([name, rename(value)]);
    }
    const names = this.allNames();
    const local = String(fromIndex);
    const own = new Set(
      names.filter((n) => n.sheet === local).map((n) => n.name?.toLowerCase()),
    );
    const copies: NamePlan['copies'][number][] = [];
    for (const { node, sheet, name, formula, hidden } of names) {
      if (
        node !== undefined &&
        BUILT_IN_NAMES.some((builtIn) =>
          isBuiltIn(node, builtIn, fromIndex, (written) =>
            this.sheetNow(written),
          ),
        )
      )
        continue;
      const renamed = rename(formula);
      const workbookName =
        sheet === undefined &&
        renamed !== formula &&
        !own.has(name?.toLowerCase());
      if (sheet === local || workbookName)
        copies.push(
          node === undefined
            ? // A name without an element is one set here, and those
              // always say what they are called. Whether it is hidden
              // is the copy's too, as it is for a copied element.
              { node, name: name!, formula: renamed, hidden }
            : { node, formula: renamed },
        );
    }
    return { builtIns, copies };
  }

  /** Gives sheet `toIndex` the names planned by {@link planNames}. */
  copyNames(plan: NamePlan, toIndex: number): void {
    for (const [name, value] of plan.builtIns)
      this.setBuiltInName(name, toIndex, value);
    for (const copy of plan.copies) {
      // A name set here has no element to copy, so the copy is said the
      // same way the original was: as a name of the new sheet.
      if (copy.node === undefined) {
        this.setDefinedName(
          copy.name,
          this.sheets[toIndex]?.name,
          copy.formula,
          copy.hidden,
        );
        continue;
      }
      this.copiedNames.push({
        node: copy.node,
        sheetIndex: toIndex,
        formula: copy.formula,
      });
    }
  }

  /**
   * What each pending change is a change to: the element it is written
   * over, the copied name it belongs to, or neither — in which case it
   * is a name of its own. Every reader and the writer ask this, so what
   * the workbook says and what it writes cannot drift apart.
   */
  private pendingTargets(nodes: readonly OutlineNode[]): {
    changes: Map<OutlineNode, NameChange>;
    copyChanges: Map<CopiedName, NameChange>;
    added: NameChange[];
  } {
    const changes = new Map<OutlineNode, NameChange>();
    const copyChanges = new Map<CopiedName, NameChange>();
    const added: NameChange[] = [];
    for (const change of this.userNames.values()) {
      const node = this.nameTarget(change.name, change.sheetIndex, nodes);
      if (node) {
        changes.set(node, change);
        continue;
      }
      // A name a copied sheet brought with it is there to be changed
      // too, or setting it again would write the name twice.
      const copy = this.copyTarget(change.name, change.sheetIndex);
      if (copy) copyChanges.set(copy, change);
      else added.push(change);
    }
    return { changes, copyChanges, added };
  }

  /** The copied name a change to `name` of that sheet applies to. */
  private copyTarget(
    name: string,
    sheetIndex: number | undefined,
  ): CopiedName | undefined {
    if (sheetIndex === undefined) return undefined;
    return this.copiedNames.find(
      (copy) =>
        copy.sheetIndex === sheetIndex &&
        getAttribute(copy.node.attributes, 'name')?.toLowerCase() ===
          name.toLowerCase(),
    );
  }

  /**
   * Every defined name as the workbook now says it: what the file holds,
   * with what the code has set since, and the names a copied sheet
   * brought with it.
   */
  private namesNow(): NameNow[] {
    const nodes = this.definedNameNodes();
    const { changes, copyChanges, added } = this.pendingTargets(nodes);
    const held: NameNow[] = [];
    for (const node of nodes) {
      const written = getAttribute(node.attributes, 'localSheetId');
      // A name of a sheet that is gone went with it.
      if (
        written !== undefined &&
        this.sheetWas(written) !== undefined &&
        this.sheetNow(written) === undefined
      )
        continue;
      const sheetIndex = this.sheetNow(written);
      const was = isTrue(getAttribute(node.attributes, 'hidden') ?? '0');
      const change = changes.get(node);
      if (change === undefined) {
        held.push({
          node,
          name: getAttribute(node.attributes, 'name'),
          sheetIndex,
          formula: this.formulaOf(node),
          hidden: was,
        });
        continue;
      }
      if (change.formula === undefined) continue;
      held.push({
        node,
        name: change.name,
        sheetIndex,
        formula: change.formula,
        hidden: change.hidden ?? was,
      });
    }
    for (const change of added)
      if (change.formula !== undefined)
        held.push({
          node: undefined,
          name: change.name,
          sheetIndex: change.sheetIndex,
          formula: change.formula,
          hidden: change.hidden ?? false,
        });
    for (const copy of this.copiedNames) {
      const was = isTrue(getAttribute(copy.node.attributes, 'hidden') ?? '0');
      const change = copyChanges.get(copy);
      if (change === undefined) {
        held.push({
          node: copy.node,
          name: getAttribute(copy.node.attributes, 'name'),
          sheetIndex: copy.sheetIndex,
          formula: copy.formula,
          hidden: was,
        });
        continue;
      }
      if (change.formula === undefined) continue;
      // Changed, it is no longer the element it was copied from: a copy
      // of this one is said anew rather than written over that element.
      held.push({
        node: undefined,
        name: change.name,
        sheetIndex: copy.sheetIndex,
        formula: change.formula,
        hidden: change.hidden ?? was,
      });
    }
    return held;
  }

  /** Every defined name, read or copied here, with its sheet and formula now. */
  private allNames(): {
    /** The element it was read from, or nothing for a name set here. */
    node: OutlineNode | undefined;
    sheet: string | undefined;
    name: string | undefined;
    formula: string;
    hidden: boolean;
  }[] {
    return this.namesNow().map(
      ({ node, name, sheetIndex, formula, hidden }) => ({
        node,
        sheet: sheetIndex === undefined ? undefined : String(sheetIndex),
        name,
        formula,
        hidden,
      }),
    );
  }

  /**
   * Rewrites every defined name's formula (built-in ones and those already
   * changed included) with `map`, as a row or column edit moves references.
   */
  mapDefinedNames(map: (formula: string) => string): void {
    for (const pending of this.builtInNames.values())
      if (pending.value !== undefined) pending.value = map(pending.value);
    for (const pending of this.userNames.values())
      if (pending.formula !== undefined) pending.formula = map(pending.formula);
    for (const node of this.definedNameNodes()) {
      const current = this.formulaOf(node);
      const next = map(current);
      if (next !== current) this.nameFormulas.set(node, next);
    }
    for (const copied of this.copiedNames) copied.formula = map(copied.formula);
  }

  /** A defined name's formula, as moved or as read. */
  private formulaOf(node: OutlineNode): string {
    return this.nameFormulas.get(node) ?? textOf(this.source, node);
  }

  /**
   * Points the sheet's hidden `_xlnm._FilterDatabase` name at its autofilter
   * range, or removes it. Excel keeps this name in step with `<autoFilter>`;
   * a stale one would point at the old range.
   */
  setFilterDatabase(sheetIndex: number, range: CellRange | undefined): void {
    const sheet = this.sheets[sheetIndex]!;
    this.setBuiltInName(
      '_FilterDatabase',
      sheetIndex,
      range && `${quoteSheetName(sheet.name)}!${absoluteRange(range)}`,
    );
  }

  /** The formula of a sheet's built-in name (`_xlnm.Print_Area`, …), without `=`. */
  builtInName(name: BuiltInName, sheetIndex: number): string | undefined {
    const pending = this.builtInNames.get(`${sheetIndex}:${name}`);
    if (pending) return pending.value;
    const node = this.definedNameNodes().find((n) =>
      isBuiltIn(n, name, sheetIndex, (written) => this.sheetNow(written)),
    );
    return node && this.formulaOf(node);
  }

  /** Sets (or with `undefined` removes) a sheet's built-in name. */
  setBuiltInName(
    name: BuiltInName,
    sheetIndex: number,
    value: string | undefined,
  ): void {
    this.builtInNames.set(`${sheetIndex}:${name}`, {
      name,
      index: sheetIndex,
      value,
    });
  }

  /** The names of every defined name (`_xlnm.` ones included), as written. */
  definedNames(): string[] {
    return this.definedNameEntries().map((e) => e.name);
  }

  /** Every defined name with its formula (without `=`), as read from the file. */
  definedNameEntries(): {
    name: string;
    formula: string;
    /** The place of the sheet it belongs to, or nothing for the workbook's. */
    sheet: string | undefined;
  }[] {
    return this.allNames().flatMap(({ name, formula, sheet }) =>
      name === undefined ? [] : [{ name, formula, sheet }],
    );
  }

  private definedNameNodes(): OutlineNode[] {
    const definedNames = this.children.get('definedNames');
    if (!definedNames) return [];
    // By the namespace in effect at the element, which a prefix declared
    // on the way down may change.
    const inside = Scope.of(this.ns)
      .enter(this.root.attributes)
      .enter(definedNames.attributes);
    return definedNames.children.filter(
      (node) =>
        inside.enter(node.attributes).local(node.name) === 'definedName',
    );
  }

  /**
   * The `<definedName>` a change to `name` applies to: the one spelled
   * that way, or else the first with that name whatever its case. The
   * reader and the writer ask this one question, so what the workbook
   * says and what it writes cannot drift apart.
   */
  private nameTarget(
    name: string,
    sheetIndex: number | undefined,
    nodes: readonly OutlineNode[] = this.definedNameNodes(),
  ): OutlineNode | undefined {
    const found = nodes.filter((node) =>
      this.isUserName(node, name, sheetIndex),
    );
    return (
      found.find((node) => getAttribute(node.attributes, 'name') === name) ??
      found[0]
    );
  }

  /** Whether a node is the user name `name` of that sheet (or of the workbook). */
  private isUserName(
    node: OutlineNode,
    name: string,
    sheetIndex: number | undefined,
  ): boolean {
    const written = getAttribute(node.attributes, 'name');
    if (written === undefined || written.toLowerCase() !== name.toLowerCase())
      return false;
    const scope = getAttribute(node.attributes, 'localSheetId');
    return sheetIndex === undefined
      ? scope === undefined
      : scope !== undefined && this.sheetNow(scope) === sheetIndex;
  }

  /**
   * Where a name belongs, as the map of pending changes keys it: the
   * **element it is about**, by the spelling that element carries. A
   * file may hold two names of one scope spelled alike but for case
   * (Excel opens such a file and holds both), and each is changed where
   * it stands — keyed without case, the second change would take the
   * first one's place and the first would be lost. A name the file has
   * not got is keyed without case, so saying it twice still says it
   * once.
   */
  private nameKey(name: string, sheetIndex: number | undefined): string {
    const node = this.nameTarget(name, sheetIndex);
    const written = node && getAttribute(node.attributes, 'name');
    return `${sheetIndex ?? ''}:${written ?? name.toLowerCase()}`;
  }

  /**
   * The names the workbook gives formulas, as it now says them: what the
   * file holds, with what the code has set since. Excel's own `_xlnm.`
   * names are left out — the print settings and the autofilter keep those.
   */
  get definedNameList(): DefinedName[] {
    return this.namesNow().flatMap(({ name, sheetIndex, formula, hidden }) =>
      name === undefined || /^_xlnm\./i.test(name)
        ? []
        : [
            {
              name,
              formula,
              sheet:
                sheetIndex === undefined
                  ? undefined
                  : this.sheets[sheetIndex]?.name,
              hidden,
            },
          ],
    );
  }

  /**
   * Gives a name a formula, or with `undefined` takes it out. The name
   * belongs to `sheet` where one is named, and to the workbook where none
   * is. A name the file already holds is changed where it stands, so the
   * attributes xcelljs does not model stay with it.
   */
  setDefinedName(
    name: string,
    sheet: string | undefined,
    formula: string | undefined,
    hidden?: boolean,
  ): void {
    const sheetIndex = sheetIndexOf(this.sheets, sheet);
    const key = this.nameKey(name, sheetIndex);
    this.userNames.set(key, {
      name,
      sheetIndex,
      formula,
      // Saying nothing about hiding leaves it as it was last said here,
      // and failing that as the file has it.
      hidden: hidden ?? this.userNames.get(key)?.hidden,
    });
  }

  /**
   * Calls sheet `index` `to`. A sheet the file came with is renamed where
   * its `<sheet>` stands, so everything else about that element stays;
   * one added here is simply written with its new name.
   */
  renameSheet(index: number, to: string): void {
    const entry = this.sheets[index]!;
    if (this.sheetSources.has(entry)) this.renamedSheets.set(entry, to);
    entry.name = to;
  }

  /**
   * Takes sheet `index` out of the workbook: the `<sheet>` element goes,
   * the names that belonged to it go with it, and everything counted by
   * a sheet's place — the other names' `localSheetId`, the windows'
   * chosen and first tab, the sheet-level names set or copied here —
   * follows the sheets left. Nothing is said here about the formulas
   * that named it; the document sees to those.
   */
  removeSheet(index: number): void {
    const entry = this.sheets[index]!;
    // The file's sheets keep their places here, gone or not: a written
    // `localSheetId` counts them as the file had them.
    this.renamedSheets.delete(entry);
    const addedAt = this.addedSheets.indexOf(entry);
    if (addedAt !== -1) this.addedSheets.splice(addedAt, 1);
    this.sheets.splice(index, 1);
    const after = (held: number) => (held > index ? held - 1 : held);
    // A window pointing past the last sheet makes Excel put the file
    // right as it opens it, so the tabs follow the sheets left.
    this.placesMoved(
      (held) => (held === index ? undefined : after(held)),
      (held) => this.shownTab(after(held)),
    );
  }

  /**
   * Puts sheet `from` at `to`, both counting every sheet of the workbook.
   * Everything counted by a sheet's place follows: the names of one
   * sheet, and the tab a window has picked, which is still that sheet's.
   */
  moveSheet(from: number, to: number): void {
    const was = [...this.sheets];
    this.sheets.splice(to, 0, ...this.sheets.splice(from, 1));
    this.sheetsMoved = true;
    // A place past the last sheet is one the file said, and stays.
    const now = (held: number) =>
      was[held] === undefined ? held : this.sheets.indexOf(was[held]);
    this.placesMoved(now, now);
  }

  /**
   * Counts anew what is counted by a sheet's place: `now` gives the place
   * a sheet has for the one it had, or nothing for a sheet that is gone,
   * and `tab` the place a window's tab has.
   */
  private placesMoved(
    now: (held: number) => number | undefined,
    tab: (held: number) => number,
  ): void {
    // A sheet's own names are the sheet's: they go where it goes.
    // Worked out in full before anything is put back: a name moving to
    // where another one was must not take that one's place away.
    const names = [...this.userNames.values()].flatMap((change) => {
      const sheetIndex =
        change.sheetIndex === undefined ? undefined : now(change.sheetIndex);
      if (change.sheetIndex !== undefined && sheetIndex === undefined)
        return [];
      return [
        [
          this.nameKey(change.name, sheetIndex),
          { ...change, sheetIndex },
        ] as const,
      ];
    });
    this.userNames.clear();
    for (const [key, change] of names) this.userNames.set(key, change);
    const builtIns = [...this.builtInNames.values()].flatMap((pending) => {
      const index = now(pending.index);
      return index === undefined ? [] : [{ ...pending, index }];
    });
    this.builtInNames.clear();
    for (const pending of builtIns)
      this.builtInNames.set(`${pending.index}:${pending.name}`, pending);
    for (const copied of [...this.copiedNames]) {
      const index = now(copied.sheetIndex);
      if (index === undefined)
        this.copiedNames.splice(this.copiedNames.indexOf(copied), 1);
      else copied.sheetIndex = index;
    }
    const held = this.views;
    const views = held.map((view) => ({
      ...view,
      ...(view.activeTab === undefined
        ? {}
        : { activeTab: tab(view.activeTab) }),
      ...(view.firstSheet === undefined
        ? {}
        : { firstSheet: tab(view.firstSheet) }),
    }));
    if (
      views.some(
        (view, at) =>
          view.activeTab !== held[at]!.activeTab ||
          view.firstSheet !== held[at]!.firstSheet,
      )
    )
      this.setViews(views);
    this.placesChanged = true;
  }

  /**
   * Where the sheet a written `localSheetId` names stands now, or
   * nothing where it is no longer in the workbook. A name says which
   * sheet it belongs to by the sheet's **place**, so every place read
   * from the file goes through here.
   */
  private sheetNow(written: string | undefined): number | undefined {
    const entry = this.sheetWas(written);
    if (entry === undefined) return undefined;
    const now = this.sheets.indexOf(entry);
    return now === -1 ? undefined : now;
  }

  /**
   * A `<definedName>`'s start tag as it is to be written: with the
   * sheet it belongs to said anew where a sheet taken out has moved
   * the places the file counted.
   */
  private nameTag(node: OutlineNode, sheetIndex?: number): string {
    const tag = opened(this.source.slice(node.open.start, node.open.end));
    if (!this.placesChanged) return tag;
    const now =
      sheetIndex ??
      this.sheetNow(getAttribute(node.attributes, 'localSheetId'));
    return editTag(tag, [
      ['localSheetId', now === undefined ? undefined : String(now)],
    ]);
  }

  /**
   * The tab a window should pick instead of `at`: that one while the
   * sheets reach it and it is not hidden, else the nearest one that is
   * shown. Excel picks another itself for a window pointing at a
   * hidden sheet, which changes the file as it opens it.
   */
  private shownTab(at: number): number {
    const shown = (held: number) => this.sheets[held]?.state === 'visible';
    const wanted = Math.min(Math.max(at, 0), this.sheets.length - 1);
    if (shown(wanted)) return wanted;
    for (let away = 1; away < this.sheets.length; away++) {
      if (shown(wanted + away)) return wanted + away;
      if (shown(wanted - away)) return wanted - away;
    }
    return wanted;
  }

  /** The sheet the file had at the place a written `localSheetId` names. */
  private sheetWas(written: string | undefined): SheetEntry | undefined {
    if (written === undefined) return undefined;
    const at = Number(written);
    if (!Number.isInteger(at)) return undefined;
    return [...this.sheetSources.keys()][at];
  }

  /**
   * The id the next sheet added here takes: past the highest the file
   * has, counting every sheet it names — a chart sheet holds an id as
   * a worksheet does.
   */
  get nextSheetId(): number {
    return Math.max(0, ...this.sheets.map((s) => s.sheetId)) + 1;
  }

  addSheet(name: string, relationshipId: string): SheetEntry {
    const sheetId = this.nextSheetId;
    const entry: SheetEntry = {
      name,
      sheetId,
      relationshipId,
      state: 'visible',
    };
    this.sheets.push(entry);
    this.addedSheets.push(entry);
    return entry;
  }

  /** Asks Excel to recalculate every formula on open, because cached results may be stale. */
  requestFullCalculation(): void {
    this.calcNeeded = true;
  }

  serialize(): string | undefined {
    if (!this.isModified) return undefined;
    const q = (local: string) => this.ns.qualify(local);
    const edits: Edit[] = [];
    pushAll(edits, this.sheetEdits());
    if (
      this.builtInNames.size > 0 ||
      this.userNames.size > 0 ||
      this.nameFormulas.size > 0 ||
      this.copiedNames.length > 0 ||
      // A sheet taken out takes its own names with it, and moves the
      // sheet every other name says it belongs to.
      this.placesChanged
    )
      pushAll(edits, this.definedNameEdits());
    // Only 1904 needs saying: a workbook that says nothing counts from
    // 1900, so one that never had a `workbookPr` and is put back to 1900
    // has nothing to change (`datesChanged` is false by then).
    if (this.datesChanged) {
      const workbookPr = this.children.get('workbookPr');
      if (workbookPr) {
        const tag = this.source.slice(
          workbookPr.open.start,
          workbookPr.open.end,
        );
        edits.push({
          start: workbookPr.open.start,
          end: workbookPr.open.end,
          // 1900 is what a workbook with nothing said counts in, so the
          // attribute goes rather than saying so.
          text: editTag(tag, [
            ['date1904', this.dates === 1904 ? '1' : undefined],
          ]),
        });
      } else {
        const next = AFTER_WORKBOOK_PR.map((name) =>
          this.children.get(name),
        ).find(Boolean);
        const at = next ? next.open.start : this.root.close.start;
        edits.push({
          start: at,
          end: at,
          text: `<${q('workbookPr')} date1904="1"/>`,
        });
      }
    }
    if (this.viewsChanged) pushAll(edits, this.viewEdits());
    if (this.calcChanged) {
      const calcPr = this.children.get('calcPr');
      if (calcPr) {
        const tag = this.source.slice(calcPr.open.start, calcPr.open.end);
        edits.push({
          start: calcPr.open.start,
          end: calcPr.open.end,
          text: editTag(tag, [
            ['fullCalcOnLoad', this.fullCalcOnLoad ? '1' : undefined],
          ]),
        });
      } else {
        const next = AFTER_CALC_PR.map((name) => this.children.get(name)).find(
          Boolean,
        );
        const at = next ? next.open.start : this.root.close.start;
        edits.push({
          start: at,
          end: at,
          text: `<${q('calcPr')} fullCalcOnLoad="1"/>`,
        });
      }
    }
    return splice(this.source, edits);
  }

  /** Edits for the `<sheet>` elements: added, gone, changed or moved. */
  private sheetEdits(): Edit[] {
    const q = (local: string) => this.ns.qualify(local);
    // openpyxl declares xmlns:r on each <sheet> rather than on the root.
    const rid =
      this.ns.relationshipsPrefix === undefined
        ? `xmlns:r="${NS_RELATIONSHIPS}" r:id`
        : `${this.ns.relationshipsPrefix}:id`;
    const written = (s: SheetEntry): string => {
      const node = this.sheetSources.get(s);
      if (!node)
        return `<${q('sheet')} name="${escapeAttribute(s.name)}" sheetId="${s.sheetId}"${s.state === 'visible' ? '' : ` state="${s.state}"`} ${rid}="${escapeAttribute(s.relationshipId)}"/>`;
      const said: [string, string | undefined][] = [];
      const name = this.renamedSheets.get(s);
      if (name !== undefined) said.push(['name', name]);
      if (this.isRestated(s))
        said.push(['state', s.state === 'visible' ? undefined : s.state]);
      const tag = this.source.slice(node.open.start, node.open.end);
      return (
        (said.length === 0 ? tag : editTag(tag, said)) +
        this.source.slice(node.open.end, node.close.end)
      );
    };
    const edits: Edit[] = [];
    // A sheet of the file is written where the file has one: its own
    // element's place, or — once the sheets have been moved — the next
    // place along, so that whatever stands between them stays there.
    const places = [...this.sheetSources];
    for (const [at, [own, { open, close }]] of places.entries()) {
      const entry = this.sheetsMoved
        ? this.sheets[at]
        : this.sheets.includes(own)
          ? own
          : undefined;
      const text = entry === undefined ? '' : written(entry);
      if (text !== this.source.slice(open.start, close.end))
        edits.push({ start: open.start, end: close.end, text });
    }
    const added = this.sheetsMoved
      ? this.sheets.slice(places.length)
      : this.addedSheets;
    if (added.length === 0) return edits;
    const sheets = this.children.get('sheets');
    if (!sheets) throw new SpreadsheetError('workbook has no <sheets> element');
    pushAll(
      edits,
      appendChildren(this.source, sheets, added.map(written).join('')),
    );
    return edits;
  }

  /** Edits for the windows the workbook was told to open in. */
  private viewEdits(): Edit[] {
    const q = (local: string) => this.ns.qualify(local);
    const wanted = this.writtenViews!;
    const bookViews = this.children.get('bookViews');
    const held = this.viewNodes();
    if (wanted.length === 0) {
      // CT_BookViews wants a window, so with none left there is no
      // element to write — and whatever else it holds would go with it.
      if (bookViews!.children.length > held.length)
        throw new WriteError(
          'cannot take every window off: <bookViews> holds elements xcelljs does not model, which would go with it',
        );
      return [
        { start: bookViews!.open.start, end: bookViews!.close.end, text: '' },
      ];
    }
    const edits: Edit[] = [];
    const heldViews = held.map((node) => readView(node.attributes));
    for (const [at, view] of wanted.entries()) {
      // Excel opens a workbook whose window picks a tab that is not there
      // and puts the picked tab back itself, leaving the file changed
      // before anybody has touched it (16.115 measured). A window saying
      // it already is let through: the file says it, not us.
      const tab = view.activeTab;
      if (
        tab !== undefined &&
        tab >= this.sheets.length &&
        tab !== heldViews[at]?.activeTab
      )
        throw new WriteError(
          `window ${at} picks tab ${tab}, and the workbook has ${this.sheets.length} sheet${this.sheets.length === 1 ? '' : 's'}: Excel would pick another one and change the file as it opens it`,
        );
    }
    for (const [at, node] of held.entries()) {
      const view = wanted[at];
      if (view === undefined) {
        edits.push({ start: node.open.start, end: node.close.end, text: '' });
        continue;
      }
      const tag = this.source.slice(node.open.start, node.open.end);
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(tag, viewAttributes(view)),
      });
    }
    const added = wanted
      .slice(held.length)
      .map(
        (view) =>
          `<${q('workbookView')}${viewAttributes(view)
            .filter(([, value]) => value !== undefined)
            .map(([name, value]) => ` ${name}="${escapeAttribute(value!)}"`)
            .join('')}/>`,
      )
      .join('');
    if (added === '') return edits;
    if (bookViews) {
      pushAll(edits, appendChildren(this.source, bookViews, added));
      return edits;
    }
    const next = AFTER_BOOK_VIEWS.map((name) => this.children.get(name)).find(
      Boolean,
    );
    const at = next ? next.open.start : this.root.close.start;
    edits.push({
      start: at,
      end: at,
      text: `<${q('bookViews')}>${added}</${q('bookViews')}>`,
    });
    return edits;
  }

  /** Edits for the built-in names that changed. */
  private definedNameEdits(): Edit[] {
    const q = (local: string) => this.ns.qualify(local);
    const definedNames = this.children.get('definedNames');
    const nodes = this.definedNameNodes();
    const edits: Edit[] = [];
    let added = '';
    const replaced = new Set<OutlineNode>();
    // A name of a sheet that is gone goes with it, before anything
    // else writes that element.
    if (this.placesChanged)
      for (const node of nodes) {
        const written = getAttribute(node.attributes, 'localSheetId');
        if (written === undefined || this.sheetWas(written) === undefined)
          continue;
        if (this.sheetNow(written) !== undefined) continue;
        replaced.add(node);
        edits.push({ start: node.open.start, end: node.close.end, text: '' });
      }
    for (const { name, index, value } of this.builtInNames.values()) {
      const [node, ...extra] = nodes.filter((n) =>
        isBuiltIn(n, name, index, (written) => this.sheetNow(written)),
      );
      // A file may hold the same built-in name for one sheet more than
      // once — ExcelJS writes one `Print_Area` per printed range — and
      // Excel reads only the first. Rewriting it takes the rest with it,
      // so no stale one is left behind.
      for (const stale of extra) {
        replaced.add(stale);
        edits.push({ start: stale.open.start, end: stale.close.end, text: '' });
      }
      if (node) {
        replaced.add(node);
        const tag = this.nameTag(node, index);
        const { before, after } = commentsIn(
          this.source.slice(node.open.end, node.close.start),
        );
        edits.push({
          start: node.open.start,
          end: node.close.end,
          text:
            value === undefined
              ? ''
              : `${tag}${before}${escapeText(value)}${after}</${node.name}>`,
        });
      } else if (value !== undefined) {
        // Excel hides only the filter name.
        const hidden = name === '_FilterDatabase' ? ' hidden="1"' : '';
        added += `<${q('definedName')} name="_xlnm.${name}" localSheetId="${index}"${hidden}>${escapeText(value)}</${q('definedName')}>`;
      }
    }
    // Excel holds two names differing only in case and opens such a
    // file unrepaired (16.115 measured, 2026-12-01), so only the one
    // being set is changed.
    const { changes, copyChanges, added: fresh } = this.pendingTargets(nodes);
    for (const [node, { name, sheetIndex, formula, hidden }] of changes) {
      {
        replaced.add(node);
        if (formula === undefined) {
          edits.push({
            start: node.open.start,
            end: node.close.end,
            text: '',
          });
          continue;
        }
        const tag = editTag(
          // A sheet taken out moves the places the file counted, so
          // the name says the one it belongs to now.
          this.nameTag(node, sheetIndex),
          // Excel tells names apart without case, so setting `Rate`
          // where the file says `rate` is that name spelled anew. Saying
          // nothing about hiding leaves it as the file has it.
          [
            ['name', name],
            ...(hidden === undefined
              ? []
              : [['hidden', hidden ? '1' : undefined] as const]),
          ],
        );
        const { before, after } = commentsIn(
          this.source.slice(node.open.end, node.close.start),
        );
        edits.push({
          start: node.open.start,
          end: node.close.end,
          text: `${tag}${before}${escapeText(formula)}${after}</${node.name}>`,
        });
      }
    }
    for (const { name, sheetIndex, formula, hidden } of fresh) {
      if (formula === undefined) continue;
      const scope =
        sheetIndex === undefined ? '' : ` localSheetId="${sheetIndex}"`;
      added +=
        `<${q('definedName')} name="${escapeAttribute(name)}"${scope}` +
        `${hidden ? ' hidden="1"' : ''}>${escapeText(formula)}</${q('definedName')}>`;
    }
    // Names moved by a structural edit and not replaced above.
    for (const [node, formula] of this.nameFormulas) {
      if (replaced.has(node)) continue;
      replaced.add(node);
      const tag = this.nameTag(node);
      const { before, after } = commentsIn(
        this.source.slice(node.open.end, node.close.start),
      );
      edits.push({
        start: node.open.start,
        end: node.close.end,
        text: `${tag}${before}${escapeText(formula)}${after}</${node.name}>`,
      });
    }
    // A name of a sheet that moved says where it stands now. The names
    // written above say it themselves (see {@link nameTag}).
    if (this.placesChanged)
      for (const node of nodes) {
        if (replaced.has(node)) continue;
        const written = getAttribute(node.attributes, 'localSheetId');
        // A name of no sheet, or of a place the file never had, says
        // nothing about where the sheets are: it is left as written.
        if (written === undefined || this.sheetWas(written) === undefined)
          continue;
        const now = this.sheetNow(written);
        // The names of a sheet that is gone went with it above.
        if (now === undefined || String(now) === written) continue;
        const tag = this.source.slice(node.open.start, node.open.end);
        edits.push({
          start: node.open.start,
          end: node.open.end,
          text: editTag(tag, [['localSheetId', String(now)]]),
        });
      }
    for (const copy of this.copiedNames) {
      const { node, sheetIndex } = copy;
      // A name the copy brought with it is the one a change to that
      // name of that sheet is about: it is written once, as changed.
      const change = copyChanges.get(copy);
      if (change !== undefined && change.formula === undefined) continue;
      const tag = editTag(
        opened(this.source.slice(node.open.start, node.open.end)),
        [
          ['localSheetId', String(sheetIndex)],
          ...(change === undefined ? [] : [['name', change.name] as const]),
          ...(change?.hidden === undefined
            ? []
            : [['hidden', change.hidden ? '1' : undefined] as const]),
        ],
      );
      added += `${tag}${escapeText(change?.formula ?? copy.formula)}</${node.name}>`;
    }
    if (added) {
      if (definedNames) {
        pushAll(edits, appendChildren(this.source, definedNames, added));
      } else {
        const next = ['calcPr', ...AFTER_CALC_PR]
          .map((name) => this.children.get(name))
          .find(Boolean);
        const at = next ? next.open.start : this.root.close.start;
        edits.push({
          start: at,
          end: at,
          text: `<${q('definedNames')}>${added}</${q('definedNames')}>`,
        });
      }
    }
    return edits;
  }
}

/** Where a sheet stands in the workbook, which is what `localSheetId` counts. */
function sheetIndexOf(
  sheets: readonly SheetEntry[],
  sheet: string | undefined,
): number | undefined {
  if (sheet === undefined) return undefined;
  const at = sheets.findIndex((entry) => entry.name === sheet);
  return at === -1 ? undefined : at;
}

/** A name the code has set or taken out, waiting to be written. */
interface NameChange {
  readonly name: string;
  readonly sheetIndex: number | undefined;
  /** `undefined` takes the name out. */
  formula: string | undefined;
  /** `undefined` leaves the name hidden or shown as the file has it. */
  readonly hidden: boolean | undefined;
}

/** Sheet-level built-in names xcelljs maintains (`_xlnm.` + this). */
export type BuiltInName = '_FilterDatabase' | 'Print_Area' | 'Print_Titles';

/** A defined name as the workbook now says it, whatever it was written as. */
interface NameNow {
  /** The element it is written over, or nothing for a name added here. */
  readonly node: OutlineNode | undefined;
  readonly name: string | undefined;
  readonly sheetIndex: number | undefined;
  readonly formula: string;
  readonly hidden: boolean;
}

/** A defined name read from the file, copied for a copied sheet. */
interface CopiedName {
  readonly node: OutlineNode;
  /** Where the sheet it was copied for stands; sheets taken out move it. */
  sheetIndex: number;
  formula: string;
}

/** What {@link WorkbookPart.planNames} plans for a copied sheet. */
export interface NamePlan {
  readonly builtIns: readonly (readonly [BuiltInName, string])[];
  readonly copies: readonly (
    | { readonly node: OutlineNode; readonly formula: string }
    /** A name set in this session, which has no element to copy. */
    | {
        readonly node: undefined;
        readonly name: string;
        readonly formula: string;
        readonly hidden: boolean;
      }
  )[];
}

const BUILT_IN_NAMES: readonly BuiltInName[] = [
  '_FilterDatabase',
  'Print_Area',
  'Print_Titles',
];

function isBuiltIn(
  node: OutlineNode,
  name: BuiltInName,
  sheetIndex: number,
  /** Where the sheet a written `localSheetId` names stands now. */
  now: (written: string | undefined) => number | undefined,
): boolean {
  return (
    getAttribute(node.attributes, 'name') === `_xlnm.${name}` &&
    now(getAttribute(node.attributes, 'localSheetId')) === sheetIndex
  );
}

/** A sheet name as formulas write it: quoted unless it is a plain identifier. */
export function quoteSheetName(name: string): string {
  const plain =
    /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) &&
    !/^[A-Za-z]{1,3}[0-9]+$/.test(name) &&
    !/^[RrCc]([0-9]+|$)/.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

/** `$A$1:$C$3` (or `$A$1` for one cell). */
export function absoluteRange(range: CellRange): string {
  const cell = (row: number, col: number) => `$${columnName(col)}$${row}`;
  const start = cell(range.top, range.left);
  return range.top === range.bottom && range.left === range.right
    ? start
    : `${start}:${cell(range.bottom, range.right)}`;
}
