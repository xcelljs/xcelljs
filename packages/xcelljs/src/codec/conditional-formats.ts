import type { CellRange } from '../model/address';
import type { AxisEdit, RuleArea, ShiftScope } from '../model/shift';
import type { Color } from '../model/style';
import type { CfExtensionRule } from './cf-extensions';
import type { Spelling } from './namespace';
import type { Scope } from './scope';

import { refusalOf, shiftRule, topLeft, wrapFormula } from '../model/shift';
import { WriteError } from '../util/errors';
import { escapeText } from '../xml';
import { type Edit, splice } from '../xml';
import { isTrue } from './attributes';
import { bind } from './bindings';
import {
  type CfExtension,
  type CfExtensionCopies,
  cfExtensionList,
  cfExtensionsHidden,
  cfWrapperHoldings,
  twinId,
} from './cf-extensions';
import {
  type Located,
  attributeList,
  childrenOf,
  is,
  rootOf,
  textOf,
} from './fragment';
import { type OutlineNode, outline } from './outline';
import { RangeIndex } from './range-index';
import {
  type Shapes,
  type TextSlot,
  anchorFree,
  fillSlot,
  hasExtras,
  holdsMarkup,
  intersect,
  offsetRange,
  overlaps,
  placedBy,
  rangesOf,
  readableSqref,
  sameAnchor,
  slotOf,
  sqrefOf,
  subtract,
  subtractAll,
  withSqref,
  withoutUid,
} from './ranges';
import { parseColor, serializeColor } from './style-xml';
import { editTag, startTagEnd } from './tag';

export const CF_TYPES = [
  'expression',
  'cellIs',
  'colorScale',
  'dataBar',
  'iconSet',
  'top10',
  'uniqueValues',
  'duplicateValues',
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
  'timePeriod',
  'aboveAverage',
] as const;
export type CfType = (typeof CF_TYPES)[number];

export const CFVO_TYPES = [
  'num',
  'percent',
  'max',
  'min',
  'formula',
  'percentile',
] as const;

/** A threshold of a color scale, data bar or icon set (`<cfvo>`). */
export interface Threshold {
  readonly type: (typeof CFVO_TYPES)[number];
  readonly value?: string;
  /** Icon sets: the value itself belongs to the higher icon (default `true`). */
  readonly gte?: boolean;
}

/** A conditional formatting rule as stored (`<cfRule>`), formulas without `=`. */
export interface CfRule {
  readonly type: CfType;
  readonly priority: number;
  readonly dxfId?: number;
  readonly stopIfTrue?: boolean;
  readonly operator?: string;
  readonly text?: string;
  readonly timePeriod?: string;
  readonly rank?: number;
  readonly percent?: boolean;
  readonly bottom?: boolean;
  readonly aboveAverage?: boolean;
  readonly equalAverage?: boolean;
  readonly stdDev?: number;
  readonly formulas: readonly string[];
  readonly colorScale?: {
    readonly thresholds: readonly Threshold[];
    readonly colors: readonly Color[];
  };
  readonly dataBar?: {
    readonly thresholds: readonly Threshold[];
    readonly color?: Color;
    readonly showValue?: boolean;
    /** What only the rule's Excel 2010 half can say, for a bar to write. */
    readonly extended?: ExtendedBar;
  };
  readonly iconSet?: {
    readonly iconSet?: string;
    readonly thresholds: readonly Threshold[];
    readonly showValue?: boolean;
    readonly reverse?: boolean;
    /**
     * The icons it draws instead of its set's own. Excel 2007 cannot
     * spell this, so such a rule is written in the sheet's `<extLst>`.
     */
    readonly icons?: readonly {
      readonly iconSet: string;
      readonly iconId: number;
    }[];
  };
}

/** A data bar as Excel 2010 draws one (`<x14:dataBar>`). */
export interface ExtendedBar {
  /** Its thresholds, which may be the two Excel 2007 has no name for. */
  readonly thresholds: readonly (
    | Threshold
    | { readonly type: 'autoMin' | 'autoMax'; readonly value?: undefined }
  )[];
  readonly gradient: boolean;
  readonly minLength: number;
  readonly maxLength: number;
  readonly direction: 'context' | 'leftToRight' | 'rightToLeft';
  readonly axisPosition: 'automatic' | 'middle' | 'none';
  /** `undefined` draws none. */
  readonly border: Color | undefined;
  readonly negativeColor: Color | 'same';
  readonly negativeBorder: Color | 'same';
  readonly axisColor: Color;
}

/** A `<conditionalFormatting>` element: rules over ranges. */
interface Item {
  ranges: CellRange[];
  /** The `sqref` as written, kept while the ranges are unchanged. */
  sqref: string | undefined;
  rules: readonly CfRule[];
  /** Original markup and place of an element read from the file. */
  readonly source: Source | undefined;
  /** A rule has an Excel 2010 twin (`x14`) in the sheet's `<extLst>`. */
  readonly extended: boolean;
  removed: boolean;
  /** The index entries of `ranges`. */
  entries: Entry[];
  /**
   * Markup written in place of the original element's, once its rules
   * changed (moved, split or numbered again).
   */
  xml?: string;
  /** Which copy of a split element this is (0 for the original). */
  copy?: number;
  /**
   * The `<x14:id>` each rule is written with: what an element made here
   * names, and what the copy of one read from the file names anew.
   */
  twinIds?: readonly (string | undefined)[];
}

interface Source {
  readonly xml: string;
  readonly index: number;
  /** The rules as read, and where their parts are in `xml`. */
  readonly rules: readonly CfRule[];
  readonly slots: readonly RuleSlots[];
  /** Whether every range of the `sqref` can be read, so it can move. */
  readonly readable: boolean;
  /** Whether it holds elements xcelljs does not model, which are only kept. */
  readonly extras: boolean;
  /**
   * One flag per formula the element reads, in the order
   * {@link formulasOf} gives them: whether anything but text is written
   * inside it, which rewriting that formula would lose.
   */
  readonly formulaMarkup: readonly boolean[];
  /** The names of its revision ids (`xr:uid`), which a copy drops. */
  readonly revisionIds: readonly string[];
  /** Where each rule names its Excel 2010 twin, which a copy names anew. */
  readonly twins: readonly (Twin | undefined)[];
}

/** A rule's `<x14:id>`: the Excel 2010 rule it is written beside. */
interface Twin {
  readonly slot: TextSlot;
  readonly id: string;
}

/** Where a `<cfRule>`'s start tag, formulas and valued `<cfvo>` tags are. */
interface RuleSlots {
  readonly tag: Span;
  readonly formulas: readonly TextSlot[];
  readonly thresholds: readonly Span[];
}

interface Span {
  readonly start: number;
  readonly end: number;
}

/** One range of an element, as indexed. */
interface Entry {
  readonly range: CellRange;
  readonly item: Item;
}

/** What to do with the sheet's `<conditionalFormatting>` elements on write. */
/** One Excel 2010 rule, by the places the sheet shows for its format and itself. */
export interface ExtendedRule {
  /** Which of the formats `extendedConditionalFormats` lists. */
  readonly format: number;
  /** Which of that format's own rules, as that list shows them. */
  readonly rule: number;
}

export interface CfChanges {
  /** New markup for original elements (by their order in the file), `''` to remove. */
  readonly replaced: ReadonlyMap<number, string>;
  /** Markup of new elements, in order. */
  readonly added: string;
}

/**
 * A sheet's conditional formats: one item per `<conditionalFormatting>`
 * element, in file order. Elements read from the file keep their markup
 * unless their ranges change; rules are parsed for reading only. Each add
 * makes a new element. Rules overlap freely (Excel applies them by
 * priority), so there is no overlap check; priorities stay unique across the
 * sheet, `x14` rules in `<extLst>` included.
 */
export class ConditionalFormats {
  private readonly items: Item[] = [];
  private index = new RangeIndex<Entry>();
  /** The sheet's `<extLst>` as it stands now; its Excel 2010 (`x14`) rules move too. */
  private readonly extensions: () => string | undefined;
  private nextPriority: number;
  private modified = false;

  constructor(
    elements: readonly string[],
    private readonly ns: Spelling,
    /** The sheet's `<extLst>` as it stands, for the ranges and priorities of `x14` rules. */
    extensions: () => string | undefined,
  ) {
    this.extensions = extensions;
    let highest = 0;
    elements.forEach((xml, index) => {
      const root = rootOf(xml, 4, ns);
      const sqref = root.node.attributes.find((a) => a.name === 'sqref')?.value;
      const located = childrenOf(root).filter((c) => is(c, 'cfRule'));
      const rules = located.map((c) => parseRule(xml, c));
      for (const rule of rules) highest = Math.max(highest, rule.priority);
      this.insert({
        ranges: rangesOf(sqref),
        sqref,
        rules,
        source: {
          xml,
          index,
          rules,
          slots: located.map((c) => ruleSlots(xml, c)),
          readable: readableSqref(sqref),
          extras: hasExtras(root, 'conditionalFormatting', SHAPES),
          formulaMarkup: located.flatMap((rule, i) => {
            const held = childrenOf(rule)
              .filter((c) => is(c, 'formula'))
              .map((c) => holdsMarkup(xml, c));
            // A threshold keeps its value in an attribute, where no
            // markup fits, and those come after the formulas.
            return formulasOf(rules[i]!).map((_, j) => held[j] ?? false);
          }),
          revisionIds: root.scope.revisionIds(root.node.attributes),
          twins: located.map((rule) => {
            const { open, close } = rule.node;
            // The bindings in effect at the rule, not the sheet's: a file
            // may declare `x14` on the element above it.
            const found = twinId(
              xml.slice(open.start, close.end),
              rule.scope.prefixes,
            );
            return (
              found && {
                id: found.id,
                slot: {
                  ...found.slot,
                  start: found.slot.start + open.start,
                  end: found.slot.end + open.start,
                },
              }
            );
          }),
        },
        extended: childrenOf(root).some(
          (rule) =>
            is(rule, 'cfRule') && childrenOf(rule).some((c) => is(c, 'extLst')),
        ),
        removed: false,
        entries: [],
      });
    });
    const written = extensions();
    if (written)
      highest = Math.max(
        highest,
        readExtensions(written, ns.bindings).priority,
      );
    this.nextPriority = highest + 1;
  }

  /**
   * The cells the sheet's Excel 2010 (`x14`) rules are on, read from the
   * `<extLst>` as it stands: they move with an edit like the rules they
   * are written beside (see `shiftCfExtensions`).
   */
  private x14Ranges(): CellRange[] {
    const written = this.extensions();
    return written ? readExtensions(written, this.ns.bindings).ranges : [];
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Every element's ranges and rules, in file order. */
  list(): {
    ranges: string[];
    rules: readonly CfRule[];
    /** The `<x14:id>` each rule names, where it names one. */
    twins: readonly (string | undefined)[];
  }[] {
    return this.items
      .filter((item) => !item.removed)
      .map((item) => ({
        ranges:
          item.sqref?.split(/\s+/).filter(Boolean) ??
          item.ranges.map((r) => sqrefOf([r])),
        rules: item.rules,
        twins: twinNames(item),
      }));
  }

  /**
   * The cells of the Excel 2010 formats (`x14`) that no rule of
   * {@link list} is the twin of. Those hold rules Excel 2007 cannot
   * spell — an icon set of its own icons, say — and the sheet writes them
   * back as they were, but nothing here can say what they are.
   */
  /** The ids handed out here, which the `<extLst>` does not hold yet. */
  private readonly extensionIds = new Set<string>();

  extendedOnly(): string[] {
    return this.extendedList().map(({ ranges }) => ranges);
  }

  /**
   * The Excel 2010 formats holding a rule no 2007 rule is the twin of,
   * with what each of their rules says. The markup is written back as it
   * stands either way; this is only for reading.
   */
  extendedList(): { ranges: string; rules: readonly CfExtensionRule[] }[] {
    const written = this.extensions();
    if (!written) return [];
    const twinned = this.twinnedNames();
    return this.extendedPlaces()
      .map(({ format }) => format)
      .map((format) => ({
        ranges: sqrefOf(format.ranges),
        // Only the rules nothing of 2007 speaks for: the others are
        // read from their 2007 twin, which says the same cells.
        rules: format.rules.filter(
          (rule) => rule.id === undefined || !twinned.has(rule.id),
        ),
      }));
  }

  /**
   * The formats {@link extendedList} shows, each with its place in the
   * `<extLst>` as written — the number a remove must name, which is not
   * the place in that list once a twinned format sits before it.
   */
  private extendedPlaces(): { at: number; format: CfExtension }[] {
    const written = this.extensions();
    if (!written) return [];
    const twinned = this.twinnedNames();
    return cfExtensionList(written, this.ns.bindings)
      .map((format, at) => ({ at, format }))
      .filter(({ format }) =>
        // Rule by rule, not element by element: one element holds the
        // Excel 2010 half of several rules, and ExcelJS writes a data bar
        // (twinned) beside an icon set of its own icons (not) in one
        // (measured 4.4.0, 2026-11-27). A rule with no `id` is named by
        // nothing, so nothing can be its twin.
        format.ids.some((id) => id === undefined || !twinned.has(id)),
      );
  }

  /** What each Excel 2010 rule says, by the `id` its 2007 twin names. */
  extendedTwins(): Map<string, CfExtensionRule> {
    const written = this.extensions();
    const twins = new Map<string, CfExtensionRule>();
    if (!written) return twins;
    for (const format of cfExtensionList(written, this.ns.bindings))
      for (const rule of format.rules)
        if (rule.id !== undefined) twins.set(rule.id, rule);
    return twins;
  }

  /**
   * A name for the next Excel 2010 rule, new to the sheet. Excel writes
   * a GUID; this counts up from one instead, so that writing the same
   * workbook twice writes the same bytes. Nothing points at these ids —
   * only a rule with a 2007 twin is named by anything.
   */
  takeExtensionId(): string {
    const taken = new Set<string>();
    const written = this.extensions();
    if (written)
      for (const format of cfExtensionList(written, this.ns.bindings))
        for (const id of format.ids) if (id !== undefined) taken.add(id);
    for (const id of this.extensionIds) taken.add(id);
    const named = (n: number) =>
      `{00000000-0000-0000-0000-${String(n).padStart(12, '0')}}`;
    let n = 1;
    while (taken.has(named(n))) n++;
    this.extensionIds.add(named(n));
    return named(n);
  }

  /** The priority the next rule gets (lowest so far: it applies after the others). */
  takePriority(): number {
    return this.nextPriority++;
  }

  /** That number, without taking it: a caller checks there are enough left. */
  get priorityAhead(): number {
    return this.nextPriority;
  }

  /**
   * Adds an element with these rules over `ranges`. `twins` names the
   * Excel 2010 rule each is written beside, where it is beside one.
   */
  add(
    ranges: readonly CellRange[],
    rules: readonly CfRule[],
    twins: readonly (string | undefined)[] = [],
  ): void {
    this.insert({
      ranges: [...ranges],
      sqref: undefined,
      rules,
      source: undefined,
      twinIds: twins,
      extended: twins.some((id) => id !== undefined),
      removed: false,
      entries: [],
    });
    this.modified = true;
  }

  private insert(item: Item): void {
    this.items.push(item);
    this.indexRanges(item);
  }

  private indexRanges(item: Item): void {
    item.entries = item.ranges.map((range) => ({ range, item }));
    for (const entry of item.entries) this.index.add(entry);
  }

  /**
   * Removes conditional formatting from the cells of `range`: elements over
   * them shrink to the rest of their ranges, and go when nothing is left. An
   * element whose rules have relative references may not move its top-left
   * cell (formulas are not rewritten yet). Returns whether anything changed.
   */
  remove(range: CellRange): {
    changed: boolean;
    extensions: ReadonlyMap<number, readonly CellRange[]>;
  } {
    // Find every element involved before changing anything.
    const affected: { item: Item; rest: CellRange[] }[] = [];
    for (
      let hit = this.index.overlapping(range);
      hit;
      hit = this.index.overlapping(range)
    ) {
      const { item } = hit;
      for (const entry of item.entries) this.index.remove(entry);
      affected.push({
        item,
        rest: item.ranges.flatMap((r) => subtract(r, range)),
      });
    }
    let extensions: ReadonlyMap<number, readonly CellRange[]>;
    try {
      const plan = this.planExtensionRemoval(range);
      if ('refusal' in plan)
        throw new WriteError(
          `cannot remove conditional formatting from ${sqrefOf([range])}: ${plan.refusal}`,
        );
      extensions = plan.changes;
      this.checkWrapperHoldings(extensions);
      for (const { item, rest } of affected)
        if (
          rest.length > 0 &&
          !anchorFree(item.rules.flatMap(anchorFormulas)) &&
          !sameAnchor(item.ranges, rest)
        )
          throw new WriteError(
            `cannot remove conditional formatting from ${sqrefOf([range])}: the rules over ${sqrefOf(item.ranges)} have formulas relative to their top-left cell, which would move; remove them all and add them again`,
          );
    } catch (error) {
      for (const { item } of affected) this.indexRanges(item);
      throw error;
    }
    for (const { item, rest } of affected) {
      if (rest.length === 0) {
        item.removed = true;
      } else {
        item.ranges = rest;
        item.sqref = undefined;
        if (item.xml !== undefined) item.xml = rewrite(item);
        this.indexRanges(item);
      }
    }
    if (affected.length === 0 && extensions.size === 0)
      return { changed: false, extensions };
    this.modified = true;
    return { changed: true, extensions };
  }

  /**
   * Removes whole elements by their place in {@link list}, with every
   * rule they hold and the Excel 2010 rules (`x14`) written beside
   * those. Cells are not touched: an element over the same cells stays
   * whole. Returns whether anything changed; refused, changing nothing,
   * when a twin cannot go with it.
   */
  removeElements(
    places: readonly number[],
    extended: readonly number[] = [],
    rules: readonly ExtendedRule[] = [],
  ): {
    changed: boolean;
    extensions: ReadonlyMap<number, readonly CellRange[]>;
    /** Which `<x14:cfRule>` of the element at each place is cut out. */
    drops: ReadonlyMap<number, readonly number[]>;
  } {
    const live = this.list().map((_, at) => at);
    const kept = this.items.filter((item) => !item.removed);
    const chosen = new Set<Item>();
    for (const place of places) {
      if (!live.includes(place))
        throw new WriteError(
          `this sheet has no conditional formatting ${place}: it has ${live.length}`,
        );
      chosen.add(kept[place]!);
    }
    // Both halves are planned before either goes, so a refusal on one
    // leaves the sheet as it was. The 2010 formats named outright go
    // first, so the twin planner knows which of them are leaving and
    // does not refuse an element that is going whole.
    const extensions = new Map(this.planExtendedRemoval(extended, chosen));
    const twins = this.planTwinRemoval(chosen, new Set(extensions.keys()));
    for (const [at, rest] of twins.changes) extensions.set(at, rest);
    const drops = new Map(twins.drops);
    for (const [at, going] of this.planRuleRemoval(rules))
      drops.set(
        at,
        [...new Set([...(drops.get(at) ?? []), ...going])].sort(
          (one, two) => one - two,
        ),
      );
    this.collapseDrops(drops, extensions);
    if (chosen.size === 0 && extensions.size === 0 && drops.size === 0)
      return { changed: false, extensions, drops };
    this.checkWrapperHoldings(extensions);
    for (const item of chosen) {
      for (const entry of item.entries) this.index.remove(entry);
      item.removed = true;
    }
    this.modified = true;
    return { changed: true, extensions, drops };
  }

  /**
   * Which Excel 2010 formats (`x14`) go when those elements do, by their
   * place in the `<extLst>`: the ones written beside their rules, and no
   * cells left of them. Nothing is changed.
   */
  private planTwinRemoval(
    chosen: ReadonlySet<Item>,
    wholly: ReadonlySet<number> = new Set(),
  ): {
    changes: ReadonlyMap<number, readonly CellRange[]>;
    drops: ReadonlyMap<number, readonly number[]>;
  } {
    const changes = new Map<number, readonly CellRange[]>();
    const drops = new Map<number, readonly number[]>();
    const written = this.extensions();
    if (written === undefined || chosen.size === 0) return { changes, drops };
    const going = new Set<string>();
    for (const item of chosen)
      for (const id of twinNames(item)) if (id !== undefined) going.add(id);
    if (going.size === 0) return { changes, drops };
    const list = cfExtensionList(written, this.ns.bindings);
    const pairs = this.checkTwinPairs(list, extensionNames(list).named);
    if (pairs)
      throw new WriteError(`cannot remove conditional formatting: ${pairs}`);
    // An element that stays may name the same Excel 2010 rule: taking it
    // would leave that element pointing at nothing. (A rule with a
    // number of its own is not in `named`, so the pair check above does
    // not see it — and that is the shape Excel and ExcelJS write.)
    for (const item of this.items) {
      if (item.removed || chosen.has(item)) continue;
      const stays = twinNames(item).find(
        (id) => id !== undefined && going.has(id),
      );
      if (stays !== undefined)
        throw new WriteError(
          `cannot remove conditional formatting: the Excel 2010 conditional format (x14) ${stays} of it is named by the rules over ${sqrefOf(item.ranges)}, which stay`,
        );
    }
    for (const [at, format] of list.entries()) {
      const mine = (id: string | undefined) =>
        id !== undefined && going.has(id);
      if (!format.ids.some(mine)) continue;
      const what = `the Excel 2010 conditional format (x14) over ${sqrefOf(format.ranges)}`;
      // One element holds the 2010 half of several rules, and a rule
      // with a number of its own is a rule of its own, named by nothing
      // (MS-XLSX, CT_CfRule). Either way there is no taking one rule out
      // of the element yet, so all of it must be going.
      // One the caller named outright goes whole, so no rule of it is
      // left to point at nothing: it needs no rule-by-rule check.
      if (wholly.has(at)) {
        changes.set(at, []);
        continue;
      }
      if (!format.ids.every(mine)) {
        // The rules that go are cut out and the element stays, with its
        // cells and the rules left as they were written.
        const going: number[] = [];
        format.ids.forEach((id, which) => {
          if (!mine(id)) return;
          if (format.ruleUnaccounted[which] === true)
            throw new WriteError(
              `cannot remove conditional formatting: a rule of ${what} holds elements xcelljs does not model, which removing it would lose`,
            );
          going.push(which);
        });
        drops.set(at, going);
        continue;
      }
      if (format.extras || format.unaccounted)
        throw new WriteError(
          `cannot remove conditional formatting: ${what} holds elements xcelljs does not model, which removing it would lose`,
        );
      changes.set(at, []);
    }
    return { changes, drops };
  }

  /**
   * Refuses, before anything changes, where taking these formats away
   * would empty the wrappers the `<extLst>` keeps them in while they
   * hold something else — a comment, say. Excel does not keep an empty
   * `<x14:conditionalFormattings>`, so the wrappers go with the last
   * format and what they hold would go unseen.
   */
  private checkWrapperHoldings(
    changes: ReadonlyMap<number, readonly CellRange[]>,
  ): void {
    // Nothing of 2010 is touched, so no wrapper is near going. Every
    // change is planned off the list the `<extLst>` holds, so past this
    // there is one to read.
    if (changes.size === 0) return;
    const written = this.extensions()!;
    const list = cfExtensionList(written, this.ns.bindings);
    // One left with cells keeps the wrappers standing.
    const staying = list.some((_, at) => {
      const rest = changes.get(at);
      return rest === undefined || rest.length > 0;
    });
    if (staying || !cfWrapperHoldings(written, this.ns.bindings)) return;
    throw new WriteError(
      'cannot remove conditional formatting: the last Excel 2010 one (x14) would take with it what the sheet keeps beside it, which xcelljs does not model',
    );
  }

  /**
   * Which Excel 2010 formats (`x14`) go because they were named
   * themselves, by their place in the `<extLst>`. Each goes whole: there
   * is no taking one rule out of an element yet. Nothing is changed.
   */
  /**
   * Which `<x14:cfRule>` of which element the named rules are, by the
   * places the sheet shows — a format's place in `extendedList`, and a
   * rule's place among the rules of its own that it shows. The rules a
   * 2007 twin speaks for are left out of both, so neither place is the
   * one written in the file: this is where the two meet.
   *
   * A format every one of whose rules is named goes **whole** instead,
   * so the wrappers and what they hold are weighed as ever.
   */
  private planRuleRemoval(
    rules: readonly ExtendedRule[],
  ): ReadonlyMap<number, readonly number[]> {
    const drops = new Map<number, readonly number[]>();
    if (rules.length === 0) return drops;
    const list = this.extendedPlaces();
    const twinned = this.twinnedNames();
    const gathered = new Map<number, Set<number>>();
    for (const { format: place, rule: which } of rules) {
      const found = list[place];
      if (found === undefined)
        throw new WriteError(
          `this sheet has no Excel 2010 conditional format (x14) ${place}: it has ${list.length}`,
        );
      const { at, format } = found;
      // From its place among the rules of its own to its place in the file.
      const mine = format.ids
        .map((id, raw) => ({ id, raw }))
        .filter(({ id }) => id === undefined || !twinned.has(id));
      const row = mine[which];
      if (row === undefined)
        throw new WriteError(
          `the Excel 2010 conditional format (x14) ${place} of this sheet has no rule ${which}: it has ${mine.length}`,
        );
      const what = `the Excel 2010 conditional format (x14) over ${sqrefOf(format.ranges)}`;
      if (format.ruleUnaccounted[row.raw] === true)
        throw new WriteError(
          `cannot remove conditional formatting: a rule of ${what} holds elements xcelljs does not model, which removing it would lose`,
        );
      const set = gathered.get(at);
      if (set) set.add(row.raw);
      else gathered.set(at, new Set([row.raw]));
    }
    for (const [at, going] of gathered)
      drops.set(
        at,
        [...going].sort((one, two) => one - two),
      );
    return drops;
  }

  /**
   * Turns a format every one of whose rules is cut into a removal of the
   * element: an empty `<x14:conditionalFormatting>` is not a thing Excel
   * writes, and going whole is what weighs the wrappers and what they
   * hold. Both planners feed this, so neither can leave one behind.
   */
  private collapseDrops(
    drops: Map<number, readonly number[]>,
    changes: Map<number, readonly CellRange[]>,
  ): void {
    const written = this.extensions();
    if (written === undefined) return;
    const list = cfExtensionList(written, this.ns.bindings);
    for (const [at, going] of drops) {
      const format = list[at]!;
      // Both planners can name one format: `removeConditionalFormats`
      // takes a list of whole formats **and** a list of single rules,
      // and nothing stops a caller naming one of each. The whole one
      // wins — cutting a rule out of an element that is going would be
      // two edits over the same bytes.
      if (changes.has(at)) {
        drops.delete(at);
        continue;
      }
      if (going.length < format.ids.length) continue;
      if (format.extras || format.unaccounted)
        throw new WriteError(
          `cannot remove conditional formatting: the Excel 2010 conditional format (x14) over ${sqrefOf(format.ranges)} holds elements xcelljs does not model, which removing it would lose`,
        );
      drops.delete(at);
      changes.set(at, []);
    }
  }

  /** The Excel 2010 rules the 2007 elements still here are the twins of. */
  private twinnedNames(): ReadonlySet<string> {
    const twinned = new Set<string>();
    for (const item of this.items)
      if (!item.removed)
        for (const id of twinNames(item)) if (id !== undefined) twinned.add(id);
    return twinned;
  }

  private planExtendedRemoval(
    extended: readonly number[],
    chosen: ReadonlySet<Item>,
  ): ReadonlyMap<number, readonly CellRange[]> {
    const changes = new Map<number, readonly CellRange[]>();
    if (extended.length === 0) return changes;
    // Numbered as `extendedList` numbers them, which is what the sheet
    // shows: a format written beside a 2007 rule is not in that list,
    // and the places after it are not its places in the `<extLst>`.
    const list = this.extendedPlaces();
    // Which 2010 rules the 2007 elements that stay still name: one of
    // those cannot go, or the element left would point at nothing.
    const held = new Set<string>();
    for (const item of this.items) {
      if (item.removed || chosen.has(item)) continue;
      for (const id of twinNames(item)) if (id !== undefined) held.add(id);
    }
    for (const place of extended) {
      const found = list[place];
      if (found === undefined)
        throw new WriteError(
          `this sheet has no Excel 2010 conditional format (x14) ${place}: it has ${list.length}`,
        );
      const { at, format } = found;
      const what = `the Excel 2010 conditional format (x14) over ${sqrefOf(format.ranges)}`;
      const kept = format.ids.find((id) => id !== undefined && held.has(id));
      if (kept !== undefined)
        throw new WriteError(
          `cannot remove conditional formatting: ${what} is named by rules that stay`,
        );
      if (format.extras || format.unaccounted)
        throw new WriteError(
          `cannot remove conditional formatting: ${what} holds elements xcelljs does not model, which removing it would lose`,
        );
      changes.set(at, []);
    }
    return changes;
  }

  /**
   * Where the sheet's Excel 2010 conditional formats are left when the
   * cells of `range` lose their rules, by their place in the `<extLst>`
   * (no cells left removes one), or why they cannot follow. A twin
   * follows the 2007 element it is written beside, as it does on an edit.
   */
  private planExtensionRemoval(
    range: CellRange,
  ): { changes: Map<number, CellRange[]> } | { refusal: string } {
    const written = this.extensions();
    if (written === undefined) return { changes: new Map() };
    const list = cfExtensionList(written, this.ns.bindings);
    const { named } = extensionNames(list);
    const pairs = this.checkTwinPairs(list, named);
    if (pairs) return { refusal: pairs };
    const basis = this.twinCells();
    const changes = new Map<number, CellRange[]>();
    for (const [at, item] of list.entries()) {
      const cells = twinCellsOf(item, basis) ?? item.ranges;
      if (!cells.some((one) => overlaps(one, range))) continue;
      const what = `the Excel 2010 conditional format (x14) over ${sqrefOf(item.ranges)}`;
      const rest = cells.flatMap((one) => subtract(one, range));
      if (
        rest.length === 0 ? item.extras || item.unaccounted : item.sqrefExtras
      )
        return {
          refusal: `${what} holds elements xcelljs does not model, which removing it would lose`,
        };
      // Its thresholds are read from the top-left cell, as the 2007
      // rules' formulas are.
      if (
        rest.length > 0 &&
        !anchorFree(item.formulas) &&
        !sameAnchor(cells, rest)
      )
        return {
          refusal: `${what} has thresholds relative to its top-left cell, which would move; remove the rules all and add them again`,
        };
      changes.set(at, rest);
    }
    return { changes };
  }

  /**
   * Says why a row or column edit cannot move the rules, or `undefined`.
   * Nothing is changed.
   */
  checkShift(edit: AxisEdit, scope: ShiftScope): string | undefined {
    for (const item of this.items) {
      if (item.removed) continue;
      if (item.source && !item.source.readable)
        return `the ranges of a conditional format (${item.sqref}) cannot be read`;
      let moved: ReturnType<ConditionalFormats['moved']>;
      const refusal = refusalOf(() => (moved = this.moved(item, edit, scope)));
      if (refusal) return refusal;
      // What does not move (a rule on another sheet reading its own cells)
      // is no obstacle.
      if (moved === undefined) continue;
      // A split numbers every priority again, which the Excel 2010 rules
      // of the sheet share; a twin would need a rule of its own per piece.
      if (moved.length > 1 && (item.extended || this.x14Ranges().length > 0))
        return `the conditional format over ${sqrefOf(item.ranges)} would split, which its sheet's Excel 2010 rules (x14) cannot follow yet`;
      if (item.source?.extras && moved.length !== 1)
        return `the conditional format over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which would be ${moved.length === 0 ? 'lost' : 'copied'}`;
      const formulas = item.rules.flatMap(formulasOf);
      // Every piece writes the formulas again, so every one of them is
      // read: a formula left as it was in the first piece may be
      // rewritten in a later one (markup inside a formula is not an
      // element of the format, so the check above does not see it).
      // Only the formula holding the markup counts; the others are
      // written again either way.
      const marked = item.source?.formulaMarkup ?? [];
      if (
        moved.some((piece) =>
          piece.formulas.some(
            (formula, i) => marked[i] === true && formula !== formulas[i],
          ),
        )
      )
        return `a formula of the conditional format over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which rewriting it would lose`;
    }
    return undefined;
  }

  /**
   * Moves the elements with their cells, and what their formulas and
   * thresholds read, as Excel does (see {@link shiftRule}); an element on
   * another sheet only reads. Elements whose cells all go are removed. An
   * element whose cells end up reading different things splits in its
   * place, and then every priority is numbered again so each copy applies
   * just where its original did. Check with {@link checkShift} first.
   */
  /** Every rule's formulas and formula thresholds, for looking before an edit. */
  *formulas(): IterableIterator<string> {
    for (const item of this.items) {
      if (item.removed) continue;
      for (const formula of item.rules.flatMap(formulasOf)) yield formula;
    }
  }

  /**
   * Rewrites every rule's formulas and formula thresholds with `map`,
   * leaving the cells they are over where they are: what renaming a
   * sheet does to the formulas that name it. An element whose formulas
   * come back unchanged is not rewritten, so its markup stays.
   */
  mapFormulas(map: (formula: string) => string): void {
    for (const item of this.items) {
      if (item.removed) continue;
      const before = item.rules.flatMap(formulasOf);
      const after = before.map(map);
      if (before.every((formula, at) => formula === after[at])) continue;
      let next = 0;
      item.rules = item.rules.map((rule) =>
        withFormulas(
          rule,
          after.slice(next, (next += formulasOf(rule).length)),
        ),
      );
      if (item.source) item.xml = rewrite(item);
      this.modified = true;
    }
  }

  shift(edit: AxisEdit, scope: ShiftScope): void {
    const items: Item[] = [];
    const changed = new Set<Item>();
    for (const item of this.items) {
      const moved = item.removed ? undefined : this.moved(item, edit, scope);
      if (!moved) {
        items.push(item);
        continue;
      }
      this.modified = true;
      if (moved.length === 0) {
        item.removed = true;
        items.push(item);
        continue;
      }
      moved.forEach(({ ranges, formulas }, copy) => {
        let next = 0;
        const rules = item.rules.map((rule) =>
          withFormulas(
            rule,
            formulas.slice(next, (next += formulasOf(rule).length)),
          ),
        );
        const moved: Item = {
          ...item,
          ranges: [...ranges],
          sqref: undefined,
          rules,
          entries: [],
          // A copy stays one when moved again.
          copy: copy > 0 ? copy : (item.copy ?? 0),
        };
        changed.add(moved);
        items.push(moved);
      });
    }
    if (items.some((item) => (item.copy ?? 0) > 0))
      for (const item of renumber(items)) changed.add(item);
    this.items.length = 0;
    this.index = new RangeIndex<Entry>();
    for (const item of items) {
      if (changed.has(item) && item.source) item.xml = rewrite(item);
      this.items.push(item);
      if (!item.removed) this.indexRanges(item);
    }
    for (const item of items)
      for (const rule of item.rules)
        this.nextPriority = Math.max(this.nextPriority, rule.priority + 1);
  }

  /**
   * Says why the elements on the cells of `band` cannot be copied `dRow`
   * rows down and `dCol` columns right, or `undefined`. Nothing is changed.
   */
  checkCopy(
    band: CellRange,
    dRow: number,
    dCol: number,
    insert?: AxisEdit,
  ): string | undefined {
    for (const item of this.items) {
      if (item.removed) continue;
      if (item.source && !item.source.readable)
        return `the ranges of a conditional format (${item.sqref}) cannot be read`;
      // The copies are made after the insert has moved the element and
      // taken in the cells it grew over, as `copy` makes them.
      const from = placedBy(item.ranges, insert);
      const copied = this.copied(item, band, dRow, dCol, from);
      if (!copied) continue;
      // Formulas holding elements count too: a copy rewrites them.
      if (item.source?.extras)
        return `the conditional format over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which would be copied`;
      // What the copy reads counts from where it lands, so a formula
      // that comes out different is written again — without what is
      // written inside it. Copies joining the element read from the
      // element's own corner, which may not move at all.
      const marked = item.source?.formulaMarkup ?? [];
      const before = item.rules.flatMap(formulasOf);
      const { ranges, apart } = landing(
        [...from],
        copied.ranges,
        dRow !== 0 ? 'row' : 'col',
      );
      const written = [
        ...(apart.length < copied.ranges.length ? [ranges] : []),
        ...(apart.length > 0 ? [apart] : []),
      ];
      const corner = topLeft([...from]);
      if (
        written.some((to) =>
          rebased(item.rules, corner, topLeft(to))
            .flatMap(formulasOf)
            .some((formula, i) => marked[i] === true && formula !== before[i]),
        )
      )
        return `a formula of the conditional format over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which copying it would lose`;
    }
    return this.checkExtensionCopy(band, dRow, dCol, insert);
  }

  /**
   * Says why the sheet's 2007 elements and its Excel 2010 formats are not
   * a set of pairs xcelljs can keep in step, or `undefined`. One Excel
   * 2010 rule is written beside one 2007 rule, and one format writes one
   * `<xm:sqref>`: two rules naming it, or two elements over other ranges
   * beside its rules, leave it only one of them to follow.
   */
  private checkTwinPairs(
    list: readonly CfExtension[],
    named: ReadonlyMap<string, CfExtension>,
  ): string | undefined {
    if (list.some((item) => !item.readable))
      return 'the cells of an Excel 2010 conditional format (x14) cannot be read';
    // One written under markup xcelljs does not read is not in the list,
    // so it would be left where the file wrote it.
    if (cfExtensionsHidden(this.extensions()!, this.ns.bindings))
      return 'an Excel 2010 conditional format (x14) of it is written where xcelljs cannot read it, which it cannot follow yet';
    const seen = new Set<string>();
    const beside = new Map<CfExtension, Item>();
    for (const item of this.items) {
      if (item.removed) continue;
      for (const name of twinNames(item)) {
        const found = name === undefined ? undefined : named.get(name);
        if (found === undefined) continue;
        if (seen.has(name!))
          return 'two of its conditional formats are written beside one Excel 2010 rule (x14), which xcelljs cannot carry yet';
        seen.add(name!);
        const other = beside.get(found);
        if (other !== undefined && !sameRanges(other.ranges, item.ranges))
          return 'its conditional formats written beside one Excel 2010 conditional format (x14) are on other ranges, which xcelljs cannot follow';
        beside.set(found, item);
      }
    }
    return undefined;
  }

  /**
   * Says why the sheet's Excel 2010 rules cannot be copied with the
   * elements, or `undefined`: a twin that is not there or not on the same
   * cells as the 2007 element it belongs to would come apart from it, and
   * one holding markup xcelljs does not model would lose it in the copy.
   */
  private checkExtensionCopy(
    band: CellRange,
    dRow: number,
    dCol: number,
    insert?: AxisEdit,
  ): string | undefined {
    const written = this.extensions();
    if (written === undefined) return undefined;
    const list = cfExtensionList(written, this.ns.bindings);
    const { named, held } = extensionNames(list);
    const pairs = this.checkTwinPairs(list, named);
    if (pairs) return pairs;
    for (const item of this.items) {
      if (item.removed) continue;
      const copied =
        this.copied(item, band, dRow, dCol, placedBy(item.ranges, insert)) !==
        undefined;
      for (const name of twinNames(item)) {
        if (name === undefined) continue;
        const found = named.get(name);
        // Either side being copied puts the pair in the copy, so both
        // have to be there and on the same cells.
        if (
          !copied &&
          (!found ||
            copiedParts(placedBy(found.ranges, insert), band, dRow, dCol)
              .length === 0)
        )
          continue;
        // One naming a rule that writes a number of its own names no
        // twin at all: Excel does not read the name then.
        if (!found && held.has(name)) continue;
        const cells = sqrefOf(item.ranges);
        if (!found)
          return `the conditional format over ${cells} names an Excel 2010 rule (x14) the sheet does not hold`;
        if (!sameCells(found.ranges, item.ranges))
          return `the conditional format over ${cells} and its Excel 2010 rule (x14) are on different cells, which copying cannot follow`;
      }
    }
    for (const item of list)
      if (
        item.extras &&
        copiedParts(placedBy(item.ranges, insert), band, dRow, dCol).length > 0
      )
        return `the Excel 2010 conditional format (x14) over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which copying would lose`;
    return undefined;
  }

  /**
   * Says why copies of rows or columns `first` to `last` cannot land
   * where `insert` puts them, inside
   * conditional formats that the insert grows over them, or `undefined`. They can when
   * the rule covers what is copied there and stays one rule (Excel then
   * keeps it as it is): a rule the insert splits would put another formula
   * on the copies, and one not covering the copied cells would be cut by
   * Excel's paste. Nothing is changed.
   */
  checkAround(
    insert: AxisEdit,
    first: number,
    last: number,
    scope: ShiftScope,
  ): string | undefined {
    const rowAxis = insert.axis === 'row';
    const written = this.extensions();
    // The Excel 2010 rules of the `<extLst>` grow over the copies the same
    // way, and Excel's paste cuts them the same way.
    const areas: RuleArea[] = [
      ...this.items
        .filter((item) => !item.removed)
        .map((item) => ({
          ranges: item.ranges,
          formulas: item.rules.flatMap(formulasOf),
        })),
      ...(written ? cfExtensionList(written, this.ns.bindings) : []),
    ];
    for (const item of areas) {
      let split: boolean | undefined;
      let source: CellRange[] | undefined;
      for (const range of item.ranges) {
        const [lo, hi] = rowAxis
          ? [range.top, range.bottom]
          : [range.left, range.right];
        if (!(lo < insert.at && insert.at <= hi)) continue;
        const refused =
          'the copies would land inside conditional formats that would grow over them';
        // Most often the range covers the copied cells itself; else its
        // rule's ranges on them may.
        if (lo > first || hi < last) {
          source ??= item.ranges.filter((r: CellRange) =>
            rowAxis
              ? r.top <= last && r.bottom >= first
              : r.left <= last && r.right >= first,
          );
          const copied: CellRange = rowAxis
            ? { ...range, top: first, bottom: last }
            : { ...range, left: first, right: last };
          if (subtractAll([copied], source!).length > 0) return refused;
        }
        // Once per rule: whether the insert splits it.
        if (split === undefined) {
          let moved: ReturnType<typeof shiftRule> | undefined;
          // What the insert refuses, it says itself.
          refusalOf(() => (moved = shiftRule(item, insert, scope)));
          split = moved !== undefined && moved.length > 1;
        }
        if (split) return refused;
      }
    }
    return undefined;
  }

  /**
   * Copies the elements on the cells of `band` (the part of each on them)
   * `dRow` rows down and `dCol` columns right, as Excel's paste does: each
   * copy is an element of its own whose formulas and thresholds read from
   * the new place, applied before every other rule (the copies keep their
   * order among themselves). A copy landing in its rule's own ranges (grown
   * over it by the insert) is left out, and one right beside them along
   * the copy (same width, the next rows) joins them, keeping the rule's
   * priority. The sheet's Excel 2010 rules are copied the same way, by the
   * changes returned for `copyCfExtensions`: a twin's copy is named anew on
   * both sides, and every rule of the sheet is numbered again in one order.
   * Check with {@link checkCopy} first.
   */
  copy(
    band: CellRange,
    dRow: number,
    dCol: number,
  ): CfExtensionCopies | undefined {
    const axis = dRow !== 0 ? 'row' : 'col';
    const pasted = new Set<Item>();
    const joined = new Set<Item>();
    const items: Item[] = [];
    for (const item of this.items) {
      const copied = !item.removed && this.copied(item, band, dRow, dCol);
      if (!copied) {
        items.push(item);
        continue;
      }
      const { ranges, apart } = landing(item.ranges, copied.ranges, axis);
      let current = item;
      if (apart.length < copied.ranges.length) {
        current = {
          ...item,
          ranges,
          sqref: undefined,
          rules: rebased(item.rules, topLeft(item.ranges), topLeft(ranges)),
          entries: [],
        };
        joined.add(current);
      }
      items.push(current);
      if (apart.length === 0) continue;
      const copy: Item = {
        ...item,
        ranges: apart,
        rules: rebased(item.rules, topLeft(item.ranges), topLeft(apart)),
        sqref: undefined,
        entries: [],
        copy: 1,
      };
      pasted.add(copy);
      items.push(copy);
    }
    const x14 = this.planExtensions(band, dRow, dCol);
    // Rules of the `<extLst>` are numbered with the 2007 ones, so a copy
    // of either side makes every number on both sides due again.
    const touched = (x14?.copies.length ?? 0) + (x14?.sqrefs.size ?? 0) > 0;
    if (pasted.size === 0 && joined.size === 0 && !touched) return undefined;
    this.modified = true;
    const changed = renumber(items, pasted, x14?.foreign ?? []);
    if (x14) this.nameTwins(items, pasted, x14);
    this.items.length = 0;
    this.index = new RangeIndex<Entry>();
    for (const item of items) {
      if (
        (changed.has(item) || pasted.has(item) || joined.has(item)) &&
        item.source
      )
        item.xml = rewrite(item);
      this.items.push(item);
      if (!item.removed) this.indexRanges(item);
    }
    for (const item of items)
      for (const rule of item.rules)
        this.nextPriority = Math.max(this.nextPriority, rule.priority + 1);
    if (!x14) return undefined;
    for (const taken of x14.taken)
      this.nextPriority = Math.max(this.nextPriority, taken + 1);
    const { sqrefs, priorities, copies } = x14;
    return { sqrefs, priorities, copies };
  }

  /**
   * Where the sheet's Excel 2010 rules land when the elements are copied,
   * with a name of its own for each copy. The numbers are filled in later:
   * a rule no 2007 element names takes one from {@link renumber}, a twin
   * the number of the rule it is written beside ({@link nameTwins}).
   */
  private planExtensions(band: CellRange, dRow: number, dCol: number) {
    const written = this.extensions();
    if (written === undefined) return undefined;
    const axis = dRow !== 0 ? 'row' : 'col';
    const list = cfExtensionList(written, this.ns.bindings);
    const sqrefs = new Map<number, readonly CellRange[]>();
    const priorities = new Map<number, (number | undefined)[]>();
    const copies: Copy[] = [];
    const foreign: Foreign[] = [];
    const taken: number[] = [];
    /** Which format and rule each name belongs to. */
    const named = new Map<string, { at: number; rule: number }>();
    const basis = this.twinCells();
    list.forEach((item, at) => {
      item.ids.forEach((id, rule) => {
        // A rule with a number of its own is a rule of its own: its `id`
        // is not read then (MS-XLSX, CT_CfRule).
        if (id !== undefined && item.priorities[rule] === undefined)
          named.set(id, { at, rule });
      });
      // A twin lands where its 2007 element lands: the two are on the same
      // cells, but a sqref may split them into other ranges, and it is the
      // ranges that decide what a copy joins.
      const cells = twinCellsOf(item, basis) ?? item.ranges;
      const parts = copiedParts(cells, band, dRow, dCol);
      const { ranges, apart } = landing(cells, parts, axis);
      if (apart.length < parts.length) sqrefs.set(at, ranges);
      if (apart.length === 0) return;
      copies.push({
        at,
        ids: item.ids.map(() => newRuleId()),
        priorities: item.priorities.map(() => undefined),
        ranges: apart,
        dRow: topLeft(apart).row - topLeft(cells).row,
        dCol: topLeft(apart).col - topLeft(cells).col,
      });
    });
    // Every rule that writes a number of its own is numbered here, the
    // copies before everything, as Excel numbers them; one that writes
    // none is written beside a 2007 rule and takes its number.
    const place = (
      at: number,
      rule: number,
      priority: number,
      copy: Copy | undefined,
    ) => {
      foreign.push({
        priority,
        first: copy !== undefined,
        take: (next) => {
          taken.push(next);
          if (copy) copy.priorities[rule] = next;
          else
            priorities.set(
              at,
              withAt(priorities.get(at), rule, next, list[at]!.ids.length),
            );
        },
      });
    };
    const each = (at: number, copy: Copy | undefined) =>
      list[at]!.priorities.forEach((priority, rule) => {
        if (priority !== undefined) place(at, rule, priority, copy);
      });
    list.forEach((_, at) => each(at, undefined));
    for (const copy of copies) each(copy.at, copy);
    if (sqrefs.size === 0 && copies.length === 0 && foreign.length === 0)
      return undefined;
    return { foreign, taken, list, named, copies, sqrefs, priorities };
  }

  /**
   * Gives each copied 2007 rule the name of its twin's copy, so the two
   * stay a pair.
   */
  private nameTwins(
    items: readonly Item[],
    pasted: ReadonlySet<Item>,
    x14: NonNullable<ReturnType<ConditionalFormats['planExtensions']>>,
  ): void {
    for (const item of items) {
      if (!pasted.has(item)) continue;
      item.twinIds = twinNames(item).map((name) => {
        const at = name !== undefined && x14.named.get(name);
        return at
          ? x14.copies.find((one) => one.at === at.at)!.ids[at.rule]
          : undefined;
      });
    }
  }

  /** The cells of the 2007 element each Excel 2010 rule is written beside. */
  private twinCells(): Map<string, readonly CellRange[]> {
    const cells = new Map<string, readonly CellRange[]>();
    for (const item of this.items) {
      if (item.removed) continue;
      for (const name of twinNames(item))
        if (name !== undefined) cells.set(name, item.ranges);
    }
    return cells;
  }

  /**
   * The ranges and rules a copy of `item`'s part on `band` would have.
   * `from` is where the element is when the copy is made, which is not
   * where it is written when an insert has still to move it.
   */
  private copied(
    item: Item,
    band: CellRange,
    dRow: number,
    dCol: number,
    from: readonly CellRange[] = item.ranges,
  ) {
    // Copies landing in the rule's own ranges (grown over them by the
    // insert) are already its cells, as in Excel.
    const ranges = subtractAll(
      from.flatMap((range) => {
        const part = intersect(range, band);
        return part ? [offsetRange(part, dRow, dCol)] : [];
      }),
      [...from],
    );
    if (ranges.length === 0) return undefined;
    // The formulas count from the top-left cell, which the copy has anew.
    return {
      ranges,
      rules: rebased(item.rules, topLeft([...from]), topLeft(ranges)),
    };
  }

  private moved(item: Item, edit: AxisEdit, scope: ShiftScope) {
    return shiftRule(
      { ranges: item.ranges, formulas: item.rules.flatMap(formulasOf) },
      edit,
      scope,
    );
  }

  /** Edits for the elements, writing new ones with the bindings of `scope`. */
  changes(scope: Scope): CfChanges {
    const replaced = new Map<number, string>();
    let added = '';
    for (const item of this.items) {
      if (item.source) {
        const { index } = item.source;
        // The copies of a split element follow it in its place.
        const before = replaced.get(index) ?? '';
        if (item.removed) replaced.set(index, before);
        else if (item.xml !== undefined) replaced.set(index, before + item.xml);
        else if (item.sqref === undefined)
          replaced.set(index, before + withSqref(item.source.xml, item.ranges));
      } else if (!item.removed) {
        added += elementMarkup(scope, item);
      }
    }
    return { replaced, added };
  }
}

const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
/** The `uri` of the `<ext>` a rule names its Excel 2010 half in. */
const TWIN_EXT_URI = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main';

/**
 * The ranges (`xm:sqref`) and highest rule priority (`x14:cfRule`) of the
 * `x14:conditionalFormatting` elements in the sheet's `<extLst>`, read from
 * the markup as it stands (those rules move with an edit, so the ranges
 * are read again each time). Names are
 * judged by namespace wherever the prefixes are declared (on the root, an
 * ancestor or the element itself), and attribute values as decoded.
 */
export function readExtensions(
  markup: string,
  rootBindings: ReadonlyMap<string, string>,
): { ranges: CellRange[]; priority: number } {
  const ranges: CellRange[] = [];
  let priority = 0;
  const walk = (
    node: OutlineNode,
    outer: ReadonlyMap<string, string>,
    inFormat: boolean,
  ): void => {
    const bindings = bind(outer, node.attributes);
    const colon = node.name.indexOf(':');
    const uri = bindings.get(colon === -1 ? '' : node.name.slice(0, colon));
    const local = node.name.slice(colon + 1);
    if (inFormat && uri === NS_XM && local === 'sqref')
      for (const range of rangesOf(textOf(markup, node))) ranges.push(range);
    const rule = inFormat && uri === NS_X14 && local === 'cfRule';
    if (rule) {
      const value = Number(
        node.attributes.find((a) => a.name === 'priority')?.value,
      );
      if (Number.isFinite(value)) priority = Math.max(priority, value);
    }
    // What a format holds is read however deep it is written: a rule
    // under a compatibility wrapper (`mc:AlternateContent`) is one of
    // its rules, and a number it writes is one the sheet has given out.
    // Inside a rule the search stops, as it does where the rules are
    // moved (see `shiftCfExtensions`).
    const inside =
      !rule &&
      (inFormat || (uri === NS_X14 && local === 'conditionalFormatting'));
    for (const child of node.children) walk(child, bindings, inside);
  };
  walk(outline(markup, Number.MAX_SAFE_INTEGER), rootBindings, false);
  return { ranges, priority };
}

/** What a `<conditionalFormatting>` may hold (an `extLst` in a rule is its Excel 2010 twin). */
const SHAPES: Shapes = {
  conditionalFormatting: ['cfRule'],
  cfRule: ['formula', 'colorScale', 'dataBar', 'iconSet', 'extLst'],
  colorScale: ['cfvo', 'color'],
  dataBar: ['cfvo', 'color'],
  iconSet: ['cfvo'],
  formula: [],
  cfvo: [],
  color: [],
};

/**
 * Formulas in a rule, threshold values included: any of them may hold a
 * reference (`<cfvo type="num" val="$A$1"/>` too).
 */
function formulasOf(rule: CfRule): string[] {
  return [
    ...rule.formulas,
    ...thresholdsOf(rule).flatMap((t) =>
      t.value === undefined ? [] : [t.value],
    ),
  ];
}

/**
 * What may make a rule read relative to its top-left cell: its formulas and
 * formula thresholds (one without a value counts, to be safe).
 */
function anchorFormulas(rule: CfRule): string[] {
  return [
    ...rule.formulas,
    ...thresholdsOf(rule)
      .filter((t) => t.type === 'formula')
      .map((t) => t.value ?? ''),
  ];
}

/** A rule's thresholds, in the order {@link ruleSlots} finds them. */
function thresholdsOf(rule: CfRule): readonly Threshold[] {
  return [
    ...(rule.colorScale?.thresholds ?? []),
    ...(rule.dataBar?.thresholds ?? []),
    ...(rule.iconSet?.thresholds ?? []),
  ];
}

/** The rule with new formulas, given in the order of {@link formulasOf}. */
function withFormulas(rule: CfRule, formulas: readonly string[]): CfRule {
  let next = rule.formulas.length;
  const moved = (list: readonly Threshold[]) =>
    list.map((t) =>
      t.value === undefined ? t : { ...t, value: formulas[next++]! },
    );
  const out = { ...rule, formulas: formulas.slice(0, next) };
  if (rule.colorScale)
    out.colorScale = {
      ...rule.colorScale,
      thresholds: moved(rule.colorScale.thresholds),
    };
  if (rule.dataBar)
    out.dataBar = {
      ...rule.dataBar,
      thresholds: moved(rule.dataBar.thresholds),
    };
  if (rule.iconSet)
    out.iconSet = {
      ...rule.iconSet,
      thresholds: moved(rule.iconSet.thresholds),
    };
  return out;
}

/** Where a read rule's parts are in `xml`, in the order of {@link formulasOf}. */
function ruleSlots(xml: string, rule: Located): RuleSlots {
  const children = childrenOf(rule);
  const span = (node: OutlineNode): Span => ({
    start: node.open.start,
    end: node.open.end,
  });
  const thresholds = (local: string) =>
    children
      .filter((c) => is(c, local))
      .flatMap((c) => childrenOf(c))
      .filter(
        (v) => is(v, 'cfvo') && v.node.attributes.some((a) => a.name === 'val'),
      )
      .map((v) => span(v.node));
  return {
    tag: span(rule.node),
    formulas: children
      .filter((c) => is(c, 'formula'))
      .map((c) => slotOf(xml, c.node, 0)),
    thresholds: [
      ...thresholds('colorScale'),
      ...thresholds('dataBar'),
      ...thresholds('iconSet'),
    ],
  };
}

/**
 * Numbers every rule's priority again, 1 and up in the order they apply,
 * a copy of a split element right after its original (whose cells it does
 * not share), and the elements of `first` (pasted copies) before all others.
 * Returns the elements whose priorities changed.
 */
function renumber(
  items: readonly Item[],
  first: ReadonlySet<Item> = new Set(),
  foreign: readonly Foreign[] = [],
): Set<Item> {
  const order: {
    item: Item | undefined;
    take?: Foreign['take'];
    rule: number;
    priority: number;
    first: number;
    copy: number;
    at: number;
  }[] = [];
  items.forEach((item, at) => {
    if (item.removed) return;
    item.rules.forEach((rule, i) =>
      order.push({
        item,
        rule: i,
        priority: rule.priority,
        first: first.has(item) ? 0 : 1,
        copy: item.copy ?? 0,
        at,
      }),
    );
  });
  for (const rule of foreign)
    order.push({
      item: undefined,
      take: rule.take,
      rule: 0,
      priority: rule.priority,
      first: rule.first ? 0 : 1,
      copy: 0,
      at: items.length,
    });
  order.sort(
    (a, b) =>
      a.first - b.first ||
      a.priority - b.priority ||
      a.copy - b.copy ||
      a.at - b.at,
  );
  const changed = new Set<Item>();
  order.forEach(({ item, take, rule }, i) => {
    if (!item) {
      take!(i + 1);
      return;
    }
    if (item.rules[rule]!.priority === i + 1) return;
    const rules = [...item.rules];
    rules[rule] = { ...rules[rule]!, priority: i + 1 };
    item.rules = rules;
    changed.add(item);
  });
  return changed;
}

/**
 * A rule numbered in the same space as the sheet's `<conditionalFormatting>`
 * elements but written elsewhere: an Excel 2010 rule of the `<extLst>` with
 * no 2007 twin to take its number from.
 */
interface Foreign {
  readonly priority: number;
  /** Whether it is a pasted copy, which applies before all the others. */
  readonly first: boolean;
  /** Called with the number it takes. */
  readonly take: (priority: number) => void;
}

/** The copies of `ranges` on `band`, less those landing in `ranges` already. */
function copiedParts(
  ranges: readonly CellRange[],
  band: CellRange,
  dRow: number,
  dCol: number,
): CellRange[] {
  return subtractAll(
    ranges.flatMap((range) => {
      const part = intersect(range, band);
      return part ? [offsetRange(part, dRow, dCol)] : [];
    }),
    ranges,
  );
}

/**
 * The Excel 2010 rule each rule of an element names now, one per rule: a
 * copy names the twin's copy, not the one the file wrote it beside.
 */
function twinNames(item: Item): (string | undefined)[] {
  if (!item.source) return [...item.twinIds!];
  return item.source.twins.map(
    (twin, rule) => item.twinIds?.[rule] ?? twin?.id,
  );
}

/** The cells of the 2007 element a format is written beside, if it is one. */
function twinCellsOf(
  format: CfExtension,
  cells: ReadonlyMap<string, readonly CellRange[]>,
): readonly CellRange[] | undefined {
  return format.ids.reduce<readonly CellRange[] | undefined>(
    (found, id, rule) =>
      found ??
      (id === undefined || format.priorities[rule] !== undefined
        ? undefined
        : cells.get(id)),
    undefined,
  );
}

/** The Excel 2010 rules a 2007 element can be written beside, and every rule. */
function extensionNames(list: readonly CfExtension[]): {
  named: Map<string, CfExtension>;
  held: Set<string>;
} {
  const named = new Map<string, CfExtension>();
  const held = new Set<string>();
  for (const item of list)
    item.ids.forEach((id, rule) => {
      if (id === undefined) return;
      held.add(id);
      // A rule with a number of its own is a rule of its own: its `id`
      // is not read then (MS-XLSX, CT_CfRule).
      if (item.priorities[rule] === undefined) named.set(id, item);
    });
  return { named, held };
}

/** Whether two sets of ranges are the same ranges, written the same way. */
function sameRanges(a: readonly CellRange[], b: readonly CellRange[]): boolean {
  return sqrefOf(a) === sqrefOf(b);
}

/** Whether two sets of ranges are on the same cells, however they are written. */
function sameCells(a: readonly CellRange[], b: readonly CellRange[]): boolean {
  return subtractAll(a, b).length === 0 && subtractAll(b, a).length === 0;
}

/** A copy of one Excel 2010 conditional format, while its numbers are settled. */
interface Copy {
  readonly at: number;
  readonly ids: readonly string[];
  readonly priorities: (number | undefined)[];
  readonly ranges: readonly CellRange[];
  readonly dRow: number;
  readonly dCol: number;
}

/** A name for a new Excel 2010 rule, in the braces Excel writes them in. */
function newRuleId(): string {
  return `{${globalThis.crypto.randomUUID().toUpperCase()}}`;
}

/** The list with `value` at `at`, filling it out to `length` first. */
function withAt(
  list: readonly (number | undefined)[] | undefined,
  at: number,
  value: number,
  length: number,
): (number | undefined)[] {
  const next = list ? [...list] : (Array.from({ length }) as undefined[]);
  next[at] = value;
  return next;
}

/**
 * Where ranges stand once the copies `parts` land on them: those beside one
 * of them along the copy join it, the rest stand apart as a rule of their
 * own (the copies already inside `ranges` are left out by the caller).
 */
function landing(
  ranges: readonly CellRange[],
  parts: readonly CellRange[],
  axis: 'row' | 'col',
): { ranges: CellRange[]; apart: CellRange[] } {
  const joined = [...ranges];
  const apart: CellRange[] = [];
  for (const part of parts) {
    const at = joined.findIndex((range) => beside(part, range, axis));
    if (at === -1) apart.push(part);
    else joined[at] = union(joined[at]!, part);
  }
  return { ranges: joined, apart };
}

/** Rules whose formulas and thresholds count from `to` instead of `from`. */
function rebased(
  rules: readonly CfRule[],
  from: { row: number; col: number },
  to: { row: number; col: number },
): CfRule[] {
  return rules.map((rule) =>
    withFormulas(
      rule,
      formulasOf(rule).map((formula) =>
        wrapFormula(formula, to.row - from.row, to.col - from.col),
      ),
    ),
  );
}

/** Whether `part` is right beside `range` along `axis`, as wide as it. */
function beside(
  part: CellRange,
  range: CellRange,
  axis: 'row' | 'col',
): boolean {
  return axis === 'row'
    ? part.left === range.left &&
        part.right === range.right &&
        (part.top === range.bottom + 1 || part.bottom + 1 === range.top)
    : part.top === range.top &&
        part.bottom === range.bottom &&
        (part.left === range.right + 1 || part.right + 1 === range.left);
}

function union(a: CellRange, b: CellRange): CellRange {
  return {
    top: Math.min(a.top, b.top),
    bottom: Math.max(a.bottom, b.bottom),
    left: Math.min(a.left, b.left),
    right: Math.max(a.right, b.right),
  };
}

/**
 * A read element with its current ranges, formulas, thresholds and
 * priorities, the rest as written; a copy drops the revision id.
 */
function rewrite(item: Item): string {
  const source = item.source!;
  const edits: Edit[] = [];
  item.rules.forEach((rule, i) => {
    const slots = source.slots[i]!;
    const before = source.rules[i]!;
    const tag = (span: Span, name: string, value: string): Edit => ({
      ...span,
      text: editTag(source.xml.slice(span.start, span.end), [[name, value]]),
    });
    if (rule.priority !== before.priority)
      edits.push(tag(slots.tag, 'priority', String(rule.priority)));
    // A copy's twin in `<extLst>` is a rule of its own, named anew.
    const twin = source.twins[i];
    const named = item.twinIds?.[i];
    if (twin && named !== undefined && named !== twin.id)
      edits.push(fillSlot(twin.slot, named));
    rule.formulas.forEach((formula, j) => {
      if (formula !== before.formulas[j])
        edits.push(fillSlot(slots.formulas[j]!, formula));
    });
    const then = thresholdsOf(before).filter((t) => t.value !== undefined);
    thresholdsOf(rule)
      .filter((t) => t.value !== undefined)
      .forEach((t, j) => {
        if (t.value !== then[j]!.value)
          edits.push(tag(slots.thresholds[j]!, 'val', t.value!));
      });
  });
  const xml = splice(source.xml, edits);
  const end = startTagEnd(xml);
  const start = xml.slice(0, end);
  return withSqref(
    (item.copy ? withoutUid(start, source.revisionIds) : start) +
      xml.slice(end),
    item.ranges,
  );
}

function parseRule(xml: string, rule: Located): CfRule {
  const get = (name: string) =>
    rule.node.attributes.find((a) => a.name === name)?.value;
  const flag = (name: string) => isTrue(get(name));
  const number = (name: string) => {
    const value = get(name);
    return value === undefined ? undefined : Number(value);
  };
  const type = get('type');
  const children = childrenOf(rule);
  const out: Record<string, unknown> = {
    type: (CF_TYPES as readonly string[]).includes(type!) ? type : 'expression',
    priority: number('priority') ?? 0,
    formulas: children
      .filter((c) => is(c, 'formula'))
      .map((c) => textOf(xml, c.node)),
  };
  for (const name of ['operator', 'text', 'timePeriod'])
    if (get(name) !== undefined) out[name] = get(name);
  for (const name of ['dxfId', 'rank', 'stdDev'])
    if (get(name) !== undefined) out[name] = number(name);
  for (const name of [
    'stopIfTrue',
    'percent',
    'bottom',
    'aboveAverage',
    'equalAverage',
  ])
    if (get(name) !== undefined) out[name] = flag(name);
  for (const child of children) {
    const thresholds = childrenOf(child)
      .filter((c) => is(c, 'cfvo'))
      .map(parseThreshold);
    const colors = childrenOf(child)
      .filter((c) => is(c, 'color'))
      .map((c) => parseColor(c.node));
    const attribute = (name: string) =>
      child.node.attributes.find((a) => a.name === name)?.value;
    const optional = (name: string) => {
      const value = attribute(name);
      return value === undefined ? {} : { [name]: isTrue(value) };
    };
    if (is(child, 'colorScale')) out.colorScale = { thresholds, colors };
    else if (is(child, 'dataBar'))
      out.dataBar = {
        thresholds,
        ...(colors[0] ? { color: colors[0] } : {}),
        ...optional('showValue'),
      };
    else if (is(child, 'iconSet'))
      out.iconSet = {
        iconSet: attribute('iconSet') ?? '3TrafficLights1',
        thresholds,
        ...optional('showValue'),
        ...optional('reverse'),
      };
  }
  return out as unknown as CfRule;
}

function parseThreshold(cfvo: Located): Threshold {
  const get = (name: string) =>
    cfvo.node.attributes.find((a) => a.name === name)?.value;
  const type = get('type');
  const value = get('val');
  const gte = get('gte');
  return {
    type: (CFVO_TYPES as readonly string[]).includes(type!)
      ? (type as Threshold['type'])
      : 'num',
    ...(value === undefined ? {} : { value }),
    ...(gte === undefined ? {} : { gte: isTrue(gte) }),
  };
}

/** A new `<conditionalFormatting>` with its rules. */
function elementMarkup(scope: Scope, item: Item): string {
  const { ranges, rules } = item;
  const twins = twinNames(item);
  const element = scope.element('conditionalFormatting');
  const inner = element.inner;
  let body = '';
  rules.forEach((rule, at) => {
    body += ruleMarkup(inner, rule, twins[at]);
  });
  return `<${element.open} sqref="${sqrefOf(ranges)}">${body}</${element.name}>`;
}

function ruleMarkup(
  scope: Scope,
  rule: CfRule,
  twin: string | undefined,
): string {
  const bool = (value: boolean | undefined) =>
    value === undefined ? undefined : value ? '1' : '0';
  const attributes = attributeList([
    ['type', rule.type],
    ['dxfId', rule.dxfId?.toString()],
    ['priority', String(rule.priority)],
    ['stopIfTrue', rule.stopIfTrue ? '1' : undefined],
    ['aboveAverage', bool(rule.aboveAverage)],
    ['percent', rule.percent ? '1' : undefined],
    ['bottom', rule.bottom ? '1' : undefined],
    ['operator', rule.operator],
    ['text', rule.text],
    ['timePeriod', rule.timePeriod],
    ['rank', rule.rank?.toString()],
    ['stdDev', rule.stdDev?.toString()],
    ['equalAverage', rule.equalAverage ? '1' : undefined],
  ]);
  const element = scope.element('cfRule');
  const inner = element.inner;
  const tag = (local: string, attrs: string, children?: string) => {
    const e = inner.element(local);
    return children === undefined
      ? `<${e.open}${attrs}/>`
      : `<${e.open}${attrs}>${children}</${e.name}>`;
  };
  const thresholdsMarkup = (thresholds: readonly Threshold[]) =>
    thresholds
      .map((t) =>
        tag(
          'cfvo',
          attributeList([
            ['type', t.type],
            ['val', t.value],
            ['gte', t.gte === false ? '0' : undefined],
          ]),
        ),
      )
      .join('');
  const color = (c: Color) => serializeColor(inner.element('color').name, c);
  let body = '';
  for (const formula of rule.formulas)
    body += tag('formula', '', escapeText(formula));
  if (rule.colorScale)
    body += tag(
      'colorScale',
      '',
      thresholdsMarkup(rule.colorScale.thresholds) +
        rule.colorScale.colors.map(color).join(''),
    );
  if (rule.dataBar)
    body += tag(
      'dataBar',
      attributeList([['showValue', bool(rule.dataBar.showValue)]]),
      thresholdsMarkup(rule.dataBar.thresholds) +
        (rule.dataBar.color ? color(rule.dataBar.color) : ''),
    );
  if (rule.iconSet)
    body += tag(
      'iconSet',
      attributeList([
        ['iconSet', rule.iconSet.iconSet],
        ['showValue', bool(rule.iconSet.showValue)],
        ['reverse', rule.iconSet.reverse ? '1' : undefined],
      ]),
      thresholdsMarkup(rule.iconSet.thresholds),
    );
  if (twin !== undefined)
    body += tag(
      'extLst',
      '',
      tag(
        'ext',
        ` uri="${TWIN_EXT_URI}" xmlns:x14="${NS_X14}"`,
        `<x14:id>${twin}</x14:id>`,
      ),
    );
  return body
    ? `<${element.open}${attributes}>${body}</${element.name}>`
    : `<${element.open}${attributes}/>`;
}
