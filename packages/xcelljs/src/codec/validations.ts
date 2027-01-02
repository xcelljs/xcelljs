import type { CellRange } from '../model/address';
import type { AxisEdit, ShiftScope } from '../model/shift';
import type { XmlAttribute } from '../xml';
import type { Spelling } from './namespace';
import type { Scope } from './scope';

import { formatRange } from '../model/address';
import { refusalOf, shiftRule, topLeft, wrapFormula } from '../model/shift';
import { WriteError } from '../util/errors';
import { escapeText } from '../xml';
import { splice } from '../xml';
import { isTrue } from './attributes';
import {
  attributeList,
  childrenOf,
  firstChild,
  is,
  rootOf,
  textOf,
} from './fragment';
import { RangeIndex } from './range-index';
import {
  type Shapes,
  type TextSlot,
  anchorFree,
  fillSlot,
  hasExtras,
  holdsMarkup,
  intersect,
  joinRanges,
  offsetRange,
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
import { startTagEnd } from './tag';
import {
  validationExtensions,
  writeValidationExtensions,
} from './validation-extensions';

/** What a data validation can ask of a cell. */
export const VALIDATION_TYPES = [
  'any',
  'whole',
  'decimal',
  'list',
  'date',
  'time',
  'textLength',
  'custom',
] as const;
export type ValidationType = (typeof VALIDATION_TYPES)[number];

/** How a data validation can compare a cell with its formulas. */
export const VALIDATION_OPERATORS = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'lessThan',
  'lessThanOrEqual',
  'greaterThan',
  'greaterThanOrEqual',
] as const;
export type ValidationOperator = (typeof VALIDATION_OPERATORS)[number];

export const ERROR_STYLES = ['stop', 'warning', 'information'] as const;

/**
 * Excel's limit on `<dataValidation>` elements in one sheet ([MS-OI29500]
 * 2.1.1763); a file holding more is one Excel repairs.
 */
export const MAX_VALIDATIONS = 65_534;

/**
 * A data validation rule as stored (`<dataValidation>`), with formulas as
 * written (no leading `=`). `showDropDown` keeps the file's inverted sense:
 * `true` hides a list's in-cell dropdown.
 */
export interface ValidationRule {
  readonly type: ValidationType;
  readonly operator: ValidationOperator;
  readonly formula1?: string;
  readonly formula2?: string;
  readonly allowBlank: boolean;
  readonly showDropDown: boolean;
  readonly showInputMessage: boolean;
  readonly showErrorMessage: boolean;
  readonly errorStyle: (typeof ERROR_STYLES)[number];
  readonly errorTitle?: string;
  readonly error?: string;
  readonly promptTitle?: string;
  readonly prompt?: string;
}

interface Item {
  /** Ranges of `sqref` that parse; the rule applies to them. */
  ranges: CellRange[];
  /** The index entries of `ranges`. */
  entries: Entry[];
  /** The `sqref` as written, kept while the ranges are unchanged. */
  sqref: string | undefined;
  readonly rule: ValidationRule | undefined;
  /** Original markup of an element read from the file. */
  readonly xml: string | undefined;
  /** A `<dataValidation>` (other children are only kept). */
  readonly isValidation: boolean;
  /** The element as read, to write it again with new ranges and formulas. */
  readonly origin?: Origin;
  /** A copy of a split rule, which does not take the original's revision id. */
  readonly copy?: boolean;
  /**
   * Which rule of the sheet's `<extLst>` it is or is written after (see
   * {@link validationExtensions}); `undefined` for a `<dataValidation>`.
   */
  place?: number;
}

/** The sheet's `<extLst>`, which holds the rules reading other sheets. */
export interface ValidationExtensionSource {
  read(): string | undefined;
  write(markup: string): void;
}

interface Origin {
  readonly xml: string;
  readonly rule: ValidationRule;
  /** Where the formulas are in `xml`. */
  readonly slots: Partial<Record<FormulaName, TextSlot>>;
  /** Where the cells are, when they are an element of their own. */
  readonly sqrefSlot?: TextSlot;
  /** Whether every range of the `sqref` can be read, so it can move. */
  readonly readable: boolean;
  /** Whether it holds elements xcelljs does not model, which are only kept. */
  readonly extras: boolean;
  /** Whether a formula holds elements, which rewriting it would lose. */
  readonly formulaMarkup: readonly boolean[];
  /** The names of its revision ids (`xr:uid`), which a copy drops. */
  readonly revisionIds: readonly string[];
}

/** What a `<dataValidation>` may hold. */
const SHAPES: Shapes = {
  dataValidation: ['formula1', 'formula2'],
  formula1: [],
  formula2: [],
};

type FormulaName = 'formula1' | 'formula2';
const FORMULAS: readonly FormulaName[] = ['formula1', 'formula2'];

/** One range of an item, as indexed. */
/** What the rules said, to put back when a change is refused. */
interface Held {
  readonly items: {
    item: Item;
    ranges: CellRange[];
    sqref: string | undefined;
  }[];
  readonly modified: boolean;
  /** The `<extLst>`, and the place in it of each item it holds. */
  readonly extensions: string | undefined;
  readonly places: readonly (number | undefined)[];
}

interface Entry {
  readonly range: CellRange;
  readonly item: Item;
}

/**
 * A sheet's data validations: its `<dataValidations>`, and the rules reading
 * other sheets, which Excel keeps in the `<extLst>`. Those are written back
 * there as soon as they change. Elements read from the
 * file keep their markup (`xr:uid`, IME mode and the like) unless their
 * ranges change. New rules may not overlap existing ones: Excel applies one
 * rule per cell. Ranges index into a {@link RangeIndex}, so adding a rule
 * per row of a streamed sheet stays cheap.
 */
export class Validations {
  private readonly items = new Set<Item>();
  private index = new RangeIndex<Entry>();
  /** Number of `<dataValidation>` elements. */
  private validations = 0;
  /** Number of other children of `<dataValidations>`, which are only kept. */
  private kept = 0;
  private modified = false;
  /** Whether the `<extLst>` says something else than the rules it holds. */
  private stale = false;

  constructor(
    markup: string | undefined,
    private readonly ns: Spelling,
    private readonly extensions?: ValidationExtensionSource,
  ) {
    this.readElements(markup, ns);
    const written = extensions?.read();
    if (!written) return;
    validationExtensions(written, ns.bindings).forEach((read, place) => {
      const rule = readRule(read.attributes, read.formula1, read.formula2);
      this.insert({
        ranges: rangesOf(read.sqref),
        entries: [],
        sqref: read.sqref,
        rule,
        xml: read.xml,
        isValidation: true,
        place,
        origin: {
          xml: read.xml,
          rule,
          slots: read.slots,
          sqrefSlot: read.sqrefSlot,
          // One that is not read in full is not among them.
          readable: true,
          extras: false,
          formulaMarkup: [],
          revisionIds: read.revisionIds,
        },
      });
    });
  }

  private readElements(markup: string | undefined, ns: Spelling): void {
    if (!markup) return;
    const root = rootOf(markup, 3, ns);
    for (const child of childrenOf(root)) {
      const xml = markup.slice(child.node.open.start, child.node.close.end);
      if (!is(child, 'dataValidation')) {
        this.insert({
          ranges: [],
          entries: [],
          sqref: undefined,
          rule: undefined,
          xml,
          isValidation: false,
        });
        continue;
      }
      const base = child.node.open.start;
      const slots: Partial<Record<FormulaName, TextSlot>> = {};
      const formula = (local: FormulaName) => {
        const node = firstChild(child, local)?.node;
        if (node) slots[local] = slotOf(markup, node, base);
        return node && textOf(markup, node);
      };
      const sqref = child.node.attributes.find(
        (a) => a.name === 'sqref',
      )?.value;
      const rule = readRule(
        child.node.attributes,
        formula('formula1'),
        formula('formula2'),
      );
      this.insert({
        ranges: rangesOf(sqref),
        entries: [],
        sqref,
        rule,
        xml,
        isValidation: true,
        origin: {
          xml,
          rule,
          slots,
          readable: readableSqref(sqref),
          extras: hasExtras(child, 'dataValidation', SHAPES),
          // One flag per formula the rule writes, in the order they are
          // read back below. The offsets count in `markup`, which is
          // what the whole `<dataValidations>` was read from.
          formulaMarkup: FORMULAS.flatMap((name) => {
            const held = firstChild(child, name);
            return held ? [holdsMarkup(markup, held)] : [];
          }),
          revisionIds: child.scope.revisionIds(child.node.attributes),
        },
      });
    }
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Number of `<dataValidation>` elements. */
  get size(): number {
    return this.validations;
  }

  /** Every rule with its ranges, in file order. */
  list(): { ranges: string[]; rule: ValidationRule }[] {
    const out = [];
    for (const item of this.items)
      if (item.rule)
        out.push({
          ranges:
            item.sqref?.split(/\s+/).filter(Boolean) ??
            item.ranges.map(formatRange),
          rule: item.rule,
        });
    return out;
  }

  /** The rule applying to a cell, if any. */
  at(row: number, col: number): ValidationRule | undefined {
    return this.index.overlapping({
      top: row,
      left: col,
      bottom: row,
      right: col,
    })?.item.rule;
  }

  /** Adds a rule over `ranges`, which must not overlap each other or existing rules. */
  add(ranges: readonly CellRange[], rule: ValidationRule): void {
    if (this.validations >= MAX_VALIDATIONS)
      throw new WriteError(
        `a sheet takes ${MAX_VALIDATIONS} data validation rules; this one has them all`,
      );
    // The rule's own ranges go into an index of their own as they are checked.
    const own = new RangeIndex<{ range: CellRange }>();
    for (const range of ranges) {
      const hit = this.index.overlapping(range);
      const sibling = own.overlapping(range);
      if (hit || sibling)
        throw new WriteError(
          `cannot add a data validation over ${formatRange(range)}: it overlaps ${hit ? `the data validation over ${formatRange(hit.range)}` : formatRange(sibling!.range)}`,
        );
      own.add({ range });
    }
    this.insert({
      ranges: [...ranges],
      entries: [],
      sqref: undefined,
      rule,
      xml: undefined,
      isValidation: true,
    });
    this.modified = true;
  }

  /**
   * Makes `rule` the validation over `ranges`, in place of whatever covered
   * those cells. Either all of it happens or none of it does: a sheet that
   * already holds every rule Excel reads keeps the ones it has, with the
   * parts of them xcelljs only passes through.
   */
  replace(ranges: readonly CellRange[], rule: ValidationRule): void {
    // What there is to put back is every rule of the sheet, so it is only
    // taken down where something can be refused halfway: a sheet given its
    // rules cell by cell comes here once for each.
    if (!ranges.some((range) => this.index.overlapping(range))) {
      this.add(ranges, rule);
      return;
    }
    if (ranges.length === 1 && this.validations < MAX_VALIDATIONS) {
      this.remove(ranges[0]!);
      this.add(ranges, rule); // the cells are free, and there is room
      return;
    }
    const held = this.snapshot();
    try {
      for (const range of ranges) this.remove(range);
      this.add(ranges, rule);
    } catch (error) {
      this.restore(held);
      throw error;
    }
  }

  /**
   * Takes validation away from the cells of every range, all of it or
   * none of it: a range the rules cannot lose (see {@link remove})
   * leaves every one of them as it was, with the parts of them xcelljs
   * only passes through. Returns whether anything changed.
   */
  removeAll(ranges: readonly CellRange[]): boolean {
    const held = this.snapshot();
    try {
      let changed = false;
      for (const range of ranges) if (this.remove(range)) changed = true;
      return changed;
    } catch (error) {
      this.restore(held);
      throw error;
    }
  }

  /**
   * What the rules say now. The elements themselves are kept, not
   * copies, so what they hold of the file comes back untouched.
   */
  private snapshot(): Held {
    const items = [...this.items];
    return {
      items: items.map((item) => ({
        item,
        ranges: item.ranges,
        sqref: item.sqref,
      })),
      modified: this.modified,
      extensions: this.extensions?.read(),
      places: items.map((item) => item.place),
    };
  }

  /** Puts back what {@link snapshot} took down. */
  private restore(held: Held): void {
    this.takeAll();
    held.items.forEach(({ item, ranges, sqref }, i) => {
      item.ranges = ranges;
      item.sqref = sqref;
      const place = held.places[i];
      if (place !== undefined) item.place = place;
      this.insert(item);
    });
    this.modified = held.modified;
    this.extensions?.write(held.extensions ?? '');
  }

  /** Every item, which goes back in with {@link insert}. */
  private takeAll(): Item[] {
    const items = [...this.items];
    this.items.clear();
    this.index = new RangeIndex<Entry>();
    this.validations = 0;
    this.kept = 0;
    return items;
  }

  /** Notes that what the file says of `item` is not what it says now. */
  private touch(item: Item): void {
    if (item.place === undefined) this.modified = true;
    else this.stale = true;
  }

  /** Writes the rules of the `<extLst>` there, when any has changed. */
  private sync(): void {
    if (!this.stale) return;
    this.stale = false;
    const markup = this.extensions!.read()!;
    const { bindings } = this.ns;
    const held = validationExtensions(markup, bindings).map((): Item[] => []);
    for (const item of this.items)
      if (item.place !== undefined) held[item.place]!.push(item);
    this.extensions!.write(
      writeValidationExtensions(
        markup,
        bindings,
        held.map((items) => items.map(markupOf)),
      ),
    );
    held.flat().forEach((item, place) => (item.place = place));
  }

  /**
   * Removes validation from the cells of `range`: rules over them shrink to
   * the rest of their ranges, and go when nothing is left. Returns whether
   * anything changed. A rule whose formulas hold relative references
   * counts them from its top-left cell, so shrinking it may not move that
   * cell (formulas are not rewritten yet): remove the whole rule instead.
   */
  remove(range: CellRange): boolean {
    // Find every rule involved before changing anything.
    const hits = new Map<Item, Set<Entry>>();
    for (
      let hit = this.index.overlapping(range);
      hit;
      hit = this.index.overlapping(range)
    ) {
      this.index.remove(hit);
      const held = hits.get(hit.item);
      if (held) held.add(hit);
      else hits.set(hit.item, new Set([hit]));
    }
    // Only the ranges that were hit leave the index and come back cut: a
    // rule with a cell taken out of it many times over has many.
    const affected = [...hits].map(([item, cut]) => {
      const entries: Entry[] = [];
      const pieces: Entry[] = [];
      for (const entry of item.entries) {
        if (!cut.has(entry)) {
          entries.push(entry);
          continue;
        }
        for (const left of subtract(entry.range, range)) {
          const piece = { range: left, item };
          entries.push(piece);
          pieces.push(piece);
        }
      }
      return { item, entries, pieces, rest: entries.map((e) => e.range) };
    });
    try {
      const emptied = affected.filter(
        ({ item, rest }) => rest.length === 0 && item.place === undefined,
      ).length;
      if (emptied > 0 && emptied === this.validations && this.kept > 0)
        throw new WriteError(
          `cannot remove the data validation over ${formatRange(range)}: it would remove the last rule, and <dataValidations> also holds elements that would be lost`,
        );
      for (const { item, rest } of affected)
        if (
          rest.length > 0 &&
          !anchorFree([item.rule?.formula1, item.rule?.formula2]) &&
          !sameAnchor(item.ranges, rest)
        )
          throw new WriteError(
            `cannot remove data validation from ${formatRange(range)}: the rule over ${item.ranges.map(formatRange).join(' ')} has formulas relative to its top-left cell, which would move; remove the whole rule and add it again`,
          );
    } catch (error) {
      for (const cut of hits.values())
        for (const entry of cut) this.index.add(entry);
      throw error;
    }
    for (const { item, entries, pieces, rest } of affected) {
      this.touch(item);
      if (rest.length === 0) {
        this.items.delete(item);
        if (item.place === undefined) this.validations--;
      } else {
        item.ranges = rest;
        item.entries = entries;
        item.sqref = undefined;
        for (const entry of pieces) this.index.add(entry);
      }
    }
    this.sync();
    return affected.length > 0;
  }

  /**
   * Says why a row or column edit cannot move the rules, or `undefined`.
   * Nothing is changed.
   */
  checkShift(edit: AxisEdit, scope: ShiftScope): string | undefined {
    let left = 0;
    for (const item of this.items) {
      if (!item.rule) continue;
      if (item.origin?.readable === false)
        return `the ranges of a data validation (${item.sqref}) cannot be read`;
      let moved: ReturnType<Validations['moved']>;
      const refusal = refusalOf(() => (moved = this.moved(item, edit, scope)));
      if (refusal) return refusal;
      if (item.origin?.extras && moved && moved.length !== 1)
        return `the data validation over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which would be ${moved.length === 0 ? 'lost' : 'copied'}`;
      const before = FORMULAS.map((name) => item.rule![name]).filter(
        (formula) => formula !== undefined,
      );
      // Every piece of one that splits writes its formulas again, so
      // every one of them is read — and only the formula holding the
      // markup matters, since the others are written again anyway.
      const marked = item.origin?.formulaMarkup ?? [];
      if (
        moved?.some((piece) =>
          piece.formulas.some(
            (formula, i) => marked[i] === true && formula !== before[i],
          ),
        )
      )
        return `a formula of the data validation over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which rewriting it would lose`;
      if (item.place === undefined)
        left += moved === undefined ? 1 : moved.length;
    }
    if (left === 0 && this.validations > 0 && this.kept > 0)
      return 'it would remove every data validation, and <dataValidations> also holds elements that would be lost';
    return undefined;
  }

  /**
   * Moves the rules with their cells, and what their formulas read, as
   * Excel does (see {@link shiftRule}); a rule on another sheet only reads.
   * Rules whose cells all go are removed. Check with {@link checkShift}
   * first.
   */
  /** Every rule's formulas, for looking before an edit. */
  *formulas(): IterableIterator<string> {
    for (const item of this.items)
      for (const name of FORMULAS) {
        const formula = item.rule?.[name];
        if (formula !== undefined) yield formula;
      }
  }

  /**
   * Rewrites every rule's formulas with `map`, leaving the cells they are
   * over where they are: what renaming a sheet does to the formulas that
   * name it. A rule whose formulas come back unchanged is not rewritten
   * at all, so its markup stays as the file has it.
   */
  mapFormulas(map: (formula: string) => string): void {
    const items = this.takeAll();
    for (const item of items) {
      const held = item.rule;
      if (held === undefined) {
        this.insert(item);
        continue;
      }
      const rule = { ...held };
      let changed = false;
      for (const name of FORMULAS) {
        const formula = held[name];
        if (formula === undefined) continue;
        const written = map(formula);
        if (written === formula) continue;
        rule[name] = written;
        changed = true;
      }
      if (!changed) {
        this.insert(item);
        continue;
      }
      this.touch(item);
      this.insert({
        ...item,
        entries: [],
        rule,
        ...(item.origin === undefined
          ? { sqref: undefined }
          : {
              sqref: sqrefOf(item.ranges),
              xml: rewrite(item.origin, rule, item.ranges, item.copy ?? false),
            }),
      });
    }
    this.sync();
  }

  shift(edit: AxisEdit, scope: ShiftScope): void {
    const items = this.takeAll();
    for (const item of items) {
      const moved = item.rule && this.moved(item, edit, scope);
      if (!moved) {
        this.insert(item);
        continue;
      }
      this.touch(item);
      moved.forEach(({ ranges, formulas }, copy) => {
        const rule = { ...item.rule! };
        FORMULAS.filter((name) => rule[name] !== undefined).forEach(
          (name, i) => (rule[name] = formulas[i]!),
        );
        this.insert({
          ...item,
          ranges: [...ranges],
          entries: [],
          rule,
          copy: item.copy || copy > 0,
          ...(item.origin === undefined
            ? { sqref: undefined }
            : {
                sqref: sqrefOf(ranges),
                xml: rewrite(item.origin, rule, ranges, item.copy || copy > 0),
              }),
        });
      });
    }
    this.sync();
  }

  /**
   * Says why the rules on the cells of `band` cannot be copied `dRow` rows
   * down and `dCol` columns right, or `undefined`. Nothing is changed.
   */
  checkCopy(
    band: CellRange,
    dRow: number,
    dCol: number,
    insert?: AxisEdit,
  ): string | undefined {
    for (const item of this.items) {
      if (!item.rule) continue;
      if (item.origin?.readable === false)
        return `the ranges of a data validation (${item.sqref}) cannot be read`;
      // The copies are made after the insert has moved the rule and
      // taken in the cells it grew over, as `copy` makes them.
      const copied = this.copied(
        item,
        band,
        dRow,
        dCol,
        placedBy(item.ranges, insert),
      );
      if (!copied || !item.origin) continue;
      // Formulas holding elements count too: a copy rewrites them.
      if (item.origin.extras)
        return `the data validation over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which would be copied`;
      // The copy reads from where it lands, so a formula that changes
      // there is written again, without what is written inside it.
      const marked = item.origin.formulaMarkup;
      const before = FORMULAS.map((name) => item.rule![name]).filter(
        (formula) => formula !== undefined,
      );
      const after = FORMULAS.map((name) => copied.rule[name]).filter(
        (formula) => formula !== undefined,
      );
      if (marked.some((mark, i) => mark && after[i] !== before[i]))
        return `a formula of the data validation over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which copying it would lose`;
    }
    return undefined;
  }

  /**
   * Says why copies of rows or columns `first` to `last` cannot land
   * where `insert` puts them, inside
   * data validations that the insert grows over them, or `undefined`. They can when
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
    for (const item of this.items) {
      if (!item.rule) continue;
      let split: boolean | undefined;
      let source: CellRange[] | undefined;
      for (const range of item.ranges) {
        const [lo, hi] = rowAxis
          ? [range.top, range.bottom]
          : [range.left, range.right];
        if (!(lo < insert.at && insert.at <= hi)) continue;
        const refused =
          'the copies would land inside data validations that would grow over them';
        // Most often the range covers the copied cells itself; else its
        // rule's ranges on them may.
        if (lo > first || hi < last) {
          source ??= item.ranges.filter((r) =>
            rowAxis
              ? r.top <= last && r.bottom >= first
              : r.left <= last && r.right >= first,
          );
          const copied: CellRange = rowAxis
            ? { ...range, top: first, bottom: last }
            : { ...range, left: first, right: last };
          if (subtractAll([copied], source).length > 0) return refused;
        }
        // Once per rule: whether the insert splits it.
        if (split === undefined) {
          let moved: ReturnType<typeof shiftRule> | undefined;
          // What the insert refuses, it says itself.
          refusalOf(() => (moved = this.moved(item, insert, scope)));
          split = moved !== undefined && moved.length > 1;
        }
        if (split) return refused;
      }
    }
    return undefined;
  }

  /**
   * Copies the rules on the cells of `band` (the part of each on them)
   * `dRow` rows down and `dCol` columns right, onto cells without rules, as
   * Excel's paste does: each copy is a rule of its own whose formulas read
   * from the new place. Check with {@link checkCopy} first.
   */
  copy(band: CellRange, dRow: number, dCol: number): void {
    for (const item of [...this.items]) {
      const copied = item.rule && this.copied(item, band, dRow, dCol);
      if (!copied) continue;
      const { ranges, rule } = copied;
      this.insert({
        ...item,
        ranges,
        entries: [],
        rule,
        copy: true,
        ...(item.origin === undefined
          ? { sqref: undefined, xml: undefined }
          : {
              sqref: sqrefOf(ranges),
              xml: rewrite(item.origin, rule, ranges, true),
            }),
      });
      this.touch(item);
    }
    this.sync();
  }

  /** The ranges and rule a copy of `item`'s part on `band` would have. */
  private copied(
    item: Item,
    band: CellRange,
    dRow: number,
    dCol: number,
    placed: readonly CellRange[] = item.ranges,
  ) {
    // Copies landing in the rule's own ranges (grown over them by the
    // insert) are already its cells, as in Excel.
    const ranges = subtractAll(
      placed.flatMap((range) => {
        const part = intersect(range, band);
        return part ? [offsetRange(part, dRow, dCol)] : [];
      }),
      [...placed],
    );
    if (ranges.length === 0) return undefined;
    // The formulas count from the top-left cell, which the copy has anew.
    const from = topLeft([...placed]);
    const to = topLeft(ranges);
    const rule = { ...item.rule! };
    for (const name of FORMULAS)
      if (rule[name] !== undefined)
        rule[name] = wrapFormula(
          rule[name],
          to.row - from.row,
          to.col - from.col,
        );
    return { ranges, rule };
  }

  private moved(item: Item, edit: AxisEdit, scope: ShiftScope) {
    const rule = item.rule!;
    return shiftRule(
      {
        ranges: item.ranges,
        formulas: FORMULAS.map((name) => rule[name]).filter(
          (formula) => formula !== undefined,
        ),
      },
      edit,
      scope,
    );
  }

  /**
   * The children of `<dataValidations>` — original markup, then new rules —
   * and how many of them are rules.
   */
  body(scope: Scope): { xml: string; count: number } {
    const joined = this.joined();
    let xml = '';
    let count = 0;
    for (const item of this.items) {
      const ranges = joined.has(item) ? joined.get(item) : item.ranges;
      if (ranges === undefined) continue; // written with another
      if (item.place !== undefined) continue; // written in the <extLst>
      if (item.isValidation) count++;
      if (item.xml !== undefined) {
        xml += item.isValidation ? markupOf(item) : item.xml;
      } else {
        xml += ruleMarkup(scope, item.rule!, ranges);
      }
    }
    return { xml, count };
  }

  /**
   * New rules that say the same of cells side by side, which one element
   * can say: the ranges to write for the rule in the top-left corner of
   * each block, and `undefined` for the others in it. A sheet given its
   * rules cell by cell holds one for each cell, and Excel reads no more
   * than {@link MAX_VALIDATIONS}.
   *
   * Only where nothing changes for any cell. A relative reference counts
   * from the corner of a rule's ranges, so a rule that may hold one stays
   * as it is. What {@link remove} goes by decides, so that a cell can be
   * taken out of what is written here once it is read back. An element
   * read from the file stays as it is too.
   */
  private joined(): Map<Item, readonly CellRange[] | undefined> {
    const alike = new Map<string, Item[]>();
    for (const item of this.items) {
      if (item.xml !== undefined || item.ranges.length !== 1) continue;
      const key = JSON.stringify(item.rule);
      const held = alike.get(key);
      if (held) held.push(item);
      else alike.set(key, [item]);
    }
    const joined = new Map<Item, readonly CellRange[] | undefined>();
    for (const items of alike.values()) {
      const { formula1, formula2 } = items[0]!.rule!;
      if (items.length === 1 || !anchorFree([formula1, formula2])) continue;
      const corners = new Map<string, Item>();
      for (const item of items) {
        const [range] = item.ranges;
        corners.set(`${range!.top}:${range!.left}`, item);
        joined.set(item, undefined);
      }
      for (const block of joinRanges(items.map((item) => item.ranges[0]!)))
        joined.set(corners.get(`${block.top}:${block.left}`)!, [block]);
    }
    return joined;
  }

  private insert(item: Item): void {
    this.items.add(item);
    if (!item.isValidation) this.kept++;
    else if (item.place === undefined) this.validations++;
    this.indexRanges(item);
  }

  private indexRanges(item: Item): void {
    item.entries = item.ranges.map((range) => ({ range, item }));
    for (const entry of item.entries) this.index.add(entry);
  }
}

/** An element read from the file, keeping everything but its cells when they changed. */
function markupOf({ sqref, xml, ranges, rule, origin, copy }: Item): string {
  return sqref === undefined
    ? rewrite(origin!, rule!, ranges, copy ?? false)
    : xml!;
}

/** What the attributes and formulas of an element say. */
function readRule(
  attributes: readonly XmlAttribute[],
  formula1: string | undefined,
  formula2: string | undefined,
): ValidationRule {
  const get = (name: string) => attributes.find((a) => a.name === name)?.value;
  const type = get('type');
  const operator = get('operator');
  const errorStyle = get('errorStyle');
  return {
    type:
      type && (VALIDATION_TYPES as readonly string[]).includes(type)
        ? (type as ValidationType)
        : 'any',
    operator:
      operator && (VALIDATION_OPERATORS as readonly string[]).includes(operator)
        ? (operator as ValidationOperator)
        : 'between',
    ...defined('formula1', formula1),
    ...defined('formula2', formula2),
    allowBlank: isTrue(get('allowBlank')),
    showDropDown: isTrue(get('showDropDown')),
    showInputMessage: isTrue(get('showInputMessage')),
    showErrorMessage: isTrue(get('showErrorMessage')),
    errorStyle:
      errorStyle === 'warning' || errorStyle === 'information'
        ? errorStyle
        : 'stop',
    ...defined('errorTitle', get('errorTitle')),
    ...defined('error', get('error')),
    ...defined('promptTitle', get('promptTitle')),
    ...defined('prompt', get('prompt')),
  };
}

/**
 * A read element with new ranges and formulas, the rest as written; a copy
 * (a rule split in two) drops the revision id the original keeps.
 */
function rewrite(
  origin: Origin,
  rule: ValidationRule,
  ranges: readonly CellRange[],
  copy: boolean,
): string {
  const { xml } = origin;
  const edits = FORMULAS.flatMap((name) => {
    const slot = origin.slots[name];
    return slot && rule[name] !== origin.rule[name]
      ? [fillSlot(slot, rule[name]!)]
      : [];
  });
  if (origin.sqrefSlot) edits.push(fillSlot(origin.sqrefSlot, sqrefOf(ranges)));
  const moved = splice(xml, edits);
  const end = startTagEnd(moved);
  const tag = moved.slice(0, end);
  const written =
    (copy ? withoutUid(tag, origin.revisionIds) : tag) + moved.slice(end);
  return origin.sqrefSlot ? written : withSqref(written, ranges);
}

/** `{ [name]: value }` when the value is defined, else nothing. */
function defined<K extends string>(
  name: K,
  value: string | undefined,
): { [P in K]?: string } {
  return value === undefined ? {} : ({ [name]: value } as { [P in K]: string });
}

/** A new `<dataValidation>` as Excel writes it. */
function ruleMarkup(
  scope: Scope,
  rule: ValidationRule,
  ranges: readonly CellRange[],
): string {
  const flag = (on: boolean) => (on ? '1' : undefined);
  const attributes = attributeList([
    ['type', rule.type === 'any' ? undefined : rule.type],
    ['errorStyle', rule.errorStyle === 'stop' ? undefined : rule.errorStyle],
    ['operator', rule.operator === 'between' ? undefined : rule.operator],
    ['allowBlank', flag(rule.allowBlank)],
    ['showDropDown', flag(rule.showDropDown)],
    ['showInputMessage', flag(rule.showInputMessage)],
    ['showErrorMessage', flag(rule.showErrorMessage)],
    ['errorTitle', rule.errorTitle],
    ['error', rule.error],
    ['promptTitle', rule.promptTitle],
    ['prompt', rule.prompt],
    ['sqref', sqrefOf(ranges)],
  ]);
  const element = scope.element('dataValidation');
  let children = '';
  for (const local of ['formula1', 'formula2'] as const) {
    const formula = rule[local];
    if (formula === undefined) continue;
    const child = element.inner.element(local);
    children += `<${child.open}>${escapeText(formula)}</${child.name}>`;
  }
  return children
    ? `<${element.open}${attributes}>${children}</${element.name}>`
    : `<${element.open}${attributes}/>`;
}
