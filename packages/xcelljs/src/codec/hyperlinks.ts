import type { CellRange } from '../model/address';
import type { AxisEdit } from '../model/shift';
import type { Relationship } from '../opc';
import type { Spelling } from './namespace';
import type { NewElement } from './scope';

import {
  formatAddress,
  formatRange,
  parseRange,
  rangeContains,
} from '../model/address';
import { shiftRange } from '../model/shift';
import { WriteError } from '../util/errors';
import { assertXmlText, escapeAttribute } from '../xml';
import { getAttribute } from './attributes';
import { outline } from './outline';
import { intersect, offsetRange, withoutUid } from './ranges';
import { RelationshipIds } from './relationship-ids';
import { Scope } from './scope';
import { editTag, startTagEnd } from './tag';

export const HYPERLINK_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

/** Excel's limits for a hyperlink's address and its ScreenTip. */
export const MAX_URL_LENGTH = 2079;
export const MAX_TOOLTIP_LENGTH = 255;

/**
 * What a picture is linked to (`<a:hlinkClick>`): an address outside the
 * workbook and, if it has one, the tip Excel shows on hover. A picture
 * carries no `location` of its own — a place in the workbook is written
 * as a fragment of the address, the way Excel writes `#Sheet1!A1`.
 */
export interface PictureLink {
  readonly url: string;
  readonly tooltip?: string | undefined;
}

/** A cell's hyperlink: an address outside the workbook, a place in it, or both. */
export interface Hyperlink {
  /**
   * External address (`https://…`, `mailto:…`, a file path). Read from a
   * file, it is whatever the file says: `javascript:…` and `file:…` come
   * back as they are. Check the scheme before making it a link in a page
   * or asking a server for it; xcelljs itself never opens one.
   */
  readonly url?: string;
  /** A place in the workbook (`'Sheet 2'!A1`, a defined name), or a fragment of `url`. */
  readonly location?: string;
  /** ScreenTip shown on hover. */
  readonly tooltip?: string;
  /** Text Excel shows for the link (the cell's own value is what is displayed). */
  readonly display?: string;
}

interface Item {
  readonly ref: string | undefined;
  readonly range: CellRange | undefined;
  readonly relationshipId: string | undefined;
  /** The name of the attribute holding `relationshipId` in `xml` (`r:id`). */
  readonly relationshipName?: string;
  /** The names of its revision ids (`xr:uid`), which a copy drops; set for read links. */
  readonly revisionIds?: readonly string[];
  readonly link: Omit<Hyperlink, 'url'>;
  /** Original markup, for items read from the file. */
  xml: string | undefined;
  /** What was written before it inside `<hyperlinks>`: comments, spacing. */
  readonly before?: string;
  /** A `<hyperlink>` (other children of `<hyperlinks>` are only kept). */
  readonly isLink: boolean;
}

/** A cell's own link as {@link Hyperlinks.snapshotOwn} took it. */
export interface OwnHyperlink {
  /** @internal */
  readonly item: Item | undefined;
  /** @internal The relationship this sheet added for it, if it added one. */
  readonly added: Relationship | undefined;
}

/** Excel's limit of hyperlinks on one worksheet. */
export const MAX_HYPERLINKS = 66_530;

/**
 * A sheet's `<hyperlinks>`. Items read from the file keep their markup;
 * external addresses live in the sheet's relationships, so adding or removing
 * a link also adds or removes its relationship (applied on write). Every
 * operation is constant time, so a link per row of a streamed sheet is cheap.
 */
/** The link that shows on a cell: the last one put there. */
const last = (on: Item | Item[] | undefined): Item | undefined =>
  Array.isArray(on) ? on.at(-1) : on;

export class Hyperlinks {
  /** Insertion order is file order; a Set removes in constant time. */
  private items = new Set<Item>();
  /** Where each item stands, so that one put back goes back in its place. */
  private readonly placeOf = new WeakMap<Item, number>();
  /** The same for the relationships this sheet added, which are written in order. */
  private readonly relationshipPlaceOf = new Map<string, number>();
  private places = 0;
  /** Single-cell links by `row * 16384 + col`; links over ranges are scanned. */
  /**
   * Links on one cell, by cell. Copies can put several on a cell; the last
   * one wins, as Excel shows one, and removing it uncovers the one before.
   */
  private readonly cells = new Map<number, Item | Item[]>();
  private readonly ranges: Item[] = [];
  /** Number of `<hyperlink>` elements (other children are kept but not counted). */
  private links = 0;
  /** How many items use each relationship id. */
  private readonly uses = new Map<string, number>();
  private readonly existing: ReadonlyMap<string, Relationship>;
  private addedById = new Map<string, Relationship>();
  private modified = false;
  /** Bindings inside `<hyperlinks>`, where new links are written. */
  private readonly scope: Scope;
  /** Ids to remove from the sheet's `.rels`. */
  readonly removed = new Set<string>();

  constructor(
    markup: string | undefined,
    ns: Spelling,
    relationships: readonly Relationship[],
    /** Shared with the sheet's other relationships (tables). */
    private readonly ids = new RelationshipIds(relationships.map((r) => r.id)),
  ) {
    this.existing = new Map(relationships.map((r) => [r.id, r]));
    this.scope = Scope.of(ns);
    if (!markup) return;
    const root = outline(markup, 1);
    const scope = (this.scope = this.scope.enter(root.attributes));
    /** Where the last child ended, so what is written between them stays. */
    let after = root.open.end;
    for (const child of root.children) {
      // By namespace: a z:hyperlink is kept but not a link, and an r: prefix
      // declared on the element itself still yields its relationship id.
      const childScope = scope.enter(child.attributes);
      const get = (name: string) => getAttribute(child.attributes, name);
      const isLink = childScope.local(child.name) === 'hyperlink';
      const ref = isLink ? get('ref') : undefined;
      const link: { -readonly [K in keyof Item['link']]: string } = {};
      for (const name of ['location', 'tooltip', 'display'] as const) {
        const value = get(name);
        if (value !== undefined) link[name] = value;
      }
      const relationship = isLink
        ? childScope.relationshipAttributeOf(child.attributes, 'id')
        : undefined;
      this.index({
        ref,
        range: ref === undefined ? undefined : parseRange(ref),
        relationshipId: relationship?.value,
        ...(relationship && { relationshipName: relationship.name }),
        revisionIds: childScope.revisionIds(child.attributes),
        link,
        xml: markup.slice(child.open.start, child.close.end),
        before: markup.slice(after, child.open.start),
        isLink,
      });
      after = child.close.end;
    }
    this.tail = markup.slice(after, root.close.start);
  }

  /** What was written after the last element inside `<hyperlinks>`. */
  private readonly tail: string = '';

  /**
   * Rewrites where the links inside the workbook point, where `map`
   * says something else: what renaming a sheet does to them. A link out
   * of the workbook (one with a `url`) points into another file, so its
   * place there is not ours to rewrite. The element is edited where it
   * stands, so what else it says — a revision id, anything xcelljs does
   * not model — stays with it.
   */
  mapLocations(map: (location: string) => string): void {
    for (const item of this.items) {
      const held = item.link.location;
      if (!item.isLink || held === undefined) continue;
      if (item.relationshipId !== undefined) continue;
      const location = map(held);
      if (location === held) continue;
      (item.link as { location?: string }).location = location;
      if (item.xml !== undefined)
        item.xml = editTag(item.xml, [['location', location]]);
      this.modified = true;
    }
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Number of `<hyperlink>` elements. */
  get size(): number {
    return this.links;
  }

  /** Relationships to add to the sheet's `.rels`. */
  get added(): Relationship[] {
    return [...this.addedById.values()];
  }

  /** The hyperlink on a cell, from a link on that cell or on a range holding it. */
  get(row: number, col: number): Hyperlink | undefined {
    const item = this.find(row, col);
    if (!item) return undefined;
    const url = item.relationshipId && this.urlOf(item.relationshipId);
    return url ? { url, ...item.link } : { ...item.link };
  }

  /** Every link with the cell or range it is on (`ref`), in file order. */
  list(): (Hyperlink & { readonly ref: string })[] {
    const out = [];
    for (const item of this.items) {
      if (!item.isLink || item.ref === undefined) continue;
      const url = item.relationshipId && this.urlOf(item.relationshipId);
      out.push({ ref: item.ref, ...(url ? { url } : {}), ...item.link });
    }
    return out;
  }

  /**
   * Whether a link is on this cell itself, rather than on a range that
   * holds it. Only its own can be changed from the cell.
   */
  owns(row: number, col: number): boolean {
    return last(this.cells.get(row * COLUMNS + col)) !== undefined;
  }

  /**
   * The link on this cell itself, to put back with {@link restoreOwn}: the
   * item with the markup it was read with, and the relationship it points
   * to, so that a write undone leaves the file as it was. A link over a
   * range is not the cell's and is not taken.
   */
  snapshotOwn(row: number, col: number): OwnHyperlink {
    const item = last(this.cells.get(row * COLUMNS + col));
    const id = item?.relationshipId;
    return {
      item,
      // Only one this sheet added: an existing one is in the package
      // already and `release` cannot take it out of `existing`.
      added: id === undefined ? undefined : this.addedById.get(id),
    };
  }

  /**
   * Puts back what {@link snapshotOwn} took. Nothing is checked, so this
   * is for undoing a write the sheet has already allowed.
   */
  restoreOwn(row: number, col: number, taken: OwnHyperlink): void {
    const own = last(this.cells.get(row * COLUMNS + col));
    if (own === taken.item) return;
    if (own) this.remove(own);
    const { item, added } = taken;
    if (item) {
      const place = this.placeOf.get(item)!;
      this.index(item);
      // Back where it stood: the items are written in the order they were
      // put here, and a link at the end of `<hyperlinks>` is not the file
      // the sheet had.
      this.items = reinsert(
        this.items,
        item,
        (other) => this.placeOf.get(other)! > place,
      );
      this.placeOf.set(item, place);
      const id = item.relationshipId;
      if (id !== undefined) {
        // Removing the link took its relationship out with it: nothing
        // else used it, or the item would still be here.
        if (added) {
          const at = this.relationshipPlaceOf.get(id)!;
          this.addedById.set(id, added);
          this.addedById = reinsertKey(
            this.addedById,
            id,
            (other) => this.relationshipPlaceOf.get(other)! > at,
          );
        }
        this.removed.delete(id);
      }
    }
    this.modified = true;
  }

  /** Sets or (with `undefined`) removes a cell's hyperlink. */
  /**
   * Everything {@link set} settles before it writes, so asking here says
   * exactly what writing would say. Hands back the cell's own link, if
   * it has one.
   */
  check(
    row: number,
    col: number,
    link: Hyperlink | undefined,
  ): Item | undefined {
    const address = formatAddress({ row, col });
    const own = last(this.cells.get(row * COLUMNS + col));
    if (!own) {
      const range = this.ranges.find((i) =>
        rangeContains(i.range!, { row, col }),
      );
      if (range)
        throw new WriteError(
          `${address} is in the hyperlink over ${range.ref}; it can only be changed as a whole`,
        );
    }
    if (link) {
      checkHyperlink(address, link);
      if (!own && this.links >= MAX_HYPERLINKS)
        throw new WriteError(
          `${address}: a worksheet holds at most ${MAX_HYPERLINKS} hyperlinks`,
        );
    } else if (own && this.links === 1 && this.items.size > 1) {
      throw new WriteError(
        `cannot remove the hyperlink on ${address}: it is the last one, and <hyperlinks> also holds elements that would be lost`,
      );
    }
    return own;
  }

  set(row: number, col: number, link: Hyperlink | undefined): void {
    const address = formatAddress({ row, col });
    const own = this.check(row, col, link);
    if (own) this.remove(own);
    if (link) {
      const { url, ...rest } = link;
      const relationshipId = url === undefined ? undefined : this.relate(url);
      this.index({
        ref: address,
        range: { top: row, left: col, bottom: row, right: col },
        relationshipId,
        link: rest,
        xml: undefined,
        isLink: true,
      });
    }
    if (own || link) this.modified = true;
  }

  /**
   * The `<hyperlink>` elements: original markup, then new ones, written with
   * the bindings in effect inside `<hyperlinks>` (declaring a namespace on
   * the element where none is in effect).
   */
  body(): string {
    let element: NewElement | undefined;
    let xml = '';
    for (const item of this.items) {
      xml += item.before ?? '';
      if (item.xml !== undefined) {
        xml += item.xml;
        continue;
      }
      element ??= this.scope.element('hyperlink');
      xml += `<${element.open} ref="${item.ref}"`;
      if (item.relationshipId)
        xml += this.scope.relationshipAttributeMarkup(
          element,
          'id',
          item.relationshipId,
        );
      for (const name of ['location', 'tooltip', 'display'] as const) {
        const value = item.link[name];
        if (value !== undefined) xml += ` ${name}="${escapeAttribute(value)}"`;
      }
      xml += '/>';
    }
    return xml + this.tail;
  }

  /**
   * Says why a row or column edit cannot move the links, or `undefined`:
   * every link would go while `<hyperlinks>` holds other elements, which
   * would be lost with it. Nothing is changed.
   */
  checkShift(edit: AxisEdit): string | undefined {
    if (this.links === 0 || this.items.size === this.links) return undefined;
    for (const item of this.items)
      if (item.isLink && (!item.range || shiftRange(item.range, edit)))
        return undefined;
    return 'it would remove every hyperlink, and <hyperlinks> also holds elements that would be lost';
  }

  /**
   * Moves the links with their cells, as Excel does: a link over a range
   * grows or shrinks with it, and one whose cells are all deleted goes
   * (with its relationship, when nothing else uses it). A link's place in
   * the workbook (`location`) is text and stays as written. Check with
   * {@link checkShift} first.
   */
  shift(edit: AxisEdit): void {
    const items = [...this.items];
    this.items.clear();
    this.cells.clear();
    this.ranges.length = 0;
    this.links = 0;
    this.uses.clear();
    const dropped: Item[] = [];
    for (const item of items) {
      // A link without a range it can be read from stays as it is.
      if (!item.range) {
        this.index(item);
        continue;
      }
      const range = shiftRange(item.range, edit);
      if (!range) {
        dropped.push(item);
        this.modified = true;
        continue;
      }
      if (
        range.top === item.range.top &&
        range.bottom === item.range.bottom &&
        range.left === item.range.left &&
        range.right === item.range.right
      ) {
        this.index(item);
        continue;
      }
      const ref = formatRange(range);
      const xml =
        item.xml === undefined
          ? undefined
          : editTag(item.xml.slice(0, startTagEnd(item.xml)), [['ref', ref]]) +
            item.xml.slice(startTagEnd(item.xml));
      this.index({ ...item, ref, range, xml });
      this.modified = true;
    }
    // Counted with the links that stay, so a target they share is kept.
    for (const { relationshipId: id } of dropped)
      if (id) this.uses.set(id, (this.uses.get(id) ?? 0) + 1);
    for (const item of dropped) this.release(item.relationshipId);
  }

  /**
   * Says why the links on the cells of `band` cannot be copied, or
   * `undefined`: a link whose cells cannot be read might be on them, and
   * the copies may not pass the sheet's limit. Nothing is changed.
   */
  checkCopy(band: CellRange): string | undefined {
    let copies = 0;
    for (const item of this.items) {
      if (!item.isLink) continue;
      if (!item.range)
        return `the cells of a hyperlink (${item.ref ?? 'no ref'}) cannot be read`;
      if (!intersect(item.range, band)) continue;
      const id = item.relationshipId;
      if (id && !this.relationshipOf(id))
        return `the target of the hyperlink on ${item.ref} (relationship ${id}) cannot be found`;
      copies++;
    }
    if (this.links + copies > MAX_HYPERLINKS)
      return `a worksheet holds at most ${MAX_HYPERLINKS} hyperlinks`;
    return undefined;
  }

  /**
   * Copies the links on the cells of `band` (the part of each on them)
   * `dRow` rows down and `dCol` columns right, onto cells without links, as
   * Excel's paste does: same target, place and tip. A copy keeps its
   * original's markup, less the revision id, and takes a relationship of its
   * own to the same target. Check with {@link checkCopy} first.
   */
  copy(band: CellRange, dRow: number, dCol: number): void {
    for (const item of [...this.items]) {
      const part = item.isLink && item.range && intersect(item.range, band);
      if (!part) continue;
      const range = offsetRange(part, dRow, dCol);
      const ref = formatRange(range);
      const relationshipId =
        item.relationshipId && this.relateCopy(item.relationshipId);
      let xml = item.xml;
      if (xml !== undefined) {
        const end = startTagEnd(xml);
        const edits: [string, string][] = [['ref', ref]];
        if (relationshipId)
          edits.push([item.relationshipName!, relationshipId]);
        xml =
          withoutUid(editTag(xml.slice(0, end), edits), item.revisionIds!) +
          xml.slice(end);
      }
      this.index({ ...item, ref, range, relationshipId, xml });
      this.modified = true;
    }
  }

  private find(row: number, col: number): Item | undefined {
    return (
      last(this.cells.get(row * COLUMNS + col)) ??
      this.ranges.find((i) => rangeContains(i.range!, { row, col }))
    );
  }

  private index(item: Item): void {
    this.items.add(item);
    this.placeOf.set(item, this.places++);
    if (item.isLink) this.links++;
    const id = item.relationshipId;
    if (id) this.uses.set(id, (this.uses.get(id) ?? 0) + 1);
    const range = item.range;
    if (!range) return;
    if (range.top === range.bottom && range.left === range.right) {
      // A later link on the same cell wins, as Excel shows only one.
      const key = range.top * COLUMNS + range.left;
      const on = this.cells.get(key);
      if (on === undefined) this.cells.set(key, item);
      else if (Array.isArray(on)) on.push(item);
      else this.cells.set(key, [on, item]);
    } else {
      this.ranges.push(item);
    }
  }

  /** Removes a single-cell link and, when nothing else uses it, its relationship. */
  private remove(item: Item): void {
    this.items.delete(item);
    this.links--;
    const key = item.range!.top * COLUMNS + item.range!.left;
    const on = this.cells.get(key);
    if (!Array.isArray(on)) this.cells.delete(key);
    else {
      on.splice(on.lastIndexOf(item), 1);
      if (on.length === 1) this.cells.set(key, on[0]!);
    }
    this.release(item.relationshipId);
  }

  /** One use of a relationship fewer; when nothing uses it, it goes. */
  private release(id: string | undefined): void {
    if (!id) return;
    const uses = this.uses.get(id)! - 1;
    if (uses > 0) {
      this.uses.set(id, uses);
      return;
    }
    this.uses.delete(id);
    if (this.addedById.delete(id)) {
      // An earlier write may already have put it in the package.
      this.removed.add(id);
    } else if (this.existing.get(id)?.type === HYPERLINK_RELATIONSHIP) {
      this.removed.add(id);
    }
  }

  private urlOf(id: string): string | undefined {
    return this.relationshipOf(id)?.target;
  }

  private relationshipOf(id: string): Relationship | undefined {
    // A removed id is used by no item, and ids are never handed out again.
    return this.addedById.get(id) ?? this.existing.get(id);
  }

  /** Adds a relationship like `id`'s (which must exist) under a new id. */
  private relateCopy(id: string): string {
    const copy = this.ids.allocate();
    this.addedById.set(copy, { ...this.relationshipOf(id)!, id: copy });
    this.relationshipPlaceOf.set(copy, this.places++);
    return copy;
  }

  /** Adds an external relationship for `url` under an id never used before. */
  private relate(url: string): string {
    const id = this.ids.allocate();
    this.addedById.set(id, {
      id,
      type: HYPERLINK_RELATIONSHIP,
      target: url,
      targetMode: 'External',
    });
    this.relationshipPlaceOf.set(id, this.places++);
    return id;
  }
}

/**
 * The set again with `value` back among the others: before the first one
 * `isLater` knows to stand after it. One walk, since a Set has no way to
 * put something in the middle.
 */
function reinsert<T>(
  items: Set<T>,
  value: T,
  isLater: (other: T) => boolean,
): Set<T> {
  const out = new Set<T>();
  for (const other of items) {
    if (other === value) continue;
    if (!out.has(value) && isLater(other)) out.add(value);
    out.add(other);
  }
  out.add(value);
  return out;
}

/** {@link reinsert} for a map, which keeps its keys in order too. */
function reinsertKey<T>(
  entries: Map<string, T>,
  key: string,
  isLater: (other: string) => boolean,
): Map<string, T> {
  const value = entries.get(key)!;
  const out = new Map<string, T>();
  for (const [other, held] of entries) {
    if (other === key) continue;
    if (!out.has(key) && isLater(other)) out.set(key, value);
    out.set(other, held);
  }
  if (!out.has(key)) out.set(key, value);
  return out;
}

/** Cell keys are `row * COLUMNS + col`. */
const COLUMNS = 16_384;

/**
 * A picture's `<a:hlinkClick>`: held to the same limits as a cell's
 * hyperlink, but it must name an address — a picture has no `location`
 * of its own to fall back on.
 */
/** A picture's link as the model holds it: its own object, and frozen. */
export function frozenLink(link: PictureLink): PictureLink {
  return Object.freeze({
    url: link.url,
    ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
  });
}

export function checkPictureLink(where: string, link: PictureLink): void {
  if (link.url === undefined) throw new WriteError(`${where} needs a url`);
  checkHyperlink(where, {
    url: link.url,
    ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
  });
}

function checkHyperlink(address: string, link: Hyperlink): void {
  if (link.url === undefined && link.location === undefined)
    throw new WriteError(`${address}: a hyperlink needs a url or a location`);
  for (const name of ['url', 'location', 'tooltip', 'display'] as const) {
    const value = link[name];
    if (value === undefined) continue;
    if (typeof value !== 'string')
      throw new TypeError(`${address}: hyperlink ${name} must be a string`);
    assertXmlText(value); // refused now, not when the file is written
  }
  if (
    link.url !== undefined &&
    (link.url === '' || link.url.length > MAX_URL_LENGTH)
  )
    throw new WriteError(
      `${address}: a hyperlink address must have 1–${MAX_URL_LENGTH} characters`,
    );
  if (link.tooltip !== undefined && link.tooltip.length > MAX_TOOLTIP_LENGTH)
    throw new WriteError(
      `${address}: a hyperlink tooltip allows ${MAX_TOOLTIP_LENGTH} characters`,
    );
}
