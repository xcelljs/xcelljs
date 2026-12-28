import type { CellRange } from '../model/address';
import type { AxisEdit } from '../model/shift';
import type { Scope } from './scope';

import { formatRange, parseRange } from '../model/address';
import { shiftRange } from '../model/shift';
import { WriteError } from '../util/errors';
import { escapeAttribute } from '../xml';
import { RangeIndex, type Ranged } from './range-index';
import { editTag } from './tag';

/** A child of `<mergeCells>` as read from a file. */
export interface MergeSource {
  /** `ref` of a `<mergeCell>`; `undefined` for one without it, or another element. */
  readonly ref: string | undefined;
  /** The element's original markup, written back unchanged. */
  readonly xml: string;
  /** Whether it is a `<mergeCell>` (counted in `count`). */
  readonly isMergeCell: boolean;
  /** Whether it is a comment, which goes if `<mergeCells>` itself goes. */
  readonly isComment?: boolean;
}

interface Merge {
  /** Changed in place by {@link Merges.resize}, which keeps the entry. */
  ref: string | undefined;
  /** `undefined` when there is no reference or it does not parse; kept as written. */
  range: CellRange | undefined;
  /** Original markup, for entries read from the file. */
  xml: string | undefined;
  readonly isMergeCell: boolean;
  readonly isComment: boolean;
}

/**
 * A sheet's merged ranges (`<mergeCells>`), in file order. Entries read from
 * a file keep their original markup (attributes and children xcelljs does
 * not model, P2); only new merges are generated. New merges are checked
 * against existing ones through a grid index, so adding many merges stays
 * near linear however they are laid out (exceljs#2689). Of two that
 * overlap Excel drops the later (16.118, 2026-12-23), so one is refused
 * (P3), and one read from a file is found before a save (`validate`). A
 * merge of a single cell merges nothing and is refused too, though Excel
 * opens a file holding one; those read from a file are kept.
 */
export class Merges {
  /** Insertion order is file order; a Set removes in constant time. */
  private readonly items = new Set<Merge>();
  private readonly index = new RangeIndex<Merge & Ranged>();
  /** Number of `<mergeCell>` elements, kept as items come and go. */
  private mergeCells = 0;
  /**
   * Children of `<mergeCells>` that are neither a merge nor a comment:
   * markup xcelljs does not model and cannot put anywhere else, so the
   * last merge may not go while one of them is there. A comment does
   * not hold the container open — it goes with it (apps/docs/migration.md).
   */
  private unmodelled = 0;
  /** How many times the merges have changed; `modified` reads it. */
  private changes = 0;

  constructor(sources: readonly (MergeSource | string)[] = []) {
    for (const source of sources) {
      const { ref, xml, isMergeCell, isComment } =
        typeof source === 'string'
          ? { ref: source, xml: undefined, isMergeCell: true, isComment: false }
          : source;
      this.insert({
        ref,
        range: ref === undefined ? undefined : parseRange(ref),
        xml,
        isMergeCell,
        isComment: isComment === true,
      });
    }
  }

  /** Said on every write: the count is what {@link edits} gives. */
  private change(): void {
    this.changes++;
  }

  get isModified(): boolean {
    return this.changes > 0;
  }

  /** How many changes the merges have taken. */
  get edits(): number {
    return this.changes;
  }

  /** Number of `<mergeCell>` elements. */
  get size(): number {
    return this.mergeCells;
  }

  /** References in file order. */
  get refs(): string[] {
    const refs = [];
    for (const { ref } of this.items) if (ref !== undefined) refs.push(ref);
    return refs;
  }

  /** Merges `range`. Throws if it is a single cell or overlaps a merged range. */
  add(range: CellRange): void {
    if (range.top === range.bottom && range.left === range.right)
      throw new WriteError(
        `cannot merge ${formatRange(range)}: a merge needs more than one cell`,
      );
    const hit = this.find(range);
    if (hit)
      throw new WriteError(
        `cannot merge ${formatRange(range)}: it overlaps the merged range ${hit.ref}`,
      );
    this.insert({
      ref: formatRange(range),
      range,
      xml: undefined,
      isMergeCell: true,
      isComment: false,
    });
    this.change();
  }

  /**
   * Changes a merge's range, keeping the entry: it stays where it is in
   * the file and keeps everything else it carries, and only its `ref`
   * changes. That is what growing a merged block needs — taking it out
   * and adding it again would move it to the end and drop whatever
   * markup it held (P2). Returns whether `from` was merged; throws,
   * changing nothing, where `to` is a single cell or overlaps another
   * merge.
   */
  resize(from: CellRange, to: CellRange): boolean {
    const hit = this.index.exact(from);
    if (!hit) return false;
    if (to.top === to.bottom && to.left === to.right)
      throw new WriteError(
        `cannot merge ${formatRange(to)}: a merge needs more than one cell`,
      );
    // Out of the index first: the merge being moved overlaps itself,
    // and a bigger range may reach a second merge behind it.
    this.index.remove(hit);
    const clash = this.find(to);
    if (clash) {
      this.index.add(hit);
      throw new WriteError(
        `cannot merge ${formatRange(to)}: it overlaps the merged range ${clash.ref}`,
      );
    }
    const ref = formatRange(to);
    hit.ref = ref;
    hit.range = to;
    if (hit.xml !== undefined) hit.xml = editTag(hit.xml, [['ref', ref]]);
    this.index.add(hit);
    this.change();
    return true;
  }

  /**
   * Unmerges exactly `range`. Returns whether it was merged. Throws when it
   * is the last `<mergeCell>` and `<mergeCells>` also holds elements xcelljs
   * does not model: the container would have to go (it needs at least one
   * merge), and they with it.
   */
  remove(range: CellRange): boolean {
    const hit = this.index.exact(range);
    if (!hit) return false;
    if (this.mergeCells === 1 && this.unmodelled > 0)
      throw new WriteError(
        `cannot unmerge ${hit.ref}: it is the last merge, and <mergeCells> also holds elements that would be lost`,
      );
    this.items.delete(hit);
    this.mergeCells--;
    this.index.remove(hit);
    this.change();
    return true;
  }

  /**
   * Moves the merges as rows or columns are inserted or deleted: a merge
   * grows, shrinks, moves, or goes when deleted or left a single cell. Moved
   * ones keep their other attributes. Throws, changing nothing, when the
   * last merge would go while `<mergeCells>` holds other elements.
   */
  shift(edit: AxisEdit): void {
    const reason = this.checkShift(edit);
    if (reason) throw new WriteError(`cannot move the merged cells: ${reason}`);
    const next = this.planShift(edit);
    for (const [merge, range] of next) {
      const same =
        range !== undefined && formatRange(range) === formatRange(merge.range!);
      if (same) continue;
      this.items.delete(merge);
      this.index.remove(merge as Merge & Ranged);
      // Only a <mergeCell> has a range.
      this.mergeCells--;
      if (range) {
        const ref = formatRange(range);
        this.insert({
          ref,
          range,
          xml: merge.xml && editTag(merge.xml, [['ref', ref]]),
          isMergeCell: true,
          isComment: false,
        });
      }
      this.change();
    }
  }

  /** Why moving the merges would fail, or `undefined`. Changes nothing. */
  checkShift(edit: AxisEdit): string | undefined {
    const next = this.planShift(edit);
    const left = [...next.values()].filter(Boolean).length;
    const kept = this.mergeCells - next.size;
    return left + kept === 0 && this.unmodelled > 0
      ? 'the last merge would go, and <mergeCells> also holds elements that would be lost'
      : undefined;
  }

  /** Each merge with a range and where it goes (`undefined`: it goes away). */
  private planShift(edit: AxisEdit): Map<Merge, CellRange | undefined> {
    const next = new Map<Merge, CellRange | undefined>();
    for (const merge of this.items) {
      if (!merge.range) continue;
      const range = shiftRange(merge.range, edit);
      const single =
        range !== undefined &&
        range.top === range.bottom &&
        range.left === range.right;
      next.set(merge, single ? undefined : range);
    }
    return next;
  }

  /** A merged range overlapping `range`, if any. */
  overlap(range: CellRange): CellRange | undefined {
    return this.find(range)?.range;
  }

  /** The merged range holding the cell, if any. */
  at(row: number, col: number): CellRange | undefined {
    return this.find({ top: row, left: col, bottom: row, right: col })?.range;
  }

  /** The children of `<mergeCells>`: original markup, then new `<mergeCell>`s in order. */
  body(scope: Scope): string {
    let tag: string | undefined;
    let xml = '';
    for (const merge of this.items)
      xml +=
        merge.xml ??
        `<${(tag ??= scope.element('mergeCell').open)} ref="${escapeAttribute(merge.ref!)}"/>`;
    return xml;
  }

  private insert(merge: Merge): void {
    this.items.add(merge);
    if (merge.isMergeCell) this.mergeCells++;
    else if (!merge.isComment) this.unmodelled++;
    if (merge.range) this.index.add(merge as Merge & Ranged);
  }

  /** A merge overlapping `range`, if any. */
  private find(range: CellRange): Merge | undefined {
    return this.index.overlapping(range);
  }
}
