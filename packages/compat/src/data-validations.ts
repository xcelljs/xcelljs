import type { CellRange } from '@xcelljs/core';

import type { Block } from './blocks';
import type { CompatDataValidation } from './validation';
import type { Worksheet } from './worksheet';

import {
  MAX_VALIDATIONS,
  XcellError,
  columnName,
  parseRange,
} from '@xcelljs/core';

import { blocksOf } from './blocks';
import { Place } from './live';
import {
  fromCoreValidation,
  sameValidation,
  toCoreValidation,
} from './validation';

/**
 * How many cells the rules of one sheet may cover before {@link
 * DataValidations.model} says so instead of laying them out. ExcelJS
 * holds an entry per cell, so a rule over a whole column is a million
 * of them — it answers, slowly, and compat refuses rather than build a
 * map nobody meant to ask for (apps/docs/migration.md).
 */
export const MAX_VALIDATION_CELLS = 250_000;

/** The rules of a sheet by cell address, as ExcelJS's `model` holds them. */
export type ValidationModel = Record<string, CompatDataValidation>;

/**
 * A model a sheet may be given. ExcelJS keeps the `null` of
 * `add(address, null)` in its own bag, so one read from ExcelJS may carry
 * a key with no rule under it; those keys are passed over.
 */
export type ValidationModelInput = Readonly<
  Record<string, CompatDataValidation | null | undefined>
>;

/**
 * The rules of a sheet, as ExcelJS's `ws.dataValidations`. ExcelJS holds
 * a plain object keyed by whatever address string it was given and only
 * makes sense of it when it writes; here every call goes straight to the
 * sheet, so what this says and what the cells say cannot drift apart.
 */
export class DataValidations {
  /** @internal */
  constructor(private readonly sheet: Worksheet) {}

  /**
   * Puts a rule on the cells of `address`, which may be one cell or a
   * range (`'B2:C3'`) — the rule replaces whatever covered them.
   * Returns the rule, as ExcelJS does. `null` takes the rule away,
   * which is what a rule of nothing means to ExcelJS's writer.
   */
  add<T extends CompatDataValidation | null | undefined>(
    address: string,
    rule: T,
  ): T {
    if (rule === null || rule === undefined) {
      this.remove(address);
      return rule;
    }
    const range = this.rangeOf(address);
    // A rule is not part of a row — the file keeps the rules of a sheet
    // after its rows — so a rule may still be put on a row a streaming
    // sheet has written out, which is why there is no `stillHere` here.
    this.sheet.beforeCommit('a data validation');
    // A rule read from the sheet and put straight back changes nothing,
    // as it does not through a cell: a rule counts its relative
    // references from its range's top-left cell.
    const already = this.read(range);
    if (already !== undefined && sameValidation(already, rule)) return rule;
    this.sheet.core.setDataValidation(written(range), toCoreValidation(rule));
    return rule;
  }

  /**
   * The rule over `address`: of that cell, or — where a range is given,
   * as ExcelJS allows — the one rule covering every cell of it.
   */
  find(address: string): CompatDataValidation | undefined {
    return this.read(this.rangeOf(address));
  }

  /** Takes the rule off the cells of `address`. */
  remove(address: string): void {
    const range = this.rangeOf(address);
    this.sheet.beforeCommit('a data validation');
    this.sheet.core.removeDataValidation(written(range));
  }

  /**
   * Every rule of the sheet, cell by cell, as ExcelJS holds them. A
   * sheet whose rules cover more cells than {@link
   * MAX_VALIDATION_CELLS} says so rather than lay them out. Changing it,
   * or a rule in it, changes the sheet.
   */
  get model(): ValidationModel {
    return this.laid.give(() => this.layOut());
  }

  private readonly laid = new Place<ValidationModel>({
    mark: () => JSON.stringify(this.sheet.core.dataValidations),
    write: (changed) => this.put(changed),
    name: () => `the data validations of "${this.sheet.name}"`,
  });

  private layOut(): ValidationModel {
    const model: ValidationModel = {};
    let covered = 0;
    for (const entry of this.sheet.core.dataValidations) {
      const { ranges, ...rule } = entry;
      for (const written of ranges) {
        const range = parseRange(written)!;
        covered +=
          (range.bottom - range.top + 1) * (range.right - range.left + 1);
        if (covered > MAX_VALIDATION_CELLS)
          throw new XcellError(
            `the rules of "${this.sheet.name}" cover more than ${MAX_VALIDATION_CELLS} cells, ` +
              'which is more than `dataValidations.model` lays out one by one; ' +
              'use `ws.core.dataValidations`. See https://xcelljs.github.io/xcelljs/migration',
          );
        for (let row = range.top; row <= range.bottom; row++)
          for (let col = range.left; col <= range.right; col++)
            model[`${columnName(col)}${row}`] = fromCoreValidation(
              rule,
              this.sheet.dateSystem,
            );
      }
    }
    return model;
  }

  /**
   * Makes these the rules of the sheet, as ExcelJS's own setter does:
   * every cell not named here is left without one. A rule the sheet
   * already holds is **left as the file wrote it** where this model
   * keeps its cells — and where it keeps only some of them, the rule
   * **shrinks to those**, as `remove` shrinks it, rather than being
   * written again: its `sqref`, what xcelljs only passes through, and
   * the cell its relative references count from all stay. So the model
   * this just gave, put straight back, changes nothing. Cells it has to
   * write anew are written one by one, as the cell path writes them:
   * grouping cells that share a rule into one `sqref` would move what
   * its relative references count from.
   */
  set model(value: ValidationModelInput | null | undefined) {
    this.put(value);
    this.laid.assigned(value);
  }

  private put(value: ValidationModelInput | null | undefined): void {
    if (value !== null && value !== undefined && typeof value !== 'object')
      throw new XcellError('a sheet’s data validations must be an object');
    this.sheet.beforeCommit('a data validation');
    const wanted = this.wantedOf(value);
    // Nothing is changed until the whole plan is known, so a model the
    // sheet cannot take leaves it as it was.
    const take: string[] = [];
    let kept = 0;
    for (const entry of this.sheet.core.dataValidations) {
      const { ranges, ...rule } = entry;
      const held = ranges.map((text) => parseRange(text)!);
      const want = wanted.get(
        this.keyOf(fromCoreValidation(rule, this.sheet.dateSystem)),
      );
      // The cells of this rule that fall inside this entry: the entry
      // holds them already, so they are not written again.
      const stays = want === undefined ? [] : cellsIn(held, want.cells);
      if (stays.length === 0) {
        // The whole rule goes. Its ranges leave in an order that keeps
        // the cell its formulas count from where it is, while there is
        // one: the last range of all empties the rule, which moves
        // nothing.
        take.push(...(dropOrder(ranges) ?? ranges));
        continue;
      }
      for (const cell of stays) want!.cells.delete(cell);
      // What the entry holds and this model does not: the rule shrinks
      // to the rest, as taking those cells away one by one would shrink
      // it. Every rest holds the cells the whole rule kept, so the cell
      // its formulas count from does not move on the way.
      take.push(...cutAll(held, blocksOf(rowsOf(stays))).map(written));
      kept++;
    }
    const adding = [...wanted.values()];
    const cells = adding.reduce((sum, one) => sum + one.cells.size, 0);
    if (kept + cells > MAX_VALIDATIONS)
      throw new XcellError(
        `a sheet holds ${MAX_VALIDATIONS} data validations, and this model asks for ${kept + cells}`,
      );
    // All of the taking away or none of it: a range the sheet cannot
    // lose leaves every rule as it was.
    if (take.length > 0) this.sheet.core.removeDataValidations(take);
    for (const { rule, cells } of adding)
      for (const cell of cells) {
        const at = cellAt(cell);
        this.sheet.core.setDataValidation(
          `${columnName(at.col)}${at.row}`,
          toCoreValidation(rule),
        );
      }
  }

  /** The cells a model asks for, by rule, with every rule looked at. */
  private wantedOf(
    value: ValidationModelInput | null | undefined,
  ): Map<string, { rule: CompatDataValidation; cells: Set<string> }> {
    const wanted = new Map<
      string,
      { rule: CompatDataValidation; cells: Set<string> }
    >();
    let asked = 0;
    for (const [address, rule] of Object.entries(value ?? {})) {
      // A key with no rule under it is passed over, as ExcelJS's writer
      // passes over one it was handed `null` for.
      if (rule === null || rule === undefined) continue;
      const range = this.rangeOf(address);
      // Counted by the size of each range, before a single cell of it
      // is laid out: one key may name a whole column, and the sheet
      // could not hold a rule for each of its cells anyway.
      asked += area(range);
      if (asked > MAX_VALIDATION_CELLS)
        throw new XcellError(
          `this model covers more than ${MAX_VALIDATION_CELLS} cells, ` +
            'which is more than `dataValidations.model` lays out one by one; ' +
            'use `ws.core.setDataValidation(ranges, rule)`. See https://xcelljs.github.io/xcelljs/migration',
        );
      this.sheet.core.checkDataValidation(toCoreValidation(rule));
      const key = this.keyOf(rule);
      const held = wanted.get(key) ?? { rule, cells: new Set<string>() };
      wanted.set(key, held);
      for (let row = range.top; row <= range.bottom; row++)
        for (let col = range.left; col <= range.right; col++)
          held.cells.add(`${row}:${col}`);
    }
    return wanted;
  }

  /** A rule as the core would be given it, said once, to tell two apart. */
  private keyOf(rule: CompatDataValidation): string {
    return JSON.stringify(toCoreValidation(rule));
  }

  /**
   * The rule covering every cell of a range, or nothing. One rule may
   * hold the range in pieces — a block the file wrote as one `sqref`
   * and a cell taken out of it leave two — so the pieces are read
   * together, not one at a time.
   */
  private read(range: CellRange): CompatDataValidation | undefined {
    // Most cells asked about have no rule yet, or are one cell: neither
    // needs the rules gone through, which a sheet given its rules one by
    // one would do once for each.
    const corner = this.sheet.core.cell(range.top, range.left).dataValidation;
    if (corner === undefined) return undefined;
    if (area(range) === 1)
      return fromCoreValidation(corner, this.sheet.dateSystem);
    for (const entry of this.sheet.core.dataValidations) {
      const { ranges, ...rule } = entry;
      if (covers(ranges, range))
        return fromCoreValidation(rule, this.sheet.dateSystem);
    }
    return undefined;
  }

  /** An address a rule may be put on, read as a range. */
  private rangeOf(address: string): CellRange {
    const range = typeof address === 'string' ? parseRange(address) : undefined;
    if (range === undefined)
      throw new XcellError(
        `a data validation goes on a cell or a range, like B2 or B2:C3: ${String(address)}`,
      );
    return range;
  }
}

/**
 * Whether `held`, taken together, covers every cell of `range`. The
 * rectangles are cut from one another rather than walked cell by cell:
 * one rule may cover a million of them.
 */
function covers(held: readonly string[], range: CellRange): boolean {
  let left: Block[] = [range];
  for (const text of held) {
    left = cutAll(left, [parseRange(text)!]);
    if (left.length === 0) return true;
  }
  return left.length === 0;
}

/** How many cells a rectangle holds. */
function area(range: Block): number {
  return (range.bottom - range.top + 1) * (range.right - range.left + 1);
}

/** The row and column of a `row:col` cell. */
function cellAt(cell: string): { row: number; col: number } {
  const at = cell.indexOf(':');
  return { row: Number(cell.slice(0, at)), col: Number(cell.slice(at + 1)) };
}

/** Which of `cells` lie in the ranges, going over the fewer of the two. */
function cellsIn(
  held: readonly CellRange[],
  cells: ReadonlySet<string>,
): string[] {
  if (held.reduce((sum, piece) => sum + area(piece), 0) > cells.size)
    return [...cells].filter((cell) => {
      const { row, col } = cellAt(cell);
      return held.some((piece) => inside(piece, row, col));
    });
  const found: string[] = [];
  for (const piece of held)
    for (let row = piece.top; row <= piece.bottom; row++)
      for (let col = piece.left; col <= piece.right; col++)
        if (cells.has(`${row}:${col}`)) found.push(`${row}:${col}`);
  return found;
}

/** Those cells as the columns of each row, for {@link blocksOf}. */
function rowsOf(cells: readonly string[]): Map<number, Set<number>> {
  const rows = new Map<number, Set<number>>();
  for (const cell of cells) {
    const { row, col } = cellAt(cell);
    const columns = rows.get(row) ?? new Set<number>();
    rows.set(row, columns);
    columns.add(col);
  }
  return rows;
}

/** What is left of `rects` once every one of `holes` is cut out. */
function cutAll(rects: readonly Block[], holes: readonly Block[]): Block[] {
  let left = [...rects];
  for (const hole of holes) left = left.flatMap((rect) => cut(rect, hole));
  return left;
}

/** What is left of one rectangle once a hole is cut out of it: up to four. */
function cut(rect: Block, hole: Block): Block[] {
  const top = Math.max(rect.top, hole.top);
  const bottom = Math.min(rect.bottom, hole.bottom);
  const left = Math.max(rect.left, hole.left);
  const right = Math.min(rect.right, hole.right);
  if (top > bottom || left > right) return [rect];
  const rest: Block[] = [];
  if (rect.top < top) rest.push({ ...rect, bottom: top - 1 });
  if (rect.bottom > bottom) rest.push({ ...rect, top: bottom + 1 });
  if (rect.left < left)
    rest.push({ top, bottom, left: rect.left, right: left - 1 });
  if (rect.right > right)
    rest.push({ top, bottom, left: right + 1, right: rect.right });
  return rest;
}

function inside(piece: CellRange, row: number, col: number): boolean {
  return (
    piece.top <= row &&
    piece.bottom >= row &&
    piece.left <= col &&
    piece.right >= col
  );
}

/**
 * The order to take an entry's ranges away in so that the cell its
 * formulas count from never moves, or nothing when no order does that.
 * A rule shrinks to what is left of it, and the core refuses a shrink
 * that moves that cell (its smallest row and column together), so the
 * ranges holding those edges go last — and the last range of all empties
 * the rule, which moves nothing.
 */
function dropOrder(ranges: readonly string[]): string[] | undefined {
  const left = ranges.map((text) => ({ text, range: parseRange(text)! }));
  const order: string[] = [];
  while (left.length > 1) {
    const anchor = anchorOf(left.map((one) => one.range));
    const at = left.findIndex((_, index) => {
      const rest = left.filter((_, other) => other !== index);
      const moved = anchorOf(rest.map((one) => one.range));
      return moved.row === anchor.row && moved.col === anchor.col;
    });
    if (at === -1) return undefined;
    order.push(left[at]!.text);
    left.splice(at, 1);
  }
  order.push(left[0]!.text);
  return order;
}

/** The cell a rule's formulas count from: its smallest row and column. */
function anchorOf(ranges: readonly CellRange[]): { row: number; col: number } {
  return {
    row: Math.min(...ranges.map((range) => range.top)),
    col: Math.min(...ranges.map((range) => range.left)),
  };
}

/** A range as the core takes one. */
function written(range: {
  top: number;
  left: number;
  bottom: number;
  right: number;
}): string {
  const tl = `${columnName(range.left)}${range.top}`;
  const br = `${columnName(range.right)}${range.bottom}`;
  return tl === br ? tl : `${tl}:${br}`;
}
