import type { XmlAttribute } from '../xml';

import { bind } from '../codec/bindings';
import { NS_MAIN, NS_MAIN_STRICT } from '../codec/namespace';
import { columnName, parseAddress } from '../model/address';
import { SaxParser } from '../xml';

/**
 * Follows the rows and cells of a sheet as they are written, for the ones
 * Excel leaves out because one with a higher number stands before them.
 *
 * All from 16.118 (macOS, 2026-12-28): what counts is the highest number so
 * far, not the one just before (of rows 5, 2, 3 both 2 and 3 went). One with no
 * number is the next after the one before it, left out or not. A row with the
 * number of the one before goes on with it, and its cells start again from the
 * left. A cell with no address that can be read is not one that was measured.
 */
export class Order {
  private row = 0;
  private highestRow = 0;
  private col = 0;
  private highestCol = 0;
  private readonly cols = new Set<number>();
  /** Whether putting them in order changes nothing else. */
  private plain = true;
  /** The first one left out, and how many there are. */
  private first: { where: string; message: string } | undefined;
  private count = 0;

  rowOpens(r: string | undefined): void {
    this.col = 0;
    this.highestCol = 0;
    this.cols.clear();
    this.row = this.numbered(
      r,
      r === undefined ? undefined : Number(r),
      this.row,
    );
    if (this.row < this.highestRow)
      this.found(
        r === undefined ? 'row' : `row[@r="${r}"]`,
        `row ${this.row} comes after row ${this.highestRow}`,
      );
    this.highestRow = Math.max(this.highestRow, this.row);
  }

  /** The row a cell is on is the one its `<row>` says, not its own address. */
  cellOpens(r: string | undefined): void {
    this.col = this.numbered(
      r,
      r === undefined ? undefined : parseAddress(r)?.col,
      this.col,
    );
    const twice = this.cols.has(this.col);
    this.cols.add(this.col);
    // Two values for one cell, and choosing between them is a guess.
    if (twice) this.plain = false;
    if (this.col <= this.highestCol) {
      const cell = `${columnName(this.col)}${this.row}`;
      this.found(
        r === undefined ? 'row/c' : `row/c[@r="${r}"]`,
        twice
          ? `${cell} is written twice`
          : `${cell} comes after ${columnName(this.highestCol)}${this.row}`,
      );
    }
    this.highestCol = Math.max(this.highestCol, this.col);
  }

  /** A formula shared by cells: what it is to one before its first was not measured. */
  sharedOpens(): void {
    this.plain = false;
  }

  /** What is out of order in the sheet, said once however much is. */
  get said(): { where: string; message: string; plain: boolean } | undefined {
    if (this.first === undefined) return undefined;
    const more = this.count - 1;
    return {
      where: this.first.where,
      message:
        this.first.message + (more > 0 ? ` (and ${more} more like it)` : ''),
      plain: this.plain,
    };
  }

  private numbered(
    said: string | undefined,
    read: number | undefined,
    before: number,
  ): number {
    if (said !== undefined && read !== undefined && read > 0) return read;
    // Moved elsewhere, one that does not say its number would get another.
    this.plain = false;
    return before + 1;
  }

  private found(where: string, message: string): void {
    this.first ??= { where, message };
    this.count += 1;
  }
}

/**
 * A row or a cell the way nearly every writer spells one, or one spelled any
 * other way. A comment or an instruction could hold what looks like a row.
 */
const PLACED =
  /<(?:[^\s<>/:!?]+:)?(?:c(?: r="([A-Z]{1,3})\d+"|(?=[\s/>]))|row(?: r="(\d+)"|(?=[\s/>])))|<!|<\?(?!xml )/gu;
/** More than a tag needs to show what {@link PLACED} looks for. */
const HELD = 64;

/**
 * Whether a sheet's rows and cells may be out of order, from its text alone:
 * parsing every sheet before a save to know would make the save half as slow
 * again. This takes 0.07 s for a million cells, against 1.2 s for writing them
 * (Node 24, 2026-12-28). Anything it cannot tell is a maybe.
 */
export class OrderGlance {
  private tail = '';
  private row = 0;
  private col = '';

  sees(text: string): boolean {
    let held = this.tail + text;
    this.tail = '';
    const last = held.lastIndexOf('<');
    if (last !== -1) {
      const cut = held.slice(last);
      if (cut.length < HELD) {
        this.tail = cut;
        held = held.slice(0, last);
      } else if (!/[\s>]/u.test(cut.slice(0, HELD))) return true;
    }
    for (const [, col, row] of held.matchAll(PLACED)) {
      if (col !== undefined) {
        if (
          col.length < this.col.length ||
          (col.length === this.col.length && col <= this.col)
        )
          return true;
        this.col = col;
      } else if (row !== undefined) {
        if (Number(row) < this.row) return true;
        this.row = Number(row);
        this.col = '';
      } else return true;
    }
    return false;
  }
}

/** A row or a cell in a part's text. */
interface Placed {
  readonly start: number;
  end: number;
  readonly at: number;
}

/**
 * A worksheet's text with its rows, and the cells of each, in order. They change
 * places among themselves, so what stands between two of them stays there, and
 * each keeps its own markup. Only for a sheet whose every row and cell says
 * where it is.
 */
export function inOrder(text: string): string {
  let depth = 0;
  let bindings: ReadonlyMap<string, string> = new Map();
  /** What each open element had in scope outside it. */
  const outer: ReadonlyMap<string, string>[] = [];
  /** How deep in `worksheet`, `sheetData`, `row` this is, and nothing else. */
  let inside = 0;
  const rows: (Placed & { cells: Placed[] })[] = [];
  const PATH = ['worksheet', 'sheetData', 'row', 'c'];
  const parser = new SaxParser({
    openTag(name, attributes, _selfClosing, span) {
      outer.push(bindings);
      bindings = bind(bindings, attributes);
      if (depth === inside && isPlaced(name, PATH[inside], bindings)) {
        inside += 1;
        const r = valueOf(attributes, 'r');
        const placed = { start: span.start, end: span.end };
        if (inside === 3) rows.push({ ...placed, at: Number(r), cells: [] });
        else if (inside === 4)
          rows.at(-1)!.cells.push({ ...placed, at: parseAddress(r!)!.col });
      }
      depth += 1;
    },
    closeTag(_name, span) {
      if (depth === inside) {
        if (inside === 3) rows.at(-1)!.end = span.end;
        else if (inside === 4) rows.at(-1)!.cells.at(-1)!.end = span.end;
        inside -= 1;
      }
      depth -= 1;
      bindings = outer.pop()!;
    },
  });
  parser.write(text);
  parser.end();
  return swapped(text, 0, text.length, rows, (row) =>
    swapped(text, row.start, row.end, row.cells, (cell) =>
      text.slice(cell.start, cell.end),
    ),
  );
}

function valueOf(
  attributes: readonly XmlAttribute[],
  name: string,
): string | undefined {
  return attributes.find((one) => one.name === name)?.value;
}

function isPlaced(
  name: string,
  local: string | undefined,
  bindings: ReadonlyMap<string, string>,
): boolean {
  const colon = name.indexOf(':');
  const uri = bindings.get(colon === -1 ? '' : name.slice(0, colon));
  return (
    name.slice(colon + 1) === local &&
    (uri === NS_MAIN || uri === NS_MAIN_STRICT)
  );
}

/** The text from `start` to `end`, with each place taken by the next in order. */
function swapped<T extends Placed>(
  text: string,
  start: number,
  end: number,
  placed: readonly T[],
  write: (one: T) => string,
): string {
  const sorted = [...placed].sort((a, b) => a.at - b.at);
  const pieces: string[] = [];
  let at = start;
  for (const [i, place] of placed.entries()) {
    pieces.push(text.slice(at, place.start), write(sorted[i]!));
    at = place.end;
  }
  pieces.push(text.slice(at, end));
  return pieces.join('');
}
