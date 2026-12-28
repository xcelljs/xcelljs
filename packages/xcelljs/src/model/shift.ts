import { XcellError } from '../util/errors';
import {
  type CellRange,
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  columnName,
  formatRange,
} from './address';
import { type Token, tokenize } from './formula';

/**
 * Rows or columns inserted (`count > 0`) or deleted (`count < 0`) at `at`
 * (1-based), and where references go when that happens, following Excel's
 * own Insert and Delete (checked against Excel).
 */
export interface AxisEdit {
  readonly axis: 'row' | 'col';
  readonly at: number;
  readonly count: number;
}

/** What an edit moves, for messages: `'rows'` or `'columns'`. */
export const axisNoun = (edit: AxisEdit): string =>
  edit.axis === 'row' ? 'rows' : 'columns';

const limit = (edit: AxisEdit) =>
  edit.axis === 'row' ? MAX_ROWS : MAX_COLUMNS;

/**
 * Where a single position goes, or `undefined` when it is deleted or pushed
 * past the sheet's last row or column.
 */
export function shiftIndex(i: number, edit: AxisEdit): number | undefined {
  const { at, count } = edit;
  if (i < at) return i;
  if (count > 0) return i + count > limit(edit) ? undefined : i + count;
  const n = -count;
  return i < at + n ? undefined : i - n;
}

/**
 * Where a span `a..b` (a ≤ b) goes, or `undefined` when it is deleted or
 * pushed off the sheet. An insert inside it grows it; a delete of part of it
 * shrinks it. Its end stays at the sheet's last row or column when it was
 * there, and an insert pushing only its end past the sheet clips it.
 */
export function shiftSpan(
  a: number,
  b: number,
  edit: AxisEdit,
): [number, number] | undefined {
  const { at, count } = edit;
  const max = limit(edit);
  if (b < at) return [a, b];
  if (count > 0) {
    const top = a >= at ? a + count : a;
    if (top > max) return undefined;
    return [top, Math.min(b + count, max)];
  }
  const n = -count;
  const last = at + n - 1;
  const end = (value: number) => (b === max ? max : value);
  if (a > last) return [a - n, end(b - n)];
  if (a >= at && b <= last) return undefined;
  return [a < at ? a : at, end(b > last ? b - n : at - 1)];
}

/** Where a range goes, as a range reference in a formula would; `undefined` when deleted. */
export function shiftRange(
  range: CellRange,
  edit: AxisEdit,
): CellRange | undefined {
  if (edit.axis === 'row') {
    const span = shiftSpan(range.top, range.bottom, edit);
    return span && { ...range, top: span[0], bottom: span[1] };
  }
  const span = shiftSpan(range.left, range.right, edit);
  return span && { ...range, left: span[0], right: span[1] };
}

/** A cell or row/column part of a reference, as written. */
interface Part {
  readonly colAbsolute: boolean;
  readonly col: number | undefined;
  readonly colText: string;
  readonly rowAbsolute: boolean;
  readonly row: number | undefined;
}

const PART = /^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$/;

function parsePart(text: string): Part | undefined {
  const m = PART.exec(text);
  if (!m || (m[2] === undefined && m[4] === undefined)) return undefined;
  if (m[2] === undefined && m[3]) return undefined; // `$` before nothing
  // Letters past XFD make a name, not a column.
  const col = m[2] === undefined ? undefined : columnIndex(m[2]);
  if (m[2] !== undefined && col === undefined) return undefined;
  const row = m[4] === undefined ? undefined : Number(m[4]);
  if (row !== undefined && (row < 1 || row > MAX_ROWS)) return undefined;
  // `$` belongs to the column when there is one, else to the row.
  const colAbsolute = m[2] !== undefined && m[1] === '$';
  const rowAbsolute = m[2] === undefined ? m[1] === '$' : m[3] === '$';
  return { colAbsolute, col, colText: m[2] ?? '', rowAbsolute, row };
}

function partText(
  part: Part,
  col: number | undefined,
  row: number | undefined,
): string {
  let text = '';
  if (col !== undefined)
    text += `${part.colAbsolute ? '$' : ''}${col === part.col ? part.colText : columnName(col)}`;
  if (row !== undefined) text += `${part.rowAbsolute ? '$' : ''}${row}`;
  return text;
}

/** A reference word split up: its sheet prefix and the reference after it. */
interface Reference {
  /** The prefix up to and including `!` (`''` for none). */
  readonly prefix: string;
  /** The sheet named in it, unquoted; `undefined` without one. */
  readonly sheet: string | undefined;
  /** Whether the prefix spans sheets (`Sheet1:Sheet3!`). */
  readonly threeD: boolean;
  /** The parts (one or two) and the text left after them (`:INDEX` of `A1:INDEX(`). */
  readonly parts: readonly Part[];
  readonly rest: string;
}

/** Splits a word into sheet prefix and reference; `undefined` for a name, number or function. */
function parseReference(word: string, isCall: boolean): Reference | undefined {
  let prefix = '';
  let sheet: string | undefined;
  let body = word;
  if (word.startsWith("'")) {
    let i = 1;
    for (; i < word.length; i++) {
      if (word[i] !== "'") continue;
      if (word[i + 1] === "'") i++;
      else break;
    }
    if (word[i + 1] !== '!') return undefined;
    prefix = word.slice(0, i + 2);
    sheet = word.slice(1, i).replace(/''/g, "'");
    body = word.slice(i + 2);
  } else {
    const bang = word.lastIndexOf('!');
    if (bang !== -1) {
      prefix = word.slice(0, bang + 1);
      sheet = word.slice(0, bang);
      body = word.slice(bang + 1);
    }
  }
  const threeD = sheet !== undefined && sheet.includes(':');
  const pieces = body.split(':');
  const first = parsePart(pieces[0]!);
  if (!first) return undefined;
  if (pieces.length === 1) {
    // A function name that looks like a cell (LOG10).
    if (isCall || first.col === undefined || first.row === undefined)
      return undefined;
    return { prefix, sheet, threeD, parts: [first], rest: '' };
  }
  const second = parsePart(pieces[1]!);
  const shapeMatches =
    second !== undefined &&
    (first.col === undefined) === (second.col === undefined) &&
    (first.row === undefined) === (second.row === undefined);
  if (shapeMatches && pieces.length === 2 && !isCall)
    return { prefix, sheet, threeD, parts: [first, second], rest: '' };
  // `A1:INDEX(…)`: a cell, then a function call.
  if (
    first.col !== undefined &&
    first.row !== undefined &&
    isCall &&
    pieces.length === 2
  )
    return { prefix, sheet, threeD, parts: [first], rest: `:${pieces[1]}` };
  return undefined;
}

/** Where references in a formula point: the sheet edited and whether the formula is on it. */
export interface ShiftScope {
  /** The edited sheet's name. */
  readonly sheet: string;
  /** Whether the formula is on that sheet (its unqualified references point there). */
  readonly own: boolean;
  /** The workbook's sheets in order, to tell whether `Sheet1:Sheet3!` spans the edited one. */
  readonly order: readonly string[];
}

/**
 * The formula with its references to the edited sheet moved: shifted, grown,
 * shrunk, or `#REF!` when what they point at is deleted. References to
 * other sheets and to other workbooks (`[1]Sheet!A1`) stay. A reference
 * spanning sheets (`Sheet1:Sheet3!A1`) that includes the edited one is
 * refused.
 */
export function shiftFormula(
  formula: string,
  edit: AxisEdit,
  scope: ShiftScope,
): string {
  // Fast path: nothing here can point at the edited sheet.
  if (!mayPointAt(formula, scope)) return formula;
  const tokens = tokenize(formula);
  let changed = false;
  const out = tokens.map((token, i) => {
    if (token.kind !== 'word') return token.text;
    const moved = shiftWord(token, tokens[i + 1], edit, scope, formula);
    if (moved !== token.text) changed = true;
    return moved;
  });
  return changed ? out.join('') : formula;
}

/** Whether a formula may point at the edited sheet (`false` only when it cannot). */
function mayPointAt(formula: string, scope: ShiftScope): boolean {
  if (scope.own) return true;
  const text = formula.toLowerCase();
  const name = scope.sheet.toLowerCase();
  // Quoted, an apostrophe in the name is written twice. A reference
  // spanning sheets (`S1:S3!A1`) may cover it without naming it.
  return (
    text.includes(name) ||
    text.includes(name.replace(/'/g, "''")) ||
    /:[^:!]*!/.test(text)
  );
}

function shiftWord(
  token: Token,
  next: Token | undefined,
  edit: AxisEdit,
  scope: ShiftScope,
  formula: string,
): string {
  const isCall = next?.kind === 'open' && next.text === '(';
  const ref = parseReference(token.text, isCall);
  if (!ref) return token.text;
  if (
    ref.sheet === undefined ? !scope.own : !sameSheet(ref.sheet, scope.sheet)
  ) {
    if (ref.threeD && spans(ref.sheet!, scope))
      throw new XcellError(
        `cannot move a reference across sheets (${token.text}) in: ${formula}`,
      );
    return token.text;
  }
  const moved = moveParts(ref.parts, edit);
  return ref.prefix + (moved ?? '#REF!') + ref.rest;
}

function sameSheet(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

/** Whether a 3D prefix (`Sheet1:Sheet3`) spans the edited sheet. */
function spans(sheets: string, scope: ShiftScope): boolean {
  const [from, to] = sheets.split(':') as [string, string];
  const position = (name: string) =>
    scope.order.findIndex((s) => sameSheet(s, name));
  const i = position(from);
  const j = position(to);
  const k = position(scope.sheet);
  // Ends that are not sheets of the workbook: assume the worst.
  if (i === -1 || j === -1) return true;
  return k >= Math.min(i, j) && k <= Math.max(i, j);
}

/** The parts moved, written back; `undefined` when deleted. */
function moveParts(parts: readonly Part[], edit: AxisEdit): string | undefined {
  const pick = (p: Part) => (edit.axis === 'row' ? p.row : p.col);
  if (parts.length === 1) {
    const [p] = parts as [Part];
    const value = pick(p)!;
    const moved = shiftIndex(value, edit);
    if (moved === undefined) return undefined;
    return edit.axis === 'row'
      ? partText(p, p.col, moved)
      : partText(p, moved, p.row);
  }
  const [p, q] = parts as [Part, Part];
  const a = pick(p);
  const b = pick(q);
  // A column range ignores row edits, a row range column edits.
  if (a === undefined || b === undefined)
    return `${partText(p, p.col, p.row)}:${partText(q, q.col, q.row)}`;
  const span = shiftSpan(Math.min(a, b), Math.max(a, b), edit);
  if (span === undefined) return undefined;
  // Written in order, as Excel does.
  const [low, high] = a <= b ? [p, q] : [q, p];
  const other = (x: Part) => (edit.axis === 'row' ? x.col : x.row);
  const o1 = other(p);
  const o2 = other(q);
  const lowOther = o1 !== undefined && o2 !== undefined ? Math.min(o1, o2) : o1;
  const highOther =
    o1 !== undefined && o2 !== undefined ? Math.max(o1, o2) : o2;
  const write = (x: Part, value: number, rest: number | undefined) =>
    edit.axis === 'row' ? partText(x, rest, value) : partText(x, value, rest);
  return `${write(low, span[0], lowOther)}:${write(high, span[1], highOther)}`;
}

/**
 * The formula as it reads `dRow` rows and `dCol` columns away: relative
 * references move, absolute ones (`$A$1`) stay, and one moved off the sheet
 * becomes `#REF!`. This is how a shared formula's other cells read its
 * text (ECMA-376 18.3.1.40).
 */
export function translateFormula(
  formula: string,
  dRow: number,
  dCol: number,
  wrap = false,
): string {
  if (dRow === 0 && dCol === 0) return formula;
  const tokens = tokenize(formula);
  let changed = false;
  const out = tokens.map((token, i) => {
    // Another workbook's reference (`[1]Sheet!B1`) moves like any other.
    const book =
      // A bracketed token always starts with a bracketed part.
      token.kind === 'bracket' ? /^\[[^\]]*\]/.exec(token.text)![0] : '';
    if (token.kind !== 'word' && !book) return token.text;
    const next = tokens[i + 1];
    const ref = parseReference(
      token.text.slice(book.length),
      next?.kind === 'open' && next.text === '(',
    );
    if (!ref) return token.text;
    const moved = ref.parts.map((part) => {
      let col =
        part.col === undefined || part.colAbsolute ? part.col : part.col + dCol;
      let row =
        part.row === undefined || part.rowAbsolute ? part.row : part.row + dRow;
      if (wrap) {
        if (col !== undefined) col = wrapped(col, MAX_COLUMNS);
        if (row !== undefined) row = wrapped(row, MAX_ROWS);
      }
      if (
        (col !== undefined && (col < 1 || col > MAX_COLUMNS)) ||
        (row !== undefined && (row < 1 || row > MAX_ROWS))
      )
        return undefined;
      return partText(part, col, row);
    });
    changed = true;
    return (
      book +
      ref.prefix +
      (moved.includes(undefined) ? '#REF!' : moved.join(':')) +
      ref.rest
    );
  });
  return changed ? out.join('') : formula;
}

/**
 * The positions of a formula's relative references along `axis` (rows or
 * columns as written), wherever they point.
 */
function relativePositions(
  formula: string,
  axis: AxisEdit['axis'],
): { position: number; ranged: boolean }[] {
  const positions: { position: number; ranged: boolean }[] = [];
  const tokens = tokenize(formula);
  tokens.forEach((token, i) => {
    if (token.kind !== 'word') return;
    const next = tokens[i + 1];
    const ref = parseReference(
      token.text,
      next?.kind === 'open' && next.text === '(',
    );
    for (const part of ref?.parts ?? []) {
      const [value, absolute] =
        axis === 'row'
          ? [part.row, part.rowAbsolute]
          : [part.col, part.colAbsolute];
      if (value !== undefined && !absolute)
        positions.push({ position: value, ranged: ref!.parts.length === 2 });
    }
  });
  return positions;
}

/**
 * The ranges a data validation or conditional format applies to and its
 * formulas, whose relative references count from the top-left corner of
 * all the ranges together (their smallest row and column).
 */
export interface RuleArea {
  readonly ranges: readonly CellRange[];
  readonly formulas: readonly string[];
}

/**
 * Moves a rule as Excel does on a row or column edit. Each cell keeps
 * reading what it read: its own formula (the rule's, as read from that
 * cell) is moved like a cell formula. Where cells end up reading
 * different things (a reference into deleted rows from some cells only),
 * the rule splits into one per kind, as Excel's own edit does. Relative
 * references wrap around the sheet's edges, as they do in rule formulas.
 * Returns the new rules (none when every cell is deleted), or `undefined`
 * when nothing changes.
 */
export function shiftRule(
  area: RuleArea,
  edit: AxisEdit,
  scope: ShiftScope,
): RuleArea[] | undefined {
  const { ranges, formulas } = area;
  if (ranges.length === 0) return undefined;
  // A rule on another sheet that cannot read the edited one stays.
  if (!scope.own && !formulas.some((formula) => mayPointAt(formula, scope)))
    return undefined;
  const row = edit.axis === 'row';
  const max = limit(edit);
  const along = (r: CellRange): [number, number] =>
    row ? [r.top, r.bottom] : [r.left, r.right];
  const anchor = topLeft(ranges);
  const origin = row ? anchor.row : anchor.col;
  const { at, count } = edit;
  const n = -count;
  // Where a cell's references or the cell itself land on another side of
  // the edit: bands of cells between these read alike after it.
  const breaks = new Set<number>([at]);
  if (count < 0) breaks.add(at + n);
  else breaks.add(max - count + 1);
  // Cells that stay: an own edit deletes some, or pushes them off the end.
  const kept = (a: number, b: number): [number, number][] => {
    if (!scope.own) return [[a, b]];
    const [gapLo, gapHi] =
      count < 0 ? [at, at + n] : [max - count + 1, max + 1];
    return [
      [a, Math.min(b, gapLo)],
      [Math.max(a, gapHi), b],
    ];
  };
  // Positions made single cells so far: one shared by several references
  // or ranges counts once.
  const singles = new Set<number>();
  /** Makes each cell (of the rule, kept) from `from` to before `to` a band of its own. */
  const single = (from: number, to: number, formula: string) => {
    for (const range of ranges) {
      const [lo, hi] = along(range);
      for (const [a, b] of kept(Math.max(from, lo), Math.min(to, hi + 1)))
        for (let p = a; p < b; p++) {
          if (singles.has(p)) continue;
          if (singles.size === MAX_SINGLES)
            throw new XcellError(
              `a rule over ${ranges.map(formatRange).join(' ')} would split into more than ${MAX_SINGLES} pieces: ${formula}`,
            );
          singles.add(p);
          breaks.add(p).add(p + 1);
        }
    }
  };
  for (const formula of formulas)
    for (const { position, ranged } of relativePositions(formula, edit.axis)) {
      const d = position - origin;
      const points =
        count < 0 ? [at - d, at + n - d] : [at - d, max - count + 1 - d];
      points.push(max - d, max - d + 1);
      for (const p of points)
        breaks
          .add(p)
          .add(p + max)
          .add(p - max);
      if (!ranged) continue;
      // A range end that stops short of where it would go reads differently
      // from every cell: in deleted rows it stops at the row before them,
      // pushed past the end it stops at the last row.
      const [from, to] =
        count < 0 ? [at - d, at + n - d] : [max - count + 1 - d, max + 1 - d];
      for (const wrap of [0, max, -max])
        single(from + wrap, to + wrap, formula);
    }
  const sorted = [...breaks].sort((a, b) => a - b);
  const move = (formula: string, dAlong: number, dCross: number) =>
    row
      ? wrapFormula(formula, dAlong, dCross)
      : wrapFormula(formula, dCross, dAlong);

  interface Band {
    /** The range it came from, for joining bands back into rectangles. */
    readonly source: number;
    readonly lo: number;
    hi: number;
    readonly crossLo: number;
    readonly crossHi: number;
    /** The formulas as read from the band's first cell, moved. */
    readonly formulas: readonly string[];
  }
  const bands: Band[] = [];
  ranges.forEach((range, source) => {
    const [lo, hi] = along(range);
    const [crossLo, crossHi] = row
      ? [range.left, range.right]
      : [range.top, range.bottom];
    const starts = [lo, ...sorted.filter((p) => p > lo && p <= hi)];
    starts.forEach((s, i) => {
      const e = i + 1 < starts.length ? starts[i + 1]! - 1 : hi;
      // A rule on another sheet stays where it is; only what it reads moves.
      const place = (i: number) => (scope.own ? shiftIndex(i, edit) : i);
      const newLo = place(s);
      if (newLo === undefined) return;
      const read = formulas.map((formula) =>
        shiftFormula(
          move(formula, s - origin, crossLo - (row ? anchor.col : anchor.row)),
          edit,
          scope,
        ),
      );
      const band: Band = {
        source,
        lo: newLo,
        hi: place(e)!,
        crossLo,
        crossHi,
        formulas: read,
      };
      // Rows inserted inside the range join it, read as the band above.
      if (scope.own && count > 0 && e === at - 1 && hi >= at) band.hi += count;
      bands.push(band);
    });
  });
  // Bands read alike when their formulas, read from one place, are the
  // same: moving them there (wrapping) loses nothing.
  const groups = new Map<string, Band[]>();
  for (const band of bands) {
    const key = band.formulas
      .map((formula) => move(formula, 1 - band.lo, 1 - band.crossLo))
      .join('\u0000');
    const group = groups.get(key);
    if (group) group.push(band);
    else groups.set(key, [band]);
  }
  const out = [...groups.values()].map((group): RuleArea => {
    const joined: Band[] = [];
    for (const band of group) {
      const last = joined[joined.length - 1];
      if (last && last.source === band.source && last.hi + 1 === band.lo)
        last.hi = band.hi;
      else joined.push({ ...band });
    }
    const rects = joined.map((b): CellRange =>
      row
        ? { top: b.lo, bottom: b.hi, left: b.crossLo, right: b.crossHi }
        : { left: b.lo, right: b.hi, top: b.crossLo, bottom: b.crossHi },
    );
    const first = group[0]!;
    const corner = topLeft(rects);
    const [cornerAlong, cornerCross] = row
      ? [corner.row, corner.col]
      : [corner.col, corner.row];
    return {
      ranges: rects,
      formulas: first.formulas.map((formula) =>
        move(formula, cornerAlong - first.lo, cornerCross - first.crossLo),
      ),
    };
  });
  const same =
    out.length === 1 &&
    out[0]!.ranges.length === ranges.length &&
    out[0]!.ranges.every((r, i) => sameRange(r, ranges[i]!)) &&
    out[0]!.formulas.every((f, i) => f === formulas[i]);
  return same ? undefined : out;
}

/** `value` brought into 1..max, wrapping around. */
function wrapped(value: number, max: number): number {
  return ((((value - 1) % max) + max) % max) + 1;
}

/**
 * Runs a check that moves references, returning why it cannot be done
 * (a reference spanning sheets) instead of throwing it.
 */
export function refusalOf(check: () => unknown): string | undefined {
  try {
    check();
    return undefined;
  } catch (error) {
    if (error instanceof XcellError) return error.message;
    throw error;
  }
}

/** How many single cells a rule may split into on one edit. */
const MAX_SINGLES = 10_000;

function sameRange(a: CellRange, b: CellRange): boolean {
  return (
    a.top === b.top &&
    a.left === b.left &&
    a.bottom === b.bottom &&
    a.right === b.right
  );
}

/**
 * {@link translateFormula} for rule formulas, whose relative references
 * wrap around the sheet's edges instead of falling off.
 */
export function wrapFormula(
  formula: string,
  dRow: number,
  dCol: number,
): string {
  return translateFormula(formula, dRow, dCol, true);
}

/**
 * The top row and left column of some ranges (not spread into `Math.min`,
 * which takes only so many arguments).
 */
export function topLeft(ranges: readonly CellRange[]): {
  row: number;
  col: number;
} {
  let row = Infinity;
  let col = Infinity;
  for (const r of ranges) {
    row = Math.min(row, r.top);
    col = Math.min(col, r.left);
  }
  return { row, col };
}

/**
 * Cells moved inside a band of columns, as Excel's Resize moves a table's
 * totals row: a row of `left`..`right` that `rows` names goes where it
 * says, and every other cell stays. References follow the cells they read
 * (measured 2026-11-23).
 */
export interface BlockMove {
  readonly left: number;
  readonly right: number;
  /** Where each moved row goes, by the row it moves from. */
  readonly rows: ReadonlyMap<number, number>;
}

/**
 * The formula with its references to cells the move takes elsewhere
 * pointing at their new places, as Excel's own Resize leaves them
 * (measured 2026-11-23): `S!B6` became `S!B8` and `SUM(S!B2:B6)` became
 * `SUM(S!B2:B8)`. A range reaching outside the band of columns is left
 * alone (Excel left `SUM(S!A6:E6)`), and one whose ends would cross is
 * refused: Excel wrote a range there that reads neither what it read nor
 * what it moved to (`SUM(S!B6:B8)` became `SUM(S!B8:B8)`).
 */
export function moveBlockFormula(
  formula: string,
  move: BlockMove,
  scope: ShiftScope,
): string {
  if (!mayPointAt(formula, scope)) return formula;
  const tokens = tokenize(formula);
  let changed = false;
  const out = tokens.map((token, i) => {
    if (token.kind !== 'word') return token.text;
    const moved = moveBlockWord(token, tokens[i + 1], move, scope, formula);
    if (moved !== token.text) changed = true;
    return moved;
  });
  return changed ? out.join('') : formula;
}

function moveBlockWord(
  token: Token,
  next: Token | undefined,
  move: BlockMove,
  scope: ShiftScope,
  formula: string,
): string {
  const isCall = next?.kind === 'open' && next.text === '(';
  const ref = parseReference(token.text, isCall);
  if (!ref) return token.text;
  if (
    ref.sheet === undefined ? !scope.own : !sameSheet(ref.sheet, scope.sheet)
  ) {
    if (ref.threeD && spans(ref.sheet!, scope))
      throw new XcellError(
        `cannot move a reference across sheets (${token.text}) in: ${formula}`,
      );
    return token.text;
  }
  const moved = movedParts(ref.parts, move, token.text, formula);
  return moved === undefined ? token.text : ref.prefix + moved + ref.rest;
}

/** The parts with the moved cells' rows written anew, or `undefined` for no change. */
function movedParts(
  parts: readonly Part[],
  move: BlockMove,
  text: string,
  formula: string,
): string | undefined {
  const inBand = (p: Part) =>
    p.col !== undefined && p.col >= move.left && p.col <= move.right;
  if (parts.length === 1) {
    const [p] = parts as [Part];
    if (!inBand(p)) return undefined;
    const row = move.rows.get(p.row!);
    return row === undefined ? undefined : partText(p, p.col, row);
  }
  const [p, q] = parts as [Part, Part];
  // A column range (`B:B`) has no rows to move, a row range (`2:2`) no
  // columns to hold it inside the band. Excel left both alone.
  if (p.row === undefined || p.col === undefined) return undefined;
  if (!inBand(p) || !inBand(q)) return undefined;
  const a = move.rows.get(p.row) ?? p.row;
  const b = move.rows.get(q.row!) ?? q.row!;
  if (a === p.row && b === q.row) return undefined;
  // The move is a rotation, so no two rows land on one: only their order
  // can turn around.
  if ((a - b) * (p.row - q.row!) < 0)
    throw new XcellError(
      `cannot move a reference that would turn inside out (${text}) in: ${formula}`,
    );
  return `${partText(p, p.col, a)}:${partText(q, q.col, b)}`;
}

/**
 * Whether a rule's formula reads a cell of `block` (the cells a move
 * takes elsewhere), from any of the cells the rule covers. A rule formula is written as the top-left
 * cell of its ranges reads it, and a cell `down` rows under and `right`
 * columns along reads every relative reference that much further on, so
 * each reference covers a band that wide. Over-reaching is the safe side:
 * the answer refuses a move, it does not make one.
 */
export function blockMeetsRule(
  formula: string,
  block: CellRange,
  scope: ShiftScope,
  down: number,
  right: number,
): boolean {
  if (!mayPointAt(formula, scope)) return false;
  const tokens = tokenize(formula);
  return tokens.some((token, i) => {
    if (token.kind !== 'word') return false;
    const next = tokens[i + 1];
    const ref = parseReference(
      token.text,
      next?.kind === 'open' && next.text === '(',
    );
    if (!ref) return false;
    if (
      ref.sheet === undefined ? !scope.own : !sameSheet(ref.sheet, scope.sheet)
    )
      // One spanning sheets may cover this one, and nothing moves it.
      return ref.threeD && spans(ref.sheet!, scope);
    const [first, last] = reach(ref.parts, 'row', down);
    const [left, rightmost] = reach(ref.parts, 'col', right);
    return (
      first <= block.bottom &&
      last >= block.top &&
      left <= block.right &&
      rightmost >= block.left
    );
  });
}

/** The rows or columns a reference covers, read from every cell of a rule. */
function reach(
  parts: readonly Part[],
  axis: 'row' | 'col',
  extra: number,
): [number, number] {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLUMNS;
  const pick = (p: Part) => (axis === 'row' ? p.row : p.col);
  const absolute = (p: Part) =>
    axis === 'row' ? p.rowAbsolute : p.colAbsolute;
  const values = parts.map(pick);
  // A column range (`B:B`) has no rows of its own, a row range no
  // columns: it covers every one of them.
  if (values.some((value) => value === undefined)) return [1, max];
  const numbers = values as number[];
  const moves = parts.some((part) => !absolute(part));
  return [
    // Not spread: a rule may list more ranges than a call takes arguments.
    numbers.reduce((a, b) => Math.min(a, b)),
    Math.min(
      numbers.reduce((a, b) => Math.max(a, b)) + (moves ? extra : 0),
      max,
    ),
  ];
}

/**
 * Whether the formula points at a cell by a reference that would move
 * if it were written somewhere else (`B1`, `$B1`, `B$1`). A conditional
 * format's threshold may not: MS-XLSX's `CT_Cfvo` holds its formula to
 * the absolute production rules.
 */
export function hasRelativeReference(formula: string): boolean {
  const tokens = tokenize(formula);
  return tokens.some((token, i) => {
    if (token.kind !== 'word') return false;
    const next = tokens[i + 1];
    const ref = parseReference(
      token.text,
      next?.kind === 'open' && next.text === '(',
    );
    if (!ref) return false;
    return ref.parts.some(
      (part) =>
        (part.col !== undefined && !part.colAbsolute) ||
        (part.row !== undefined && !part.rowAbsolute),
    );
  });
}
