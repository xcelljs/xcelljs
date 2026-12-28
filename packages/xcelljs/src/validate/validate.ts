import type { Ranged } from '../codec/range-index';
import type { FormulaSpan } from '../model/formula';
import type { TagSpan, XmlAttribute } from '../xml';
import type { ZipInput } from '../zip';
import type { Finding, RuleName } from './rules';

import { bind } from '../codec/bindings';
import { NS_MAIN, NS_MAIN_STRICT } from '../codec/namespace';
import { RangeIndex } from '../codec/range-index';
import { formatRange, parseRange } from '../model/address';
import { keepsRefAddress, refAddresses, tokenize } from '../model/formula';
import { OpcPackage, partKey } from '../opc';
import { pushAll } from '../util/arrays';
import { Utf8Decoder } from '../util/bytes';
import { OpcError } from '../util/errors';
import { SaxParser } from '../xml';
import { linked } from './linked';
import { Order, OrderGlance } from './order';
import { RULES } from './rules';

/** Where a sheet's drawing writes its shapes. */
const NS_XDR =
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

/** What a shape is made of, its placing among it. */
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export interface ValidateOptions {
  /** Rules to leave out, by name. */
  readonly skip?: readonly RuleName[];
}

/**
 * How to put a finding right, where there is one right answer: a flag
 * written without the space, a formula without what stood against
 * `#REF!`, a sheet without its empty list or with its cells in order, a table
 * with an id of its own. Offsets are into the part's decoded text.
 *
 * @internal
 */
export type Repair =
  | {
      readonly kind: 'attribute';
      readonly tag: TagSpan;
      readonly name: string;
      readonly value: string;
    }
  | {
      readonly kind: 'formula';
      /** What stands between the element's tags. */
      readonly start: number;
      readonly end: number;
      /** What to take out, counted in the text the element says. */
      readonly cuts: readonly FormulaSpan[];
    }
  | {
      readonly kind: 'element';
      /** The whole of it, tags and all: what is no element in it stays. */
      readonly start: number;
      readonly end: number;
    }
  /** The whole sheet's rows and cells, put in order after any other repair. */
  | { readonly kind: 'order' };

/**
 * A finding, with its repair where it has one.
 *
 * @internal
 */
export interface Seen {
  readonly finding: Finding;
  readonly repair: Repair | undefined;
}

/** How a walk tells what it finds. */
type Say = (
  rule: RuleName,
  where: string,
  message: string,
  repair?: Repair | undefined,
) => void;

/** The namespace bindings in effect at an element, and its own name. */
interface Open {
  readonly uri: string;
  readonly local: string;
  readonly attributes: readonly XmlAttribute[];
  readonly bindings: ReadonlyMap<string, string>;
  readonly tag: TagSpan;
  /** Whether an element child has been seen inside this one yet. */
  inside: number;
  /**
   * The text of a formula, gathered as it arrives. A parser hands text
   * over in as many pieces as it likes — a comment or a CDATA section
   * inside the element splits it — so a formula judged piece by piece
   * is judged on a part of itself. `<f>#REF<!--x-->!A1+1</f>` went out
   * unremarked that way, and Excel 16.118 gave back only the cached
   * number for it (2026-12-22, macOS), the same as for the plain
   * spelling. A list gathers too, since words in it are not
   * nothing. Nothing else does, so a sheet of a million rows does not.
   */
  text: string | undefined;
  /** The ranges a `<mergeCells>` has named so far. */
  merged: RangeIndex<Ranged> | undefined;
  /** Where the rows and cells of a `<sheetData>` have got to. */
  order: Order | undefined;
  /** What the `<tableColumns>` of a table has said so far. */
  columns: Columns | undefined;
  /**
   * Whether this is an extension list or in one. What is there belongs to
   * whoever wrote it, however like a sheet's own markup it looks: a fill
   * among it paints no cell. No rule has a word about it.
   */
  readonly extended: boolean;
  /** The element this one is in, for the rules that need one step up. */
  readonly within: Open | undefined;
}

/** The columns of a table: how many, and the first id one of them repeats. */
interface Columns {
  count: number;
  readonly ids: Set<number>;
  repeated: string | undefined;
}

/** A table as its part opens, for what only shows beside the others. */
interface TableTag {
  readonly part: string;
  readonly tag: TagSpan;
  readonly id: number;
}

/** Whether this element is SpreadsheetML's `local`, either spelling of it. */
function isMain(at: Open, local: string): boolean {
  return (
    at.local === local && (at.uri === NS_MAIN || at.uri === NS_MAIN_STRICT)
  );
}

function valueOf(at: Open, name: string): string | undefined {
  return at.attributes.find((one) => one.name === name)?.value;
}

/**
 * Whether the part is one of the kinds these rules are about, read
 * from its name alone — the one thing still known once its markup has
 * stopped making sense part way through.
 */
function reads(part: string): boolean {
  return /\.(?:xml|rels)$/iu.test(part) && !/^\/xl\/media\//iu.test(part);
}

const NO_BINDINGS: ReadonlyMap<string, string> = new Map();

/** Elements whose text is a formula: a cell's, and a table's copies of one. */
const FORMULAS = new Set(['f', 'calculatedColumnFormula', 'totalsRowFormula']);

/** What a data validation compares with: a list's words, or a formula. */
const COMPARED = 'formula1';

/**
 * Reads one part, telling `say` about every place a rule objects to.
 *
 * It walks the part rather than loading it: a worksheet is the biggest
 * thing in the package and nothing here needs to hold one. Names are
 * read by namespace, never by the prefix a producer happened to pick.
 */
async function walk(
  bytes: ReadableStream<Uint8Array>,
  skip: ReadonlySet<RuleName>,
  say: Say,
  tableOpens: (tag: TagSpan, id: number) => void,
): Promise<void> {
  let at: Open | undefined;
  let root: Open | undefined;
  // Text is only reported inside the root, so an element is always open.
  const gather = (said: string): void => {
    if (at!.text !== undefined) at!.text += said;
  };
  const parser = new SaxParser({
    openTag(name, attributes, _selfClosing, tag) {
      const colon = name.indexOf(':');
      const prefix = colon === -1 ? '' : name.slice(0, colon);
      const bindings = bind(at?.bindings ?? NO_BINDINGS, attributes);
      const local = colon === -1 ? name : name.slice(colon + 1);
      const open: Open = {
        uri: bindings.get(prefix) ?? '',
        local,
        attributes,
        bindings,
        tag,
        inside: 0,
        text: undefined,
        merged: undefined,
        order: undefined,
        columns: undefined,
        extended: at?.extended === true || local === 'extLst',
        within: at,
      };
      if (FORMULAS.has(local) || LISTS.includes(local) || local === COMPARED)
        open.text = '';
      if (at !== undefined) at.inside += 1;
      if (root === undefined) {
        root = open;
        const id = isMain(open, 'table') ? valueOf(open, 'id') : undefined;
        if (id !== undefined && /^\d+$/u.test(id)) tableOpens(tag, Number(id));
      }
      at = open;
      if (!open.extended) look(open, root, skip, say);
    },
    closeTag(_name, tag) {
      // The parser hands back only tags it matched, so there is always
      // one open here.
      if (!at!.extended) close(at!, tag, skip, say);
      at = at!.within;
    },
    // Text and CDATA both say what the element holds, and a parser
    // reports them apart. Taking only one of the two read
    // `<f><![CDATA[#REF!A1]]>+1</f>` as `+1`.
    text: gather,
    cdata: gather,
  });
  // Fed a piece at a time, so the biggest part in the package — a
  // sheet of a million rows — is never held whole, as bytes or as
  // text. A piece that is not UTF-8, or markup this parser will not
  // read, throws out of here and the part goes with it.
  const decoder = new Utf8Decoder();
  for await (const piece of bytes) parser.write(decoder.write(piece));
  parser.write(decoder.end());
  parser.end();
}

/** The rules that can answer from the start tag alone. */
function look(
  at: Open,
  root: Open,
  skip: ReadonlySet<RuleName>,
  say: Say,
): void {
  if (!skip.has('table-range-backwards') && isMain(at, 'table')) {
    const ref = valueOf(at, 'ref');
    if (ref !== undefined && isBackwards(ref))
      say(
        'table-range-backwards',
        ref,
        `the table's range \`${ref}\` ends before it starts`,
      );
  }
  if (!skip.has('gradient-out-of-range')) lookAtGradient(at, say);
  if (!skip.has('merges-overlap')) lookAtMerge(at, say);
  if (!skip.has('cells-out-of-order')) lookAtOrder(at);
  if (!skip.has('table-columns-mismatch')) lookAtColumn(at);
  if (!skip.has('flag-with-space')) {
    const flags = flagsOf(at, root);
    for (const one of at.attributes) {
      if (!flags.includes(one.name)) continue;
      if (one.value === one.value.trim()) continue;
      // Only what XML calls space, and only down to a flag: what else
      // the text might have meant is not for this to say.
      const value = one.value.replace(/^[ \t\r\n]+|[ \t\r\n]+$/gu, '');
      say(
        'flag-with-space',
        `${at.local}/@${one.name}`,
        `\`${one.name}\` is written as \`${one.value}\`, with space around it`,
        /^(?:true|false|1|0)$/u.test(value)
          ? { kind: 'attribute', tag: at.tag, name: one.name, value }
          : undefined,
      );
    }
  }
}

/** Whether this element is SpreadsheetML's, inside these, nearest first. */
function isUnder(at: Open, ...names: readonly string[]): boolean {
  let up = at.within;
  for (const name of names) {
    if (up === undefined || !isMain(up, name)) return false;
    up = up.within;
  }
  return true;
}

/**
 * Whether this says a number outside 0 to 1, spelled in any of the ways
 * Excel reads one: `-.5` and `2.` cost a cell its fill as `-0.5` and `2`
 * do, and `.5` and `1.` are read (16.118, 2026-12-23). A spelling that is no plain
 * number — with space around it, say — is not one that was measured, and
 * gets no word.
 */
function isOutside(said: string | undefined): boolean {
  if (
    said === undefined ||
    !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/u.test(said)
  )
    return false;
  const value = Number(said);
  return value < 0 || value > 1;
}

/** A stop, or a side of the box, that a gradient fill places off its scale. */
function lookAtGradient(at: Open, say: Say): void {
  if (isMain(at, 'gradientFill') && isUnder(at, 'fill', 'fills')) {
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const said = valueOf(at, side);
      if (isOutside(said))
        say(
          'gradient-out-of-range',
          `gradientFill/@${side}`,
          `\`${side}\` is \`${said!}\`, and a gradient runs from 0 to 1`,
        );
    }
    return;
  }
  if (!isMain(at, 'stop') || !isUnder(at, 'gradientFill', 'fill', 'fills'))
    return;
  const position = valueOf(at, 'position');
  if (isOutside(position))
    say(
      'gradient-out-of-range',
      `gradientFill/stop[@position="${position!}"]`,
      `the stop is at \`${position!}\`, and a gradient runs from 0 to 1`,
    );
}

/**
 * A merged range over one named before it. One that is, is not kept to
 * compare with: Excel drops it, and what it makes of a third that touches
 * only the dropped one was not measured.
 */
function lookAtMerge(at: Open, say: Say): void {
  if (!isMain(at, 'mergeCell') || !isUnder(at, 'mergeCells', 'worksheet'))
    return;
  const ref = valueOf(at, 'ref') ?? '';
  const range = parseRange(ref);
  if (range === undefined) return;
  const merged = (at.within!.merged ??= new RangeIndex());
  const first = merged.overlapping(range);
  if (first === undefined) merged.add({ range });
  else
    say(
      'merges-overlap',
      `mergeCells/mergeCell[@ref="${ref}"]`,
      `the merged range \`${ref}\` overlaps \`${formatRange(first.range)}\``,
    );
}

/** Counts a column of a table, and its id among the others'. */
function lookAtColumn(at: Open): void {
  if (!isMain(at, 'tableColumn') || !isUnder(at, 'tableColumns', 'table'))
    return;
  const columns = (at.within!.columns ??= {
    count: 0,
    ids: new Set(),
    repeated: undefined,
  });
  columns.count += 1;
  const id = valueOf(at, 'id');
  if (id === undefined || !/^\d+$/u.test(id)) return;
  if (columns.ids.has(Number(id))) columns.repeated ??= id;
  columns.ids.add(Number(id));
}

/** Says what is wrong with a table's columns, once all of them are in. */
function sayColumns(at: Open, say: Say): void {
  const { columns } = at;
  if (columns === undefined) return;
  const ref = valueOf(at.within!, 'ref') ?? '';
  const range = isBackwards(ref) ? undefined : parseRange(ref);
  const wide = range && range.right - range.left + 1;
  // What else is in there may hold columns, Markup Compatibility's two ways of
  // writing one say, and how many of those Excel takes was not measured.
  const all = at.inside === columns.count;
  if (all && wide !== undefined && wide !== columns.count)
    say(
      'table-columns-mismatch',
      'table/tableColumns',
      `the table's range \`${ref}\` is ${wide} wide, and it lists ${columns.count}`,
    );
  else if (columns.repeated !== undefined)
    say(
      'table-columns-mismatch',
      `table/tableColumns/tableColumn[@id="${columns.repeated}"]`,
      `two columns of the table have the id \`${columns.repeated}\``,
    );
}

/** The most a string in a data validation may hold. */
const MOST_COMPARED = 255;

/** A string longer than Excel takes, in what a data validation compares with. */
function sayCompared(at: Open, say: Say): void {
  if (
    !isMain(at, COMPARED) ||
    !isUnder(at, 'dataValidation', 'dataValidations', 'worksheet')
  )
    return;
  const longest = longestString(at.text!);
  if (longest <= MOST_COMPARED) return;
  const sqref = valueOf(at.within!, 'sqref') ?? '';
  say(
    'validation-string-too-long',
    `dataValidation[@sqref="${sqref}"]/${COMPARED}`,
    `it holds a string of ${longest} characters, and Excel takes ${MOST_COMPARED}`,
  );
}

/**
 * How long the longest string in a formula is, counted as Excel counts it:
 * without its quotes, `""` in it being one.
 */
function longestString(formula: string): number {
  // Its quotes and all, it is no longer than the formula.
  if (formula.length <= MOST_COMPARED) return 0;
  let tokens;
  try {
    tokens = tokenize(formula);
  } catch {
    // One that leaves something open is no formula, and says nothing.
    return 0;
  }
  let longest = 0;
  for (const { kind, text } of tokens)
    if (kind === 'string' && text.length > longest)
      longest = Math.max(
        longest,
        text.slice(1, -1).replace(/""/gu, '"').length,
      );
  return longest;
}

/** Tells the sheet's {@link Order} of a row, a cell or a shared formula. */
function lookAtOrder(at: Open): void {
  if (isMain(at, 'c')) {
    if (isUnder(at, 'row', 'sheetData', 'worksheet'))
      at.within!.within!.order!.cellOpens(valueOf(at, 'r'));
  } else if (isMain(at, 'row')) {
    if (isUnder(at, 'sheetData', 'worksheet'))
      at.within!.order!.rowOpens(valueOf(at, 'r'));
  } else if (isMain(at, 'f')) {
    if (
      valueOf(at, 't') === 'shared' &&
      isUnder(at, 'c', 'row', 'sheetData', 'worksheet')
    )
      at.within!.within!.within!.order!.sharedOpens();
  } else if (isMain(at, 'sheetData') && isUnder(at, 'worksheet'))
    at.order = new Order();
}

/**
 * The attributes of this element Excel refuses the file over: the flips
 * of a shape in a drawing, and two flags of a type in the metadata part.
 * Only these four were measured, each on the element named here; a sheet
 * takes the same spelling and merely ignores it, which is why the part
 * matters as much as the name.
 *
 * An attribute of the same name in an extension may be no flag at all
 * (see {@link Open.extended}): Excel 16.118 opened
 * a picture whose extension held `<vendor:settings copy=" true "/>`
 * without a word (macOS, 2026-12-22).
 */
function flagsOf(at: Open, root: Open): readonly string[] {
  return root.local === 'wsDr' && root.uri === NS_XDR
    ? at.local === 'xfrm' && (at.uri === NS_A || at.uri === NS_XDR)
      ? ['flipH', 'flipV']
      : []
    : isMain(root, 'metadata') && isMain(at, 'metadataType')
      ? ['copy', 'pasteAll']
      : [];
}

/** The lists of a worksheet Excel will not have empty. */
const LISTS: readonly string[] = RULES['empty-list'].needs;

/** What a list says of itself, which goes with it when it is empty. */
const OF_A_LIST: ReadonlySet<string> = new Set([
  'count',
  'sqref',
  'pivot',
  'disablePrompts',
  'xWindow',
  'yWindow',
]);

/**
 * Whether taking this list out takes nothing of anybody's with it. A
 * comment or a processing instruction in it can stay where the list was;
 * an attribute of somebody else's, or words, have nowhere to go.
 */
function isSpare(at: Open): boolean {
  return (
    !/[^ \t\r\n]/u.test(at.text!) &&
    at.attributes.every(
      ({ name }) =>
        OF_A_LIST.has(name) || name === 'xmlns' || name.startsWith('xmlns:'),
    )
  );
}

/** The rules that can only answer once the element's children are in. */
function close(
  at: Open,
  end: TagSpan,
  skip: ReadonlySet<RuleName>,
  say: Say,
): void {
  sayText(at, end, skip, say);
  if (!skip.has('validation-string-too-long')) sayCompared(at, say);
  if (isMain(at, 'tableColumns')) sayColumns(at, say);
  const order = at.order?.said;
  if (order !== undefined)
    say(
      'cells-out-of-order',
      `sheetData/${order.where}`,
      order.message,
      order.plain ? { kind: 'order' } : undefined,
    );
  if (
    !skip.has('empty-list') &&
    at.inside === 0 &&
    LISTS.includes(at.local) &&
    isMain(at, at.local) &&
    isUnder(at, 'worksheet')
  )
    say(
      'empty-list',
      `worksheet/${at.local}`,
      `\`${at.local}\` has nothing in it`,
      isSpare(at)
        ? { kind: 'element', start: at.tag.start, end: end.end }
        : undefined,
    );
  if (
    !skip.has('gradient-stop-without-color') &&
    isMain(at, 'stop') &&
    at.inside === 0 &&
    at.within !== undefined &&
    isMain(at.within, 'gradientFill')
  ) {
    const position = valueOf(at, 'position') ?? '';
    say(
      'gradient-stop-without-color',
      `gradientFill/stop[@position="${position}"]`,
      'the stop names no color',
    );
  }
  if (
    !skip.has('autofilter-without-header-row') &&
    isMain(at, 'autoFilter') &&
    at.within !== undefined &&
    isMain(at.within, 'table')
  ) {
    const count = valueOf(at.within, 'headerRowCount') ?? '';
    if (!saysNoHeaderRow(count)) return;
    const name = valueOf(at.within, 'displayName') ?? '';
    say(
      'autofilter-without-header-row',
      `table[@displayName="${name}"]/autoFilter`,
      // As the part spells it, so that searching the part finds it.
      `the table says \`headerRowCount="${count}"\` and still holds a filter`,
    );
  }
}

/**
 * Whether the table says it has no header row, spelled as Excel reads
 * it. Asked what it made of each spelling (16.118, macOS, 2026-12-22),
 * Excel showed headers for `1` and, surprisingly, for `" 0 "` — it
 * does not strip the space, so that table has a header row and its
 * filter is nothing to say a word about. `0` and `00` both came back
 * as no header row.
 */
function saysNoHeaderRow(said: string): boolean {
  return /^0+$/u.test(said);
}

function sayText(
  at: Open,
  end: TagSpan,
  skip: ReadonlySet<RuleName>,
  say: Say,
): void {
  const said = at.text;
  if (said === undefined || !FORMULAS.has(at.local)) return;
  if (skip.has('ref-error-keeps-address')) return;
  // A formula, and only a formula. `#REF!Apple` in a shared string or
  // in a cell's text is somebody's word, not a reference — and what
  // was measured was a formula.
  if (!isMain(at, at.local) || !keepsRefAddress(said)) return;
  // An element inside a formula is nothing this knows how to go around.
  const cuts = at.inside === 0 ? refAddresses(said) : undefined;
  const repair: Repair | undefined = cuts && {
    kind: 'formula',
    start: at.tag.end,
    end: end.start,
    cuts,
  };
  const holder = at.within;
  const cell =
    holder !== undefined && isMain(holder, 'c')
      ? valueOf(holder, 'r')
      : undefined;
  const column =
    holder !== undefined && isMain(holder, 'tableColumn')
      ? valueOf(holder, 'name')
      : undefined;
  const above =
    cell !== undefined
      ? `c[@r="${cell}"]/`
      : column !== undefined
        ? `tableColumn[@name="${column}"]/`
        : '';
  say(
    'ref-error-keeps-address',
    `${above}${at.local}`,
    `\`${said.trim()}\` keeps a reference against \`#REF!\``,
    repair,
  );
}

/**
 * A corner of a range, read loosely: the sheet's own reader refuses row
 * 0, and a range is only backwards because one of these is smaller than
 * the other, so this counts rather than judges.
 */
const CORNER = /^\$?(?<letters>[A-Za-z]{1,3})\$?(?<digits>\d{1,7})$/u;

function corner(text: string): { col: number; row: number } | undefined {
  const said = CORNER.exec(text)?.groups;
  if (said === undefined) return undefined;
  let col = 0;
  for (const letter of said['letters']!)
    col = col * 26 + ((letter.charCodeAt(0) & ~0x20) - 64);
  return { col, row: Number(said['digits']) };
}

/** Whether a range's end is before its start on either axis. */
function isBackwards(ref: string): boolean {
  const colon = ref.indexOf(':');
  if (colon === -1) return false;
  const from = corner(ref.slice(0, colon));
  const to = corner(ref.slice(colon + 1));
  if (from === undefined || to === undefined) return false;
  return to.row < from.row || to.col < from.col;
}

/**
 * Reads a workbook and says where it tells Excel something Excel will not
 * read — a file it refuses to open, asks to repair, or opens without
 * some of what is in it.
 *
 * It reads the **parts as they are written**, not the model: the reader
 * forgives and tidies on the way in, so a file that would make Excel
 * balk can come through it looking perfectly well. Every rule carries the
 * measurement that earned it; see {@link RULES}.
 *
 * An empty answer is not a promise that Excel will open the file. It says
 * only that none of the things we have measured is in it.
 */
export async function validate(
  input: ZipInput,
  options: ValidateOptions = {},
): Promise<Finding[]> {
  return findingsIn(await OpcPackage.open(input), options);
}

/**
 * Whether the part's bytes hold any of the text the rules still in play
 * need (see {@link Rule.needs}). A part that holds none of it cannot
 * make any of them say a word, so it never has to be parsed.
 *
 * The bytes are read a piece at a time and only the tail of one is
 * kept, so a marker split across two pieces is still found and no part
 * is ever held whole.
 *
 * @internal
 */
export async function mayHold(
  bytes: ReadableStream<Uint8Array>,
  skip: ReadonlySet<RuleName>,
): Promise<boolean> {
  const merging = !skip.has('merges-overlap');
  const comparing = !skip.has('validation-string-too-long');
  const markers: string[] = [];
  for (const [name, rule] of Object.entries(RULES))
    if (!GLANCED.has(name) && !skip.has(name as RuleName))
      markers.push(...rule.needs);
  const listing = !skip.has('empty-list');
  const ordering = !skip.has('cells-out-of-order');
  // Both stand after the cells, so what is held from the first of them on is
  // looked through once, at the end.
  const late = [...(merging ? [MERGE] : []), ...(comparing ? [COMPARED] : [])];
  if (markers.length + late.length === 0 && !listing && !ordering) return false;
  const keep = Math.max(MERGE.length, ...markers.map((one) => one.length));
  // Latin-1 keeps one byte one character, so an ASCII marker is found
  // at the byte it starts at and nowhere else.
  const decoder = new TextDecoder('latin1');
  const lists = new ListGlance();
  const order = new OrderGlance();
  let tail = '';
  let read = 0;
  /** The part from the first of those on, which is near its end. */
  let rest: string | undefined;
  for await (const piece of bytes) {
    const text = decoder.decode(piece);
    const held = tail + text;
    // Leaving the loop cancels the stream; cancelling it here would
    // throw, because the iterator holds the reader.
    // Every part may open with `<?xml`, at its first byte or after a
    // mark of three; a formula cannot stand that early.
    const early = Math.max(0, 4 - (read - tail.length));
    if (markers.some((one) => held.includes(one, one === '<?' ? early : 0)))
      return true;
    if (listing && lists.sees(text)) return true;
    if (ordering && order.sees(text)) return true;
    if (rest !== undefined) rest += text;
    else {
      const at = late.map((one) => held.indexOf(one)).filter((n) => n !== -1);
      if (at.length > 0) rest = held.slice(Math.min(...at));
    }
    // A cell may say the word too, with the whole sheet after it.
    if (rest !== undefined && rest.length > REST_HELD) return true;
    read += piece.length;
    tail = held.slice(-keep);
  }
  return (
    rest !== undefined &&
    ((merging && mayOverlap(rest)) || (comparing && mayBeLong(rest)))
  );
}

/** The rules looked for by more than the text they need. */
const GLANCED: ReadonlySet<string> = new Set([
  'merges-overlap',
  'empty-list',
  'cells-out-of-order',
  'validation-string-too-long',
]);

/** A list's name with what may stand before it, and the most of one cut off. */
const LISTED = new RegExp(`[<:](?:${LISTS.join('|')})(?=[\\s/>])`, 'gu');
const LISTED_HELD = Math.max(...LISTS.map((one) => one.length)) + 1;

/**
 * Looks for a list that closes before an element opens in it. A comment
 * in it is a maybe, and so is the end of one with a prefix: the part is
 * read properly then.
 *
 * What stands between a list's name and the next `<` may be as long as
 * its writer likes, so none of it is held: only whether a `>` was in it.
 * Holding it and looking again with every piece took 0.6 s over 16 MB of
 * space (2026-12-23).
 */
class ListGlance {
  /** What of the text before the next piece needs, a name cut in two say. */
  private tail = '';
  /** Whether a list's name was read, and no `<` after it yet. */
  private inside = false;
  private closed = false;

  sees(text: string): boolean {
    const held = this.tail + text;
    let at = 0;
    for (;;) {
      if (!this.inside) {
        LISTED.lastIndex = at;
        if (!LISTED.test(held)) {
          this.tail = held.slice(Math.max(at, held.length - LISTED_HELD));
          return false;
        }
        at = LISTED.lastIndex;
        this.inside = true;
        this.closed = false;
      }
      const next = held.indexOf('<', at);
      const said = held.slice(at, next === -1 ? undefined : next);
      if (said.includes('/>')) return true;
      this.closed ||= said.includes('>');
      if (next === -1) {
        // The `/` of a `/>` cut in two.
        this.tail = said.slice(-1);
        return false;
      }
      if (this.closed) {
        const after = held[next + 1];
        if (after === undefined) {
          this.tail = '<';
          return false;
        }
        if (after === '/' || after === '!' || after === '?') return true;
      }
      this.inside = false;
      at = next;
    }
  }
}

/** What a merge is called, and how much from the first late marker on is held. */
const MERGE = 'mergeCell';
const REST_HELD = 1 << 22;

/**
 * Whether merges written the plain way overlap. Nearly every sheet that
 * has merges has some that do not, and parsing all of its cells to say so
 * made a save of a million of them half as slow again (2026-12-23). One
 * written any other way \u2014 an escape, another attribute \u2014 is a
 * maybe, and the part is read properly.
 */
function mayOverlap(text: string): boolean {
  const index = new RangeIndex<Ranged>();
  let plain = 0;
  for (const [, ref] of text.matchAll(/mergeCell ref="([A-Z0-9:]*)"/gu)) {
    plain += 1;
    const range = parseRange(ref!);
    if (range === undefined) continue;
    if (index.overlapping(range) !== undefined) return true;
    index.add({ range });
  }
  return [...text.matchAll(/mergeCell(?!s)/gu)].length !== plain;
}

/**
 * Whether what a data validation compares with may hold a string too long.
 * It is no longer than the bytes it is written in, so nearly every one is told
 * from where it ends and where the tag before it began. An extension's has an
 * element in it, and ends after that one's end tag. A comment or the like may
 * hold what looks like a tag, so any at all is a maybe.
 */
function mayBeLong(text: string): boolean {
  if (/<[!?]/u.test(text)) return true;
  for (const { index } of text.matchAll(/<\/[^<>]*formula1/gu)) {
    if (index - text.lastIndexOf('<', index - 1) > MOST_COMPARED) return true;
  }
  return false;
}

/**
 * The same, over a package already open. A caller that has one — and
 * an input that can only be read once, a stream among them — must come
 * this way rather than opening the bytes again.
 *
 * @internal
 */
export async function findingsIn(
  pkg: OpcPackage,
  options: ValidateOptions = {},
  /**
   * What to do about a part these rules cannot walk. `validate` is
   * looking at somebody else's file and says so; a check before a save
   * must stay quiet, because only a measured finding may stop a save
   * and a part carried through untouched (P2) saves perfectly well
   * however odd its markup — UTF-16 custom XML, say.
   */
  unreadable: 'throw' | 'leave' = 'throw',
): Promise<Finding[]> {
  return (await lookOver(pkg, options, unreadable)).map((one) => one.finding);
}

/** The parts SpreadsheetML and its drawings are written in. */
const WRITTEN_IN =
  /^application\/vnd\.(?:openxmlformats-officedocument\.(?:spreadsheetml\.|drawing)|ms-excel\.).*\+xml$/iu;
const WORKSHEET =
  /^application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.worksheet\+xml$/iu;
const TABLE =
  /^application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.table\+xml$/iu;

/**
 * The rules with nothing to say about a part of this content type. Custom
 * XML is anybody's data: a copy of a sheet kept there is one Excel never
 * reads as a sheet, however well it looks like one.
 */
function without(
  type: string | undefined,
  skip: ReadonlySet<RuleName>,
): ReadonlySet<RuleName> {
  if (type === undefined || !WRITTEN_IN.test(type))
    return new Set(Object.keys(RULES) as RuleName[]);
  return WORKSHEET.test(type)
    ? skip
    : new Set<RuleName>([
        ...skip,
        'empty-list',
        'merges-overlap',
        'cells-out-of-order',
        'validation-string-too-long',
      ]);
}

/**
 * {@link findingsIn}, with what a repair needs to know as well.
 *
 * @internal
 */
export async function lookOver(
  pkg: OpcPackage,
  options: ValidateOptions,
  unreadable: 'throw' | 'leave',
): Promise<Seen[]> {
  const asked = new Set(options.skip ?? []);
  const seen: Seen[] = [];
  const tables: TableTag[] = [];
  for (const part of pkg.partNames) {
    const skip = without(pkg.contentTypeOf(part), asked);
    const said: Seen[] = [];
    try {
      // Before a save the cheap read comes first: it leaves the big
      // parts alone, and it can only ever say "nothing here" about a
      // part none of the rules could have spoken about. It is inside
      // the catch because it has to read the bytes, and a part whose
      // bytes will not come back — a broken CRC on an image, say —
      // was copied through without being read before this, and still
      // is.
      if (
        unreadable === 'leave' &&
        !(await mayHold(await pkg.stream(part), skip))
      )
        continue;
      await walk(
        await pkg.stream(part),
        skip,
        (rule, where, message, repair) => {
          said.push({ finding: { rule, part, where, message }, repair });
        },
        (tag, id) => {
          if (!skip.has('table-id-repeated')) tables.push({ part, tag, id });
        },
      );
    } catch (error) {
      // A part these rules never read — an SVG with a doctype in front
      // of it, a part with nothing in it — is carried through
      // untouched (P2) and is nothing to say a word about. A part they
      // do read is another matter: giving up on half of a sheet and
      // calling the file well is a green build on a file Excel will
      // not open.
      if (!reads(part) || unreadable === 'leave') continue;
      throw new OpcError(`${part}: ${String(error)}`);
    }
    pushAll(seen, said);
  }
  const repeats = new Set(tables.map((one) => one.id)).size < tables.length;
  if (!repeats && !seen.some((one) => isLinked(pkg, one.finding.part)))
    return seen;
  const book = await linked(pkg);
  if (book === undefined)
    return [
      ...seen,
      ...repeatedIds(
        pkg,
        tables,
        tables.map((one) => one.part),
      ),
    ];
  // Excel reads no sheet without a tab and no table a sheet does not name, so
  // whatever one of those says costs nobody anything.
  const read = new Set([...book.sheets, ...book.tables].map(partKey));
  return [
    ...seen.filter(
      ({ finding: { part } }) =>
        !isLinked(pkg, part) || read.has(partKey(part)),
    ),
    ...repeatedIds(pkg, tables, book.tables),
  ];
}

/** Whether this is a part the workbook has to lead to: a sheet, or a table. */
function isLinked(pkg: OpcPackage, part: string): boolean {
  const type = String(pkg.contentTypeOf(part));
  return WORKSHEET.test(type) || TABLE.test(type);
}

/** A slicer over a table finds it by its id. */
const SLICER_CACHE = /slicerCache\+xml$/iu;

/** The tables with the id of one before them, of the parts named. */
function repeatedIds(
  pkg: OpcPackage,
  tables: readonly TableTag[],
  named: readonly string[],
): Seen[] {
  const taken = new Set(tables.map((one) => one.id));
  const sliced = pkg.partNames.some((part) =>
    SLICER_CACHE.test(String(pkg.contentTypeOf(part))),
  );
  const byPart = new Map(tables.map((one) => [partKey(one.part), one]));
  const seen: Seen[] = [];
  const first = new Map<number, string>();
  let free = 1;
  for (const key of new Set(named.map(partKey))) {
    const table = byPart.get(key);
    if (table === undefined) continue;
    const { part, tag, id } = table;
    const other = first.get(id);
    if (other === undefined) {
      first.set(id, part);
      continue;
    }
    while (taken.has(free)) free += 1;
    taken.add(free);
    seen.push({
      finding: {
        rule: 'table-id-repeated',
        part,
        where: 'table/@id',
        message: `the table's id \`${id}\` is that of ${other} too`,
      },
      repair: sliced
        ? undefined
        : { kind: 'attribute', tag, name: 'id', value: String(free) },
    });
  }
  return seen;
}
