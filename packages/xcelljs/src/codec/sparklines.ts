import type { CellRange } from '../model/address';
import type { AxisEdit, ShiftScope } from '../model/shift';
import type { Edit } from '../xml';
import type { Located } from './names';
import type { TextSlot } from './ranges';

import { formatRange, parseRange } from '../model/address';
import {
  refusalOf,
  shiftFormula,
  shiftRange,
  translateFormula,
} from '../model/shift';
import { WriteError } from '../util/errors';
import { splice } from '../xml';
import { NS_X14, NS_XM, prune, removal } from './cf-extensions';
import { textOf } from './fragment';
import { children, enter, localIn } from './names';
import { outline } from './outline';
import { fillSlot, overlaps, slotOf, withoutUid } from './ranges';
import { isRevisionNamespace } from './scope';
import { mentionsSheet } from './sheet-copy';

/**
 * The sparklines a sheet keeps in its `<extLst>`: each `<x14:sparkline>` is
 * drawn in the cell its `<xm:sqref>` names and reads the cells its `<xm:f>`
 * names, and a group may read its dates from an `<xm:f>` of its own.
 *
 * What Excel does with them (16.115, 2027-01-02): every reference moves,
 * grows and shrinks as a formula's does, and is renamed and retargeted as
 * one. A sparkline left reading nothing keeps its cell and loses its
 * `<xm:f>`, and a group its dates, though it still says `dateAxis`. Where a
 * deleted sheet held the dates Excel writes `#REF!` instead, and then cannot
 * open the file it saved: they go there too, which it opens. A
 * sparkline goes with its cell, a group with its last sparkline, and what
 * held the groups with the last of them. Copied rows get a group of their
 * own for each group on them, its references moved as the copy moved.
 */

/** How deep an `<xm:f>` sits below `<extLst>`: ext, groups, group, sparklines, sparkline, f. */
const DEPTH = 7;

const WRAPPER = {
  local: 'sparklineGroups',
  uri: '{05c60535-1f16-4fd2-b633-f4f36f0b64e0}',
};

/** An element holding text: what it says, and where to say it anew. */
interface Said {
  readonly element: Located;
  readonly slot: TextSlot;
  readonly text: string;
}

interface Sparkline {
  readonly element: Located;
  /** What it reads; `undefined` when it reads nothing any more. */
  readonly formula: Said | undefined;
  readonly cell: Said;
  readonly at: CellRange;
}

interface Group {
  readonly element: Located;
  /** Where its dates are, when it draws over a date axis. */
  readonly dates: Said | undefined;
  readonly sparklines: readonly Sparkline[];
}

/**
 * One reference or one name, which is all Excel lets a sparkline read.
 * Anything else may come to read some of its cells and not others, and
 * what Excel does then is not measured.
 */
const REFERENCE =
  /^\s*('([^']|'')+'!|[^'!,()\s+*/&=<>^"-]+!)?(#REF!|[^'!,()\s+*/&=<>^"-]+)\s*$/u;

/** The groups xcelljs can move, in file order; one it cannot is left out. */
function groupsOf(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): Group[] {
  const groups: Group[] = [];
  for (const ext of children(enter(bindings, outline(markup, DEPTH))))
    for (const wrapper of children(ext)) {
      if (localIn(wrapper, NS_X14) !== WRAPPER.local) continue;
      for (const element of children(wrapper)) {
        const group = read(markup, element);
        if (group) groups.push(group);
      }
    }
  return groups;
}

/**
 * The group, or `undefined` where it holds anything but its colours, its
 * dates and sparklines drawn in one cell each: what that says might have to
 * move too, and a comment would go unseen with what it is written in.
 */
function read(markup: string, element: Located): Group | undefined {
  const { open, close } = element.node;
  if (localIn(element, NS_X14) !== 'sparklineGroup') return undefined;
  if (/<[!?]/.test(markup.slice(open.start, close.end))) return undefined;
  let dates: Said | undefined;
  const sparklines: Sparkline[] = [];
  for (const child of children(element)) {
    const local = localIn(child, NS_X14);
    if (local?.startsWith('color')) continue;
    if (local === 'sparklines') {
      for (const item of children(child)) {
        const sparkline = readSparkline(markup, item);
        if (!sparkline) return undefined;
        sparklines.push(sparkline);
      }
      continue;
    }
    const said = reading(markup, child);
    if (!said || dates) return undefined;
    dates = said;
  }
  return { element, dates, sparklines };
}

function readSparkline(
  markup: string,
  element: Located,
): Sparkline | undefined {
  if (localIn(element, NS_X14) !== 'sparkline') return undefined;
  const parts = children(element);
  const cell = parts.pop();
  if (!cell || localIn(cell, NS_XM) !== 'sqref' || parts.length > 1)
    return undefined;
  const formula = parts[0] && reading(markup, parts[0]);
  if (parts[0] && !formula) return undefined;
  const said = say(markup, cell);
  const at = parseRange(said.text.trim());
  if (!at || at.top !== at.bottom || at.left !== at.right) return undefined;
  return { element, formula, cell: said, at };
}

/** An `<xm:f>` holding a reference, or `undefined`. */
function reading(markup: string, element: Located): Said | undefined {
  if (localIn(element, NS_XM) !== 'f') return undefined;
  const said = say(markup, element);
  return element.node.children.length === 0 && REFERENCE.test(said.text)
    ? said
    : undefined;
}

function say(markup: string, element: Located): Said {
  return {
    element,
    slot: slotOf(markup, element.node, 0),
    text: textOf(markup, element.node),
  };
}

/**
 * The `<extLst>` without the sparklines xcelljs moves, `''` when it held
 * nothing else: what is left can be searched for cells that would stay
 * where they were written.
 */
export function sparklinesRest(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): string {
  const edits = groupsOf(markup, bindings).map(({ element }) =>
    removal(element),
  );
  return prune(splice(markup, edits), bindings, WRAPPER);
}

/** What the sparklines read, dates included. */
export function sparklineFormulas(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): string[] {
  return groupsOf(markup, bindings).flatMap(({ dates, sparklines }) =>
    [dates, ...sparklines.map(({ formula }) => formula)].flatMap((said) =>
      said ? [said.text] : [],
    ),
  );
}

/**
 * Whether a sparkline reads sheet `name`, or, on that sheet itself (`own`),
 * is drawn in `block` or reads the sheet without naming it.
 */
export function sparklinesMeet(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  name: string,
  block: CellRange,
  own: boolean,
): boolean {
  return (
    sparklineFormulas(markup, bindings).some(
      (formula) =>
        mentionsSheet(formula, name) || (own && !formula.includes('!')),
    ) ||
    (own &&
      groupsOf(markup, bindings).some(({ sparklines }) =>
        sparklines.some(({ at }) => overlaps(at, block)),
      ))
  );
}

/**
 * Why the sparklines cannot follow a row or column edit, as a phrase to
 * name the sheet with, or `undefined`. Nothing is changed.
 */
export function sparklinesRefusal(
  markup: string,
  edit: AxisEdit,
  scope: ShiftScope,
  bindings: ReadonlyMap<string, string>,
): string | undefined {
  return refusalOf(() => shiftSparklines(markup, edit, scope, bindings));
}

/**
 * The `<extLst>` with its sparklines moved, or `''` when nothing is left in
 * it. Check with {@link sparklinesRefusal} first.
 */
export function shiftSparklines(
  markup: string,
  edit: AxisEdit,
  scope: ShiftScope,
  bindings: ReadonlyMap<string, string>,
): string {
  const edits: Edit[] = [];
  let emptied = false;
  const follow = (said: Said | undefined) => {
    if (!said) return;
    const moved = shiftFormula(said.text, edit, scope);
    if (moved === said.text) return;
    edits.push(
      moved.trimEnd().endsWith('#REF!')
        ? removal(said.element)
        : fillSlot(said.slot, moved),
    );
  };
  for (const { element, dates, sparklines } of groupsOf(markup, bindings)) {
    const left = scope.own
      ? sparklines.filter(({ at }) => shiftRange(at, edit))
      : sparklines;
    if (left.length < sparklines.length && edit.count > 0)
      throw new WriteError("it would push a sparkline past the sheet's end");
    if (left.length === 0 && sparklines.length > 0) {
      edits.push(removal(element));
      emptied = true;
      continue;
    }
    follow(dates);
    for (const sparkline of sparklines) {
      if (!left.includes(sparkline)) {
        edits.push(removal(sparkline.element));
        continue;
      }
      follow(sparkline.formula);
      if (!scope.own) continue;
      const cell = formatRange(shiftRange(sparkline.at, edit)!);
      if (cell !== formatRange(sparkline.at))
        edits.push(fillSlot(sparkline.cell.slot, cell));
    }
  }
  const moved = splice(markup, edits);
  return emptied ? prune(moved, bindings, WRAPPER) : moved;
}

/** The edits putting what the sparklines read through `map`, as a rename does. */
export function sparklineEdits(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  map: (formula: string) => string,
): Edit[] {
  return groupsOf(markup, bindings).flatMap(({ dates, sparklines }) =>
    [dates, ...sparklines.map(({ formula }) => formula)].flatMap((said) => {
      const text = said && map(said.text);
      return said && text !== said.text ? [fillSlot(said.slot, text!)] : [];
    }),
  );
}

/** The `<extLst>` with its sparklines reading nothing of sheet `name`, which is gone. */
export function dropSparklineSheet(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  name: string,
): string {
  const edits = groupsOf(markup, bindings).flatMap(({ dates, sparklines }) =>
    [dates, ...sparklines.map(({ formula }) => formula)].flatMap((said) =>
      said && mentionsSheet(said.text, name) ? [removal(said.element)] : [],
    ),
  );
  return splice(markup, edits);
}

/**
 * The `<extLst>` with the sparklines drawn in `source` copied `dRow` rows
 * down and `dCol` columns right, after the insert that made room for them.
 * Throws where a copy would read cells off the sheet, which is not measured.
 */
export function copySparklines(
  markup: string,
  source: CellRange,
  dRow: number,
  dCol: number,
  bindings: ReadonlyMap<string, string>,
): string {
  const edits: Edit[] = [];
  for (const { element, dates, sparklines } of groupsOf(markup, bindings)) {
    const copied = sparklines.filter(({ at }) => overlaps(at, source));
    if (copied.length === 0) continue;
    const { node } = element;
    const inside: Edit[] = [
      {
        start: node.open.start,
        end: node.open.end,
        text: withoutUid(
          markup.slice(node.open.start, node.open.end),
          revisionIds(element),
        ),
      },
    ];
    const follow = (said: Said | undefined) => {
      if (!said) return;
      const text = translateFormula(said.text, dRow, dCol);
      if (text !== said.text && text.includes('#REF!'))
        throw new WriteError(
          `the copy of a sparkline would read cells off the sheet (${said.text})`,
        );
      inside.push(fillSlot(said.slot, text));
    };
    follow(dates);
    for (const sparkline of sparklines) {
      if (!copied.includes(sparkline)) {
        inside.push(removal(sparkline.element));
        continue;
      }
      follow(sparkline.formula);
      const { at } = sparkline;
      inside.push(
        fillSlot(
          sparkline.cell.slot,
          formatRange({
            top: at.top + dRow,
            bottom: at.bottom + dRow,
            left: at.left + dCol,
            right: at.right + dCol,
          }),
        ),
      );
    }
    const start = node.open.start;
    edits.push({
      start: node.close.end,
      end: node.close.end,
      text: splice(
        markup.slice(start, node.close.end),
        inside.map((edit) => ({
          ...edit,
          start: edit.start - start,
          end: edit.end - start,
        })),
      ),
    });
  }
  return splice(markup, edits);
}

/** The ids Excel gives the element itself, which a copy may not share. */
function revisionIds({ node, bindings }: Located): string[] {
  return node.attributes
    .map(({ name }) => name)
    .filter(
      (name) =>
        name.endsWith(':uid') &&
        isRevisionNamespace(bindings.get(name.slice(0, -':uid'.length))),
    );
}
