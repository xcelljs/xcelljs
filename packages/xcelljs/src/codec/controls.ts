import type { AxisEdit } from '../model/shift';
import type { TagSpan } from '../xml';
import type { OutlineNode } from './outline';

import { WriteError } from '../util/errors';
import { type Edit, splice } from '../xml';
import { getAttribute } from './attributes';
import { textOf } from './fragment';
import { type Located, children, enter, localIn, withoutNumber } from './names';
import { NS_MAIN } from './namespace';
import { outline } from './outline';
import { editTag } from './tag';
import { movedAnchorCells } from './vml';

const MAX_DEPTH = Number.MAX_SAFE_INTEGER;

/** Markup compatibility, which Excel wraps a sheet's form controls in. */
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** Where a control's anchor writes the cells it is drawn over. */
const NS_XDR =
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

export const CTRLPROP_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp';
export const CTRLPROP_CONTENT_TYPE =
  'application/vnd.ms-excel.controlproperties+xml';

const NS_CONTROL =
  'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';

/**
 * The properties naming cells (`fmlaLink="$C$3"`), which a copy rewrites so
 * they name the copy where they named the sheet, as Excel does.
 */
const FORMULAS = ['fmlaLink', 'fmlaRange', 'fmlaTxbx', 'fmlaGroup'];

/** A form control part a sheet relates to, as found in the package. */
export interface ControlSource {
  readonly relationshipId: string;
  readonly partName: string;
  readonly text: string;
}

/** Every element of a parsed slice, depth first. */
function* walk(element: Located): Generator<Located> {
  yield element;
  for (const child of children(element)) yield* walk(child);
}

/**
 * Why a form control's properties cannot be copied with its sheet, or
 * `undefined`: a part that cannot be read, and one that is not the
 * `<formControlPr>` xcelljs models (an ActiveX control's, say).
 */
export function controlPropertiesRefusal(text: string): string | undefined {
  let root: Located;
  try {
    root = enter(new Map(), outline(text, 0));
  } catch {
    return 'a form control part of it cannot be read';
  }
  if (localIn(root, NS_CONTROL) !== 'formControlPr')
    return 'a form control of it is of a kind xcelljs does not model';
  return undefined;
}

/**
 * A form control's properties with the ones naming cells rewritten by
 * `rewrite` (see {@link FORMULAS}), for a copy of its sheet or an edit of
 * the cells they name. Check with {@link controlPropertiesRefusal} first.
 */
export function controlPropertiesWith(
  text: string,
  rewrite: (formula: string) => string,
): string {
  const { node } = enter(new Map(), outline(text, 0));
  const values: [string, string][] = [];
  for (const name of FORMULAS) {
    const value = getAttribute(node.attributes, name);
    if (value === undefined) continue;
    const written = rewrite(value);
    if (written !== value) values.push([name, written]);
  }
  if (values.length === 0) return text;
  const { open } = node;
  return (
    text.slice(0, open.start) +
    editTag(text.slice(open.start, open.end), values) +
    text.slice(open.end)
  );
}

/**
 * The cells a `<control>` is drawn over, as its `<anchor>` writes them
 * (`<from>`/`<to>` with `<xdr:col>` and `<xdr:row>`, counted from 0).
 */
function anchorCells(control: Located): OutlineNode[] | undefined {
  const anchor = children(control).find(
    (child) => localIn(child, NS_MAIN) === 'controlPr',
  );
  const corners =
    anchor &&
    children(anchor).find((child) => localIn(child, NS_MAIN) === 'anchor');
  if (!corners) return undefined;
  const cells: OutlineNode[] = [];
  for (const corner of children(corners)) {
    const local = localIn(corner, NS_MAIN);
    if (local !== 'from' && local !== 'to') return undefined;
    for (const part of children(corner)) {
      const name = localIn(part, NS_XDR);
      if (name === 'col' || name === 'row') cells.push(part.node);
    }
  }
  // `from` and `to`, each a column and a row.
  return cells.length === 4 ? cells : undefined;
}

/**
 * Whether the markup is the sheet's form controls and nothing else: a
 * `<controls>` element, or the markup compatibility wrapper Excel writes
 * it in (`mc:AlternateContent`), holding nothing xcelljs does not model.
 */
export function holdsControls(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): boolean {
  let root: Located;
  try {
    root = enter(new Map(bindings), outline(markup, MAX_DEPTH));
  } catch {
    return false;
  }
  let found = false;
  const reads = (element: Located): boolean => {
    if (localIn(element, NS_MAIN) === 'controls') {
      found = true;
      return true;
    }
    // Only markup compatibility's own wrappers hold the choices.
    if (localIn(element, NS_MC) === undefined) return false;
    return children(element).every(reads);
  };
  return reads(root) && found;
}

/**
 * Why the form controls of a `<controls>` section cannot follow an edit,
 * or `undefined`: one whose `<anchor>` xcelljs cannot read would be left
 * where it was written while its cells moved.
 */
export function controlAnchorsRefusal(
  section: string,
  bindings: ReadonlyMap<string, string>,
  edit: AxisEdit,
): string | undefined {
  const root = enter(new Map(bindings), outline(section, MAX_DEPTH));
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'control') continue;
    const name = getAttribute(element.node.attributes, 'name') ?? '';
    const what = `the form control ${JSON.stringify(name)} of it`;
    const cells = anchorCells(element);
    if (!cells) return `${what} has no anchor xcelljs can read`;
    const anchor = anchorOf(section, cells);
    if (!anchor) return `${what} has no anchor xcelljs can read`;
    if (!movedAnchorCells(anchor, edit))
      return `it would push ${what} off the sheet`;
  }
  return undefined;
}

/**
 * The edits moving a `<controls>` section's controls with their cells.
 * `section` is the markup of the element, which starts at `offset` in the
 * sheet's text. Check with {@link controlAnchorsRefusal} first.
 */
export function controlAnchorEdits(
  section: string,
  offset: number,
  bindings: ReadonlyMap<string, string>,
  edit: AxisEdit,
): Edit[] {
  const edits: Edit[] = [];
  const root = enter(new Map(bindings), outline(section, MAX_DEPTH));
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'control') continue;
    const cells = anchorCells(element)!;
    const anchor = anchorOf(section, cells)!;
    const moved = movedAnchorCells(anchor, edit)!;
    cells.forEach((node, i) => {
      if (moved[ORDER[i]!] === anchor[ORDER[i]!]) return;
      edits.push({
        start: offset + node.open.end,
        end: offset + node.close.start,
        text: String(moved[ORDER[i]!]),
      });
    });
  }
  return edits;
}

/** Where each `<from>`/`<to>` cell sits in an `<x:Anchor>`'s eight numbers. */
const ORDER = [0, 2, 4, 6];

/** The anchor of a control as eight numbers, read as an `<x:Anchor>` is. */
function anchorOf(
  section: string,
  cells: readonly OutlineNode[],
): number[] | undefined {
  const anchor = [0, 0, 0, 0, 0, 0, 0, 0];
  for (const [i, node] of cells.entries()) {
    const value = Number(textOf(section, node).trim());
    if (!Number.isInteger(value) || value < 0) return undefined;
    anchor[ORDER[i]!] = value;
  }
  return anchor;
}

/** One `<control>` with the child of `<controls>` that holds it. */
interface Entry {
  readonly holder: Located;
  readonly control: Located;
}

/** The `<controls>` element of a section and the controls written in it. */
function entries(
  section: string,
  bindings: ReadonlyMap<string, string>,
): { element: Located | undefined; items: Entry[] } {
  const root = enter(new Map(bindings), outline(section, MAX_DEPTH));
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'controls') continue;
    const items: Entry[] = [];
    for (const holder of children(element)) {
      const control = [...walk(holder)].find(
        (child) => localIn(child, NS_MAIN) === 'control',
      );
      if (control) items.push({ holder, control });
    }
    return { element, items };
  }
  return { element: undefined, items: [] };
}

/** A form control Insert Copied Cells puts on the copies, as Excel does. */
export interface CopiedControl {
  /** The VML shape it names now. */
  readonly shapeId: number;
  /** Its name, which the copy keeps as Excel's copy keeps a renamed one. */
  readonly name: string;
  /** The relationship naming its properties part, if it has one. */
  readonly relationshipId: string | undefined;
  /** The cells it is drawn over now, as an `<x:Anchor>` writes them. */
  readonly anchor: readonly number[];
}

/**
 * Why the controls of a section cannot be copied as they are written, or
 * `undefined`: Excel writes each in a wrapper of its own, and a wrapper
 * holding two would be copied with both, the second naming the shape and
 * the properties part of the original.
 */
export function controlHoldersRefusal(
  section: string,
  bindings: ReadonlyMap<string, string>,
): string | undefined {
  const root = enter(new Map(bindings), outline(section, MAX_DEPTH));
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'controls') continue;
    for (const holder of children(element)) {
      const held = [...walk(holder)].filter(
        (child) => localIn(child, NS_MAIN) === 'control',
      );
      if (held.length > 1)
        return 'two of its form controls are written in one element, which copying cannot carry yet';
    }
  }
  return undefined;
}

/**
 * The controls of a section drawn over any of rows or columns `first` to
 * `last`, where they are drawn now: Excel copies each whole, keeping the
 * cells it spans, onto the copies.
 */
export function controlsCopied(
  section: string,
  bindings: ReadonlyMap<string, string>,
  axis: AxisEdit['axis'],
  first: number,
  last: number,
): CopiedControl[] {
  const copied: CopiedControl[] = [];
  for (const { control } of entries(section, bindings).items) {
    const cells = anchorCells(control);
    const anchor = cells && anchorOf(section, cells);
    if (!anchor) continue;
    const [i, j] = axis === 'col' ? [0, 4] : [2, 6];
    if (anchor[i]! + 1 > last || anchor[j]! + 1 < first) continue;
    const { attributes } = control.node;
    copied.push({
      shapeId: Number(getAttribute(attributes, 'shapeId')),
      name: getAttribute(attributes, 'name') ?? '',
      relationshipId: relationshipOf(control)?.value,
      anchor,
    });
  }
  return copied;
}

/** The attribute naming a control's properties part, whatever prefix spells it. */
function relationshipOf(
  control: Located,
): { name: string; value: string } | undefined {
  for (const { name, value } of control.node.attributes) {
    const colon = name.indexOf(':');
    if (
      colon !== -1 &&
      name.slice(colon + 1) === 'id' &&
      control.bindings.get(name.slice(0, colon)) === NS_RELATIONSHIPS
    )
      return { name, value };
  }
  return undefined;
}

const NS_RELATIONSHIPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * The section with a copy of each control of `copies` written after the
 * others, `d` rows or columns on: the markup as it stands, with the shape
 * and properties part the copy has of its own. Keyed by the shape id each
 * control names now (see {@link controlsCopied}).
 */
export function withControlCopies(
  section: string,
  bindings: ReadonlyMap<string, string>,
  axis: AxisEdit['axis'],
  d: number,
  copies: ReadonlyMap<
    number,
    { shapeId: number; relationshipId: string; name: string }
  >,
): string {
  const { element, items } = entries(section, bindings);
  if (!element) return section;
  let markup = '';
  for (const { holder, control } of items) {
    const was = Number(getAttribute(control.node.attributes, 'shapeId'));
    const copy = copies.get(was);
    if (!copy) continue;
    const base = holder.node.open.start;
    const { open } = control.node;
    const edits: Edit[] = [
      {
        start: open.start - base,
        end: open.end - base,
        text: named(
          section.slice(open.start, open.end),
          control,
          copy.shapeId,
          copy.relationshipId,
          copy.name,
        ),
      },
    ];
    const cells = anchorCells(control)!;
    const anchor = anchorOf(section, cells)!;
    const moved = axis === 'col' ? [0, 2] : [1, 3];
    for (const i of moved)
      edits.push({
        start: cells[i]!.open.end - base,
        end: cells[i]!.close.start - base,
        text: String(anchor[ORDER[i]!]! + d),
      });
    markup += splice(section.slice(base, holder.node.close.end), edits);
  }
  if (markup === '') return section;
  const at = element.node.close.start;
  return section.slice(0, at) + markup + section.slice(at);
}

/**
 * The number Excel gives the next form control of a sheet: one past the
 * highest its controls' names end in.
 */
export function nextControlNumber(
  section: string,
  bindings: ReadonlyMap<string, string>,
): number {
  let highest = 0;
  for (const { control } of entries(section, bindings).items) {
    const name = getAttribute(control.node.attributes, 'name') ?? '';
    highest = Math.max(highest, Number(name.slice(withoutNumber(name).length)));
  }
  return highest + 1;
}

/** A `<control>` start tag naming the copy's own shape and properties part. */
function named(
  tag: string,
  control: Located,
  shapeId: number,
  relationshipId: string,
  name: string,
): string {
  const values: [string, string][] = [['shapeId', String(shapeId)]];
  if (getAttribute(control.node.attributes, 'name') !== undefined)
    values.push(['name', name]);
  const id = relationshipOf(control);
  if (id) values.push([id.name, relationshipId]);
  return editTag(tag, values);
}

/**
 * The edits numbering a `<controls>` section's shapes afresh for a copy of
 * the sheet: every `<control shapeId>` takes the number `shapeIds` gives
 * its shape (see {@link VmlDrawing.copiedText}), so it still names the
 * copy's own VML shape. `section` is the markup of the element, which
 * starts at `offset` in the sheet's text, with `bindings` the namespaces in
 * effect around it. A control whose shape the copy has not got is refused.
 */
export function controlEdits(
  section: string,
  offset: number,
  bindings: ReadonlyMap<string, string>,
  shapeIds: ReadonlyMap<number, number>,
): Edit[] {
  const edits: Edit[] = [];
  const root = enter(new Map(bindings), outline(section, MAX_DEPTH));
  for (const element of walk(root)) {
    if (localIn(element, NS_MAIN) !== 'control') continue;
    const { node } = element;
    const written = getAttribute(node.attributes, 'shapeId');
    const id = Number(written);
    const to = Number.isInteger(id) ? shapeIds.get(id) : undefined;
    if (to === undefined)
      throw new WriteError(
        `a form control of it names shape ${JSON.stringify(written ?? '')}, which its VML drawing has not got`,
      );
    const open: TagSpan = node.open;
    edits.push({
      start: offset + open.start,
      end: offset + open.end,
      text: editTag(section.slice(open.start, open.end), [
        ['shapeId', String(to)],
      ]),
    });
  }
  return edits;
}
