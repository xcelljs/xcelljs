import type { AxisEdit } from '../model/shift';
import type { OutlineNode } from './outline';

import { formatAddress } from '../model/address';
import { shiftIndex } from '../model/shift';
import { pushAll } from '../util/arrays';
import { WriteError } from '../util/errors';
import { escapeAttribute, escapeText } from '../xml';
import { type Edit, splice } from '../xml';
import { getAttribute } from './attributes';
import { textOf } from './fragment';
import {
  type Located,
  children,
  decodeNumericReferences,
  enter,
  localIn,
} from './names';
import { NS_RELATIONSHIPS, NS_RELATIONSHIPS_STRICT } from './namespace';
import { outline } from './outline';
import { fillSlot, slotOf } from './ranges';
import { editTag, opened } from './tag';

export const VML_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
export const VML_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.vmlDrawing';

const NS_V = 'urn:schemas-microsoft-com:vml';
const NS_O = 'urn:schemas-microsoft-com:office:office';
const NS_X = 'urn:schemas-microsoft-com:office:excel';

/** Shape ids come in blocks of 1024; a drawing claims its blocks in `<o:idmap data>`. */
const BLOCK = 1024;
const LAST_ROW = 1_048_576;
const LAST_COL = 16_384;

/**
 * The shape-id blocks a VML part uses, read leniently from its text (VML
 * written by other tools need not be well-formed): the `<o:idmap data>`
 * lists and every `_x0000_sN` shape id.
 */
export function vmlBlocks(text: string): number[] {
  text = decodeNumericReferences(text);
  const blocks = new Set<number>();
  for (const match of text.matchAll(/\bdata\s*=\s*["']([^"']*)["']/g))
    for (const item of match[1]!.split(','))
      if (/^\s*\d+\s*$/.test(item)) blocks.add(Number(item));
  for (const match of text.matchAll(/_x0000_s(\d+)/g))
    blocks.add(Math.floor(Number(match[1]) / BLOCK));
  return [...blocks];
}

/**
 * A note's box, as the VML drawing holds it. The two `WithCells` flags
 * are written `<x:MoveWithCells/>` and `<x:SizeWithCells/>`, whose sense
 * **Excel reverses** — "Excel reverses the meaning of the values true
 * and false" for both (MS-OI29500 2.1.1881 and 2.1.1886) — so a shape
 * written with neither moves and sizes with its cells, which is what
 * these say.
 */
export interface NoteBox {
  readonly movesWithCells: boolean;
  readonly sizesWithCells: boolean;
  /**
   * `<v:textbox inset>`, as the file writes it: up to four lengths
   * (left, top, right, bottom), `undefined` where the shape says none.
   */
  readonly inset: string | undefined;
  /** `<v:shape o:insetmode>`: `auto` for Excel's own spacing. */
  readonly insetMode: string | undefined;
  /** `<x:Locked>` and `<x:LockText>`; `undefined` where neither is written. */
  readonly locked: boolean | undefined;
  readonly lockText: boolean | undefined;
}

/** A note's box as it is set: what is left out is left as it stands. */
export type NoteBoxInput = {
  readonly [K in keyof NoteBox]?: NoteBox[K] | undefined;
};

/** What a box says beyond a shape xcelljs writes itself. */
export const PLAIN_BOX: NoteBox = {
  movesWithCells: false,
  sizesWithCells: false,
  inset: undefined,
  insetMode: 'auto',
  locked: undefined,
  lockText: undefined,
};

/**
 * Whether two boxes say the same thing, so a box put back as it was
 * leaves the part alone.
 */
export function sameBox(a: NoteBox, b: NoteBox): boolean {
  return (
    a.movesWithCells === b.movesWithCells &&
    a.sizesWithCells === b.sizesWithCells &&
    a.inset === b.inset &&
    a.insetMode === b.insetMode &&
    a.locked === b.locked &&
    a.lockText === b.lockText
  );
}

/**
 * The order Excel writes a note's `<x:ClientData>` children in, as far as
 * xcelljs writes them. A new child goes before the first one that comes
 * after it here.
 */
const CLIENT_DATA_ORDER = [
  'MoveWithCells',
  'SizeWithCells',
  'Anchor',
  'Locked',
  'AutoFill',
  'LockText',
  'Row',
  'Column',
  // Last, which is where xcelljs has always put a `<x:Visible>` it adds
  // to a shape read from a file; Excel opens those without repair.
  'Visible',
];

interface NoteShape {
  readonly row: number;
  readonly col: number;
  /** The `<v:shape>` element. */
  readonly node: OutlineNode;
  /** `<x:Row>`, `<x:Column>` and `<x:Anchor>` (with its numbers, if they read). */
  readonly rowElement: OutlineNode;
  readonly columnElement: OutlineNode;
  readonly anchorElement: OutlineNode | undefined;
  readonly anchor: readonly number[] | undefined;
  /** `<x:ClientData>` and its `<x:Visible>`, if any. */
  readonly clientData: OutlineNode;
  readonly visibleElement: OutlineNode | undefined;
  readonly visible: boolean;
  /** Whether `<x:Row>`, `<x:Column>` or `<x:Anchor>` holds markup (elements, comments) besides its text. */
  readonly marked: boolean;
  /** The name of its `o:spid` attribute (a second shape id), if any. */
  readonly spid: string | undefined;
  /** What its box says, and the elements and prefixes to write it with. */
  readonly box: NoteBox;
  readonly textbox: OutlineNode | undefined;
  readonly moveElement: OutlineNode | undefined;
  readonly sizeElement: OutlineNode | undefined;
  readonly lockedElement: OutlineNode | undefined;
  readonly lockTextElement: OutlineNode | undefined;
  /**
   * The name to write `insetmode` with: the one the shape already
   * spells it with, else Office's prefix and `insetmode`, and
   * `undefined` where the shape binds no prefix for Office.
   */
  readonly insetModeName: string | undefined;
}

/**
 * The kinds of `<x:ClientData ObjectType>` that are form controls xcelljs
 * carries with a sheet copy. Anything else (an embedded object, a picture,
 * a dialog) stays a shape it does not model.
 */
const CONTROL_TYPES = new Set([
  'Button',
  'Checkbox',
  'Drop',
  'Edit',
  'GBox',
  'Label',
  'List',
  'Radio',
  'Scroll',
  'Spin',
]);

interface ControlShape {
  /** The shape element (`<v:shape>`, `<v:rect>`, …). */
  readonly node: OutlineNode;
  /** Its shape-id number (`_x0000_s1025` gives 1025). */
  readonly id: number;
  /** The attributes that hold it (`id`, `o:spid`). */
  readonly ids: readonly string[];
  /** `<x:FmlaLink>` and the like, which name cells. */
  readonly formulas: readonly OutlineNode[];
  /** `<x:Anchor>`, the cells it is drawn over, if xcelljs can read it. */
  readonly anchorElement: OutlineNode | undefined;
  readonly anchor: readonly number[] | undefined;
  /** Whether its `<x:Anchor>` holds markup besides its text. */
  readonly marked: boolean;
}

/**
 * An `<x:Anchor>` (`fromCol, fromColOff, fromRow, fromRowOff, toCol,
 * toColOff, toRow, toRowOff`, cells counted from 0) moved by an edit, or
 * `undefined` when the edit would push it off the sheet. A form control
 * moves with the cell it starts on and keeps the cells it spans, and an
 * edit taking that cell leaves it where the cell was, as Excel leaves it;
 * the offsets stay as they were written (Excel works them out again from
 * the control's size on screen, which xcelljs does not model).
 */
export function movedAnchorCells(
  anchor: readonly number[],
  edit: AxisEdit,
): readonly number[] | undefined {
  const [i, j] = edit.axis === 'col' ? [0, 4] : [2, 6];
  const last = (edit.axis === 'col' ? LAST_COL : LAST_ROW) - 1;
  const from = anchor[i]!;
  const span = anchor[j]! - from;
  // A cell the edit deletes leaves the control where that cell was.
  const moved = shiftIndex(from + 1, edit) ?? (edit.count < 0 ? edit.at : 0);
  if (moved === 0 || moved - 1 + span > last) return undefined;
  const out = [...anchor];
  out[i] = moved - 1;
  out[j] = moved - 1 + span;
  return out;
}

interface AddedShape {
  readonly row: number;
  readonly col: number;
  readonly id: number;
  visible: boolean;
  box: NoteBox;
  /** The box once moved; Excel's place for the cell until then. */
  readonly anchor?: readonly number[];
  /**
   * Where the box was first placed, which its `style` keeps saying once
   * moved, as for shapes read from the file (Excel places it by the anchor).
   */
  readonly placed?: readonly number[];
}

const key = (row: number, col: number) => row * LAST_COL + col;

/**
 * A shape's `o:insetmode`: the name it is written with, however the
 * shape spells Office's prefix, and what it says. Where the shape does
 * not write it, the name one would be written with — a default
 * namespace is no help, since an unprefixed attribute is in none.
 */
function insetModeOf(shape: Located): {
  name: string | undefined;
  value: string | undefined;
} {
  for (const { name, value } of shape.node.attributes) {
    const colon = name.indexOf(':');
    if (
      colon > 0 &&
      name.slice(colon + 1) === 'insetmode' &&
      shape.bindings.get(name.slice(0, colon)) === NS_O
    )
      return { name, value };
  }
  for (const [prefix, bound] of shape.bindings)
    if (bound === NS_O && prefix !== '')
      return { name: `${prefix}:insetmode`, value: undefined };
  return { name: undefined, value: undefined };
}

/**
 * A sheet's legacy (VML) drawing, as far as notes go: the shape of each
 * note (`<x:ClientData ObjectType="Note">`, tied to its cell by `x:Row` and
 * `x:Column`). Everything else in the part (form controls, other shapes) is
 * copied byte for byte, and so are notes left alone. Elements are found by
 * namespace, since tools spell the prefixes differently. A part that is
 * not well-formed is kept but cannot be edited.
 */
export class VmlDrawing {
  private readonly shapes = new Map<number, NoteShape>();
  private readonly added = new Map<number, AddedShape>();
  private readonly removed = new Set<NoteShape>();
  private readonly visibility = new Map<NoteShape, boolean>();
  /** The box of each note shape read from the file, once changed. */
  private readonly boxes = new Map<NoteShape, NoteBox>();
  /** Where note shapes read from the file now are: cell and box anchor. */
  private readonly moves = new Map<
    NoteShape,
    { row: number; col: number; anchor: readonly number[] | undefined }
  >();
  private root: Located | undefined;
  private blocks: number[] = [];
  private idmap: Located | undefined;
  private readonly usedIds = new Set<number>();
  private hasNoteType = false;
  /** Form control shapes, in file order (see {@link CONTROL_TYPES}). */
  private readonly controls: ControlShape[] = [];
  /** Where a form control's `<x:Anchor>` and formulas are now, once moved. */
  private readonly controlAnchors = new Map<OutlineNode, readonly number[]>();
  private readonly controlFormulas = new Map<OutlineNode, string>();
  /** Root children that are neither layout, shape types, notes nor controls. */
  private others = 0;
  /** Note shapes on a cell another note shape already has. */
  private duplicates = 0;
  private modified = false;
  /** Copies of read note shapes, written after every other shape. */
  private readonly clones: string[] = [];
  /** The `z-index` the last copy took. */
  private topZ: number | undefined;
  /** Where {@link allocateId} goes on: a block (in id order) and an offset in it. */
  private order: number[] | undefined;
  private cursor = 0;
  private offset = 1;

  private constructor(private readonly text: string) {}

  /** Reads a VML part; a part that is not well-formed is kept read-only. */
  static parse(text: string): VmlDrawing {
    const drawing = new VmlDrawing(text);
    // Text in another encoding was decoded as UTF-8 and cannot be written back.
    const declared = /^\s*<\?xml[^>]*encoding\s*=\s*["']([^"']+)/.exec(text);
    if (declared && !/^utf-?8$/i.test(declared[1]!)) return drawing;
    let root: OutlineNode;
    try {
      root = outline(text, 3);
    } catch {
      return drawing;
    }
    drawing.read(root);
    return drawing;
  }

  /**
   * The drawing read again from its text with the changes made, so that
   * every note shape in it (added ones too) is a read one.
   */
  reread(): VmlDrawing {
    const drawing = VmlDrawing.parse(this.serialize());
    drawing.modified = this.modified;
    return drawing;
  }

  /** A new drawing claiming shape-id block `block`, as Excel writes one. */
  static create(block: number): VmlDrawing {
    return VmlDrawing.parse(
      `<xml xmlns:v="${NS_V}" xmlns:o="${NS_O}" xmlns:x="${NS_X}">` +
        `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>` +
        `${SHAPE_TYPE}</xml>`,
    );
  }

  private read(node: OutlineNode): void {
    // A self-closing root has nowhere to put shapes; keep it read-only.
    if (node.open === node.close) return;
    const root = enter(new Map(), node);
    this.root = root;
    // Every shape id in use, nested ones (in groups) included.
    for (const match of decodeNumericReferences(this.text).matchAll(
      /_x0000_s(\d+)/g,
    ))
      this.usedIds.add(Number(match[1]));
    for (const child of children(root)) {
      if (localIn(child, NS_O) === 'shapelayout') {
        for (const map of children(child))
          if (localIn(map, NS_O) === 'idmap') {
            this.idmap = map;
            for (const item of (
              getAttribute(map.node.attributes, 'data') ?? ''
            ).split(','))
              if (/^\s*\d+\s*$/.test(item)) this.blocks.push(Number(item));
          }
        continue;
      }
      if (localIn(child, NS_V) === 'shapetype') {
        if (getAttribute(child.node.attributes, 'id') === '_x0000_t202')
          this.hasNoteType = true;
        continue;
      }
      const shape =
        localIn(child, NS_V) === 'shape' ? this.noteShape(child) : undefined;
      if (shape) {
        if (this.shapes.has(key(shape.row, shape.col))) this.duplicates++;
        this.shapes.set(key(shape.row, shape.col), shape);
        continue;
      }
      const control = this.controlShape(child);
      if (control) this.controls.push(control);
      else this.others++;
    }
  }

  /**
   * A root child read as a form control: a shape whose `<x:ClientData>`
   * names a control kind and that holds one shape id of its own, in `id`
   * or `o:spid`. A group, a shape holding a shape id in an attribute
   * xcelljs does not model, and one whose elements hold further ids are
   * none, so they stay refused.
   */
  private controlShape(shape: Located): ControlShape | undefined {
    const data = children(shape).find(
      (child) => localIn(child, NS_X) === 'ClientData',
    );
    const type = data && getAttribute(data.node.attributes, 'ObjectType');
    if (!type || !CONTROL_TYPES.has(type)) return undefined;
    // A group holds shapes of its own, which the copy would not renumber.
    if (localIn(shape, NS_V) === 'group') return undefined;
    const ids: string[] = [];
    const numbers = new Set<number>();
    for (const { name, value } of shape.node.attributes) {
      const match = /^_x0000_s(\d+)$/.exec(decodeNumericReferences(value));
      if (!match) continue;
      // Only the attributes that are shape ids are rewritten; another
      // holding one is a shape xcelljs does not model.
      if (!isShapeId(shape, name)) return undefined;
      ids.push(name);
      numbers.add(Number(match[1]));
    }
    if (numbers.size !== 1) return undefined;
    const { node } = shape;
    // An element inside it holding a shape id (a nested shape) would keep
    // the id of the sheet it was copied from.
    if (children(shape).some(holdsShapeId)) return undefined;
    const anchorElement = children(data!).find(
      (item) => localIn(item, NS_X) === 'Anchor',
    )?.node;
    const read =
      anchorElement &&
      this.content(anchorElement)
        .split(',')
        .map((n) => Number(n.trim()));
    return {
      node,
      id: [...numbers][0]!,
      ids,
      formulas: children(data!)
        .filter((item) => (localIn(item, NS_X) ?? '').startsWith('Fmla'))
        .map((item) => item.node),
      anchorElement,
      anchor:
        read?.length === 8 && read.every((n) => Number.isInteger(n) && n >= 0)
          ? read
          : undefined,
      marked:
        anchorElement !== undefined &&
        /<(?!!\[CDATA\[)/.test(
          this.text.slice(anchorElement.open.end, anchorElement.close.start),
        ),
    };
  }

  private noteShape(shape: Located): NoteShape | undefined {
    const textbox = children(shape).find(
      (child) => localIn(child, NS_V) === 'textbox',
    )?.node;
    for (const data of children(shape)) {
      if (localIn(data, NS_X) !== 'ClientData') continue;
      if (getAttribute(data.node.attributes, 'ObjectType') !== 'Note')
        return undefined;
      let row: number | undefined;
      let col: number | undefined;
      let rowElement: OutlineNode | undefined;
      let columnElement: OutlineNode | undefined;
      let anchorElement: OutlineNode | undefined;
      let visibleElement: OutlineNode | undefined;
      let moveElement: OutlineNode | undefined;
      let sizeElement: OutlineNode | undefined;
      let lockedElement: OutlineNode | undefined;
      let lockTextElement: OutlineNode | undefined;
      for (const item of children(data)) {
        const local = localIn(item, NS_X);
        const value = this.content(item.node) || 'NaN';
        if (local === 'Row') {
          row = Number(value);
          rowElement = item.node;
        } else if (local === 'Column') {
          col = Number(value);
          columnElement = item.node;
        } else if (local === 'Anchor') anchorElement = item.node;
        else if (local === 'Visible') visibleElement = item.node;
        else if (local === 'MoveWithCells') moveElement = item.node;
        else if (local === 'SizeWithCells') sizeElement = item.node;
        else if (local === 'Locked') lockedElement = item.node;
        else if (local === 'LockText') lockTextElement = item.node;
      }
      if (!isIndex(row, LAST_ROW) || !isIndex(col, LAST_COL)) return undefined;
      const anchor =
        anchorElement &&
        this.content(anchorElement)
          .split(',')
          .map((n) => Number(n.trim()));
      const insetMode = insetModeOf(shape);
      const marked = [rowElement!, columnElement!, anchorElement].some(
        (node) =>
          node &&
          /<(?!!\[CDATA\[)/.test(
            this.text.slice(node.open.end, node.close.start),
          ),
      );
      return {
        row: row + 1,
        col: col + 1,
        node: shape.node,
        marked,
        spid: shape.node.attributes.find(({ name }) => {
          const colon = name.indexOf(':');
          return (
            colon !== -1 &&
            name.slice(colon + 1) === 'spid' &&
            shape.bindings.get(name.slice(0, colon)) === NS_O
          );
        })?.name,
        rowElement: rowElement!,
        columnElement: columnElement!,
        anchorElement,
        anchor:
          anchor?.length === 8 && anchor.every((n) => Number.isInteger(n))
            ? anchor
            : undefined,
        clientData: data.node,
        visibleElement,
        visible: visibleElement !== undefined,
        textbox,
        moveElement,
        sizeElement,
        lockedElement,
        lockTextElement,
        insetModeName: insetMode.name,
        box: {
          // Excel reverses the sense of the two flags, so a shape that
          // writes neither moves and sizes with its cells.
          movesWithCells: !this.flagSet(moveElement),
          sizesWithCells: !this.flagSet(sizeElement),
          inset: textbox && getAttribute(textbox.attributes, 'inset'),
          insetMode: insetMode.value,
          locked: this.flagOf(lockedElement),
          lockText: this.flagOf(lockTextElement),
        },
      };
    }
    return undefined;
  }

  /**
   * What a `ST_TrueFalseBlank` element says, or `undefined` where it is
   * not written. An element written empty says true, which is how Excel
   * writes `<x:Visible/>` and the two `WithCells` flags.
   */
  private flagOf(node: OutlineNode | undefined): boolean | undefined {
    if (node === undefined) return undefined;
    const said = this.content(node).toLowerCase();
    return said !== 'f' && said !== 'false' && said !== '0';
  }

  /** Whether a flag element is written and says true. */
  private flagSet(node: OutlineNode | undefined): boolean {
    return this.flagOf(node) === true;
  }

  /** An element's text, references decoded (`&#48;` is `0`). */
  private content(node: OutlineNode): string {
    return textOf(this.text, node).trim();
  }

  /** Whether notes can be added, removed or shown here. */
  get editable(): boolean {
    return this.root !== undefined;
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Whether the note at a cell is shown; `undefined` when it has no shape. */
  visible(row: number, col: number): boolean | undefined {
    const k = key(row, col);
    const added = this.added.get(k);
    if (added) return added.visible;
    const shape = this.shapes.get(k);
    if (!shape) return undefined;
    return this.visibility.get(shape) ?? shape.visible;
  }

  /** The box of the cell's note, or `undefined` when it has no shape. */
  box(row: number, col: number): NoteBox | undefined {
    const k = key(row, col);
    const added = this.added.get(k);
    if (added) return added.box;
    const shape = this.shapes.get(k);
    if (!shape) return undefined;
    return this.boxes.get(shape) ?? shape.box;
  }

  /**
   * Gives the cell's note a shape, or shows or hides the one it has and
   * shapes its box. `allocateBlock` claims a new shape-id block when the
   * drawing's are full.
   */
  set(
    row: number,
    col: number,
    visible: boolean,
    box: NoteBox,
    allocateBlock: () => number,
  ): void {
    const k = key(row, col);
    const added = this.added.get(k);
    if (added) {
      if (added.visible !== visible || !sameBox(added.box, box))
        this.modified = true;
      added.visible = visible;
      added.box = box;
      return;
    }
    const shape = this.shapes.get(k);
    if (shape) {
      if (!sameBox(this.boxes.get(shape) ?? shape.box, box)) {
        this.checkBox(shape, box);
        // A box put back as the file wrote it is no change at all.
        if (sameBox(shape.box, box)) this.boxes.delete(shape);
        else this.boxes.set(shape, box);
        this.modified = true;
      }
      if ((this.visibility.get(shape) ?? shape.visible) === visible) return;
      if (visible === shape.visible) this.visibility.delete(shape);
      else this.visibility.set(shape, visible);
      this.modified = true;
      return;
    }
    this.added.set(k, {
      row,
      col,
      id: this.allocateId(allocateBlock),
      visible,
      box,
    });
    this.modified = true;
  }

  /**
   * Refuses a box the cell's shape cannot be given, before anything is
   * changed. A cell with no shape of its own gets a new one, which is
   * written whole and takes any box.
   */
  checkBoxFor(row: number, col: number, box: NoteBox): void {
    const shape = this.shapes.get(key(row, col));
    if (shape && !sameBox(this.boxes.get(shape) ?? shape.box, box))
      this.checkBox(shape, box);
  }

  /**
   * Refuses a box the shape cannot be given: its inset mode lives on the
   * `<v:shape>` tag, which needs a prefix bound for Office, and its insets
   * live on a `<v:textbox>`, which a shape need not have. Said while the
   * note is being set, not left for the save.
   */
  private checkBox(shape: NoteShape, box: NoteBox): void {
    const where = formatAddress({ row: shape.row, col: shape.col });
    if (
      box.insetMode !== shape.box.insetMode &&
      shape.insetModeName === undefined
    )
      throw new WriteError(
        `the note shape on ${where} binds no prefix for Office, ` +
          'so its inset mode cannot be written',
      );
    if (box.inset !== shape.box.inset && !shape.textbox)
      throw new WriteError(
        `the note shape on ${where} has no <v:textbox>, ` +
          'so its insets cannot be written',
      );
  }

  /** Removes the shape of the cell's note, if it has one. */
  remove(row: number, col: number): void {
    const k = key(row, col);
    if (this.added.delete(k)) {
      this.modified = true;
      return;
    }
    const shape = this.shapes.get(k);
    if (!shape) return;
    this.shapes.delete(k);
    this.visibility.delete(shape);
    this.removed.add(shape);
    this.modified = true;
  }

  /**
   * Says why a row or column edit cannot move the note shapes, or
   * `undefined`: other shapes (form controls) cannot follow yet, and a part
   * that cannot be read cannot change. Nothing is changed.
   */
  checkShift(edit: AxisEdit): string | undefined {
    if (!this.root) return 'its VML drawing cannot be read';
    if (this.others > 0)
      return 'its VML drawing holds shapes xcelljs does not model, which cannot follow row or column edits yet';
    if (this.duplicates > 0)
      return 'its VML drawing holds several note shapes for one cell';
    for (const control of this.controls) {
      const what = `the form control ${control.id} of its VML drawing`;
      const anchor = this.anchorOf(control);
      if (!anchor) return `${what} has no anchor xcelljs can read`;
      if (control.marked)
        return `the anchor of ${what} holds markup that moving it would lose`;
      if (!movedAnchorCells(anchor, edit))
        return `it would push ${what} off the sheet`;
    }
    return undefined;
  }

  /**
   * Moves each form control with the cells it is drawn over (only on the
   * sheet the edit is `own`) and rewrites the cells its formulas name
   * (`<x:FmlaLink>`), `move` reading each as a formula. Check with
   * {@link checkShift} first.
   */
  shiftControls(
    edit: AxisEdit,
    move: (formula: string) => string,
    own: boolean,
  ): void {
    for (const control of this.controls) {
      if (own) {
        const from = this.anchorOf(control)!;
        const anchor = movedAnchorCells(from, edit)!;
        if (anchor.join() !== from.join()) {
          this.controlAnchors.set(control.anchorElement!, anchor);
          this.modified = true;
        }
      }
      for (const node of control.formulas) {
        const formula = this.controlFormulas.get(node) ?? this.content(node);
        const moved = move(formula);
        if (moved === formula) continue;
        this.controlFormulas.set(node, moved);
        this.modified = true;
      }
    }
  }

  /** Where a form control is drawn now: moved by an edit, or as written. */
  private anchorOf(control: ControlShape): readonly number[] | undefined {
    const moved =
      control.anchorElement && this.controlAnchors.get(control.anchorElement);
    return moved ?? control.anchor;
  }

  /**
   * Says why the shape of the note at a cell cannot be copied, or
   * `undefined`: copying rewrites its position, so markup in it would be
   * lost, and a box without a readable anchor cannot be sized.
   */
  checkCopy(row: number, col: number): string | undefined {
    const shape = this.shapes.get(key(row, col));
    if (!shape) return undefined;
    const cell = formatAddress({ row, col });
    if (shape.marked)
      return `the position of the note shape on ${cell} holds markup that copying it would lose`;
    if (!shape.anchor)
      return `the box of the note shape on ${cell} has no anchor xcelljs can read`;
    return undefined;
  }

  /**
   * Says why the drawing cannot be copied with its sheet (see
   * {@link copiedText}), or `undefined`. Nothing is changed.
   */
  checkSheetCopy(): string | undefined {
    if (!this.root) return 'its VML drawing cannot be read';
    // A picture filling a box (`o:relid`, `r:id`) is the drawing's own
    // relationship, which the copy would not have.
    if (relatesToParts(this.text))
      return 'its VML drawing relates to other parts (pictures in note boxes), which copying cannot carry yet';
    if (this.others > 0)
      return 'its VML drawing holds shapes xcelljs does not model, which copying cannot carry yet';
    if (this.duplicates > 0)
      return 'its VML drawing holds several note shapes for one cell';
    return undefined;
  }

  /**
   * The drawing's text (with the changes made) for a copy of its sheet, and
   * the number each form control shape took: the same shapes, boxes and
   * all, numbered afresh in blocks of their own (claimed with
   * `allocateBlock`), which `<o:idmap>` lists, so no two drawings of the
   * workbook share a shape id. A control's properties naming cells
   * (`<x:FmlaLink>`) are rewritten by `rename`, so they name the copy where
   * they named the sheet, as Excel does. Check with {@link checkSheetCopy}
   * first.
   */
  copiedText(
    allocateBlock: () => number,
    rename: (formula: string) => string = (formula) => formula,
  ): { text: string; shapeIds: Map<number, number> } {
    const drawing = VmlDrawing.parse(this.serialize());
    const blocks = [allocateBlock()];
    let offset = 1;
    const next = () => {
      if (offset === BLOCK) {
        blocks.push(allocateBlock());
        offset = 1;
      }
      return blocks.at(-1)! * BLOCK + offset++;
    };
    const { text } = drawing;
    const edits: Edit[] = [];
    const shapes = [...drawing.shapes.values()].sort(
      (a, b) => a.node.open.start - b.node.open.start,
    );
    for (const { node, spid } of shapes) {
      const id = `_x0000_s${next()}`;
      const attributes: [string, string][] = [['id', id]];
      if (spid) attributes.push([spid, id]);
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(text.slice(node.open.start, node.open.end), attributes),
      });
    }
    const shapeIds = new Map<number, number>();
    for (const control of drawing.controls) {
      const number = next();
      shapeIds.set(control.id, number);
      edits.push({
        start: control.node.open.start,
        end: control.node.open.end,
        text: editTag(
          text.slice(control.node.open.start, control.node.open.end),
          control.ids.map((name) => [name, `_x0000_s${number}`]),
        ),
      });
      for (const node of control.formulas) {
        if (node.open === node.close) continue;
        const formula = textOf(text, node).trim();
        const renamed = rename(formula);
        if (renamed === formula) continue;
        if (/<(?!!\[CDATA\[)/.test(text.slice(node.open.end, node.close.start)))
          throw new WriteError(
            `<${node.name}> of a form control of it holds markup, which rewriting it would lose`,
          );
        edits.push(fillSlot(slotOf(text, node, 0), renamed));
      }
    }
    const data = blocks.join(',');
    if (drawing.idmap) {
      const { node } = drawing.idmap;
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(text.slice(node.open.start, node.open.end), [
          ['data', data],
        ]),
      });
    } else {
      const at = drawing.root!.node.open.end;
      edits.push({
        start: at,
        end: at,
        text: `<o:shapelayout xmlns:o="${NS_O}" xmlns:v="${NS_V}" v:ext="edit"><o:idmap v:ext="edit" data="${data}"/></o:shapelayout>`,
      });
    }
    return { text: splice(text, edits), shapeIds };
  }

  /** The shape-id numbers of the form controls read here, in file order. */
  controlIds(): number[] {
    return this.controls.map((control) => control.id);
  }

  /**
   * The shape ids of the form controls drawn over any of rows or columns
   * `first` to `last`, where they are drawn now.
   */
  controlsOver(axis: AxisEdit['axis'], first: number, last: number): number[] {
    const [i, j] = axis === 'col' ? [0, 4] : [2, 6];
    const found: number[] = [];
    for (const control of this.controls) {
      const anchor = this.anchorOf(control);
      if (anchor && anchor[i]! + 1 <= last && anchor[j]! + 1 >= first)
        found.push(control.id);
    }
    return found;
  }

  /**
   * Copies the shape of the form control `id` `d` rows or columns on, as
   * Excel's paste does: the copy keeps its markup and the cells it spans,
   * reads what the original reads now, and takes a shape id of its own,
   * which it returns.
   */
  copyControl(
    id: number,
    axis: AxisEdit['axis'],
    d: number,
    allocateBlock: () => number,
    taken: ReadonlySet<number>,
  ): number {
    const control = this.controls.find((one) => one.id === id)!;
    const { node } = control;
    const start = node.open.start;
    // The sheet's drawing names the copy by this number too, and Excel
    // reads the two shapes as one by it, so one the drawing has is passed.
    let to = this.allocateId(allocateBlock);
    while (taken.has(to)) to = this.allocateId(allocateBlock);
    const at = (element: OutlineNode, text: string): Edit => ({
      start: element.open.end - start,
      end: element.close.start - start,
      text,
    });
    const anchor = [...this.anchorOf(control)!];
    const [i, j] = axis === 'col' ? [0, 4] : [2, 6];
    anchor[i]! += d;
    anchor[j]! += d;
    const edits: Edit[] = [
      {
        start: 0,
        end: node.open.end - start,
        text: editTag(
          this.text.slice(start, node.open.end),
          control.ids.map((name) => [name, `_x0000_s${to}`] as const),
        ),
      },
      at(control.anchorElement!, anchor.join(', ')),
    ];
    this.clones.push(splice(this.text.slice(start, node.close.end), edits));
    this.modified = true;
    return to;
  }

  /**
   * Copies the shape of the note at `from` to cell `to`, which has none,
   * as Excel's paste does: the box keeps its size and sits where Excel puts
   * a new note's box for the cell (see {@link copiedBox}). The copy keeps
   * the shape's markup, with ids of its own. For read shapes only: call it
   * on a drawing just read again ({@link reread}), checked with
   * {@link checkCopy}.
   */
  copy(
    from: { row: number; col: number },
    to: { row: number; col: number },
    allocateBlock: () => number,
  ): void {
    const shape = this.shapes.get(key(from.row, from.col));
    if (!shape) return;
    const { node } = shape;
    const id = `_x0000_s${this.allocateId(allocateBlock)}`;
    const style = getAttribute(node.attributes, 'style') ?? '';
    const z = `z-index:${(this.topZ = this.zBase() + 1)}`;
    const attributes: [string, string][] = [['id', id]];
    if (shape.spid) attributes.push([shape.spid, id]);
    // In front whatever the original says (a number, `auto` or nothing).
    attributes.push([
      'style',
      /z-index\s*:[^;]*/i.test(style)
        ? style.replace(/z-index\s*:[^;]*/i, z)
        : `${style}${style && !/;\s*$/.test(style) ? ';' : ''}${z}`,
    ]);
    const start = node.open.start;
    const fill = (element: OutlineNode, value: string): Edit => ({
      start: element.open.end - start,
      end: element.close.start - start,
      text: value,
    });
    this.clones.push(
      splice(this.text.slice(start, node.close.end), [
        {
          start: 0,
          end: node.open.end - start,
          text: editTag(this.text.slice(start, node.open.end), attributes),
        },
        fill(shape.rowElement, String(to.row - 1)),
        fill(shape.columnElement, String(to.col - 1)),
        fill(
          shape.anchorElement!,
          copiedBox(shape.anchor!, to.row, to.col).join(', '),
        ),
      ]),
    );
    this.modified = true;
  }

  /**
   * Whether the note shape read for a cell holds markup in its position
   * (`<x:Row>`, `<x:Column>`, `<x:Anchor>`) that moving it would lose.
   */
  marked(row: number, col: number): boolean {
    return this.shapes.get(key(row, col))?.marked ?? false;
  }

  /** The cells that have a note shape (read or added). */
  cells(): { row: number; col: number }[] {
    return [
      ...[...this.shapes.values()].map(
        (shape) => this.moves.get(shape) ?? shape,
      ),
      ...this.added.values(),
    ].map(({ row, col }) => ({ row, col }));
  }

  /**
   * Moves a note's shape from one cell to another (`to` undefined removes
   * it). Its box keeps its size and moves as far as the cell, as Excel moves
   * it.
   */
  move(
    from: { row: number; col: number },
    to: { row: number; col: number } | undefined,
  ): void {
    if (!to) {
      this.remove(from.row, from.col);
      return;
    }
    const k = key(from.row, from.col);
    const added = this.added.get(k);
    if (added) {
      this.added.delete(k);
      // Its box moves as a read one's does, from where Excel put it.
      const placed = added.placed ?? noteAnchor(from.row, from.col);
      const anchor = moveBox(
        added.anchor ?? placed,
        to.row - from.row,
        to.col - from.col,
      );
      this.pendingAdded.push({ ...added, ...to, anchor, placed });
      this.modified = true;
      return;
    }
    const shape = this.shapes.get(k);
    if (!shape) return;
    this.shapes.delete(k);
    const now = this.moves.get(shape) ?? shape;
    const anchor =
      now.anchor && moveBox(now.anchor, to.row - from.row, to.col - from.col);
    this.moves.set(shape, { ...to, anchor });
    this.pending.push([key(to.row, to.col), shape]);
    this.modified = true;
  }

  /** Shapes moved this edit, indexed once every shape has moved. */
  private pending: [number, NoteShape][] = [];
  private pendingAdded: AddedShape[] = [];

  /** Indexes the shapes {@link move} moved (call after moving them all). */
  settle(): void {
    for (const [k, shape] of this.pending) this.shapes.set(k, shape);
    for (const shape of this.pendingAdded)
      this.added.set(key(shape.row, shape.col), shape);
    this.pending = [];
    this.pendingAdded = [];
  }

  /** Whether nothing but the layout and shape types is left. */
  get isEmpty(): boolean {
    return (
      this.others === 0 &&
      this.controls.length === 0 &&
      this.shapes.size === 0 &&
      this.added.size === 0
    );
  }

  /**
   * The next free shape id in the drawing's blocks (Excel starts each block
   * at offset 1), claiming another block when they are full.
   */
  private allocateId(allocateBlock: () => number): number {
    const order = (this.order ??= [...this.blocks].sort((a, b) => a - b));
    for (;;) {
      if (this.cursor >= order.length) {
        const block = allocateBlock();
        this.blocks.push(block);
        order.push(block);
      }
      const base = order[this.cursor]! * BLOCK;
      while (this.offset < BLOCK) {
        const id = base + this.offset++;
        if (!this.usedIds.has(id)) {
          this.usedIds.add(id);
          return id;
        }
      }
      this.cursor++;
      this.offset = 1;
    }
  }

  /** The part's text, with the changes made. */
  serialize(): string {
    if (!this.modified) return this.text;
    const root = this.root!;
    const edits: Edit[] = [];
    for (const shape of this.removed)
      edits.push({
        start: shape.node.open.start,
        end: shape.node.close.end,
        text: '',
      });
    for (const shape of new Set([
      ...this.visibility.keys(),
      ...this.boxes.keys(),
    ])) {
      if (this.removed.has(shape)) continue;
      pushAll(edits, this.shapeEdits(shape));
    }
    for (const [shape, place] of this.moves) {
      if (this.removed.has(shape)) continue;
      const fill = (node: OutlineNode, value: string) =>
        edits.push({
          start: node.open.end,
          end: node.close.start,
          text: value,
        });
      fill(shape.rowElement, String(place.row - 1));
      fill(shape.columnElement, String(place.col - 1));
      if (shape.anchorElement && place.anchor)
        fill(shape.anchorElement, place.anchor.join(', '));
    }
    for (const [node, anchor] of this.controlAnchors)
      edits.push({
        start: node.open.end,
        end: node.close.start,
        text: anchor.join(', '),
      });
    for (const [node, formula] of this.controlFormulas)
      edits.push({
        start: node.open.end,
        end: node.close.start,
        text: escapeText(formula),
      });
    const blocks = this.blocks.join(',');
    if (this.idmap) {
      const node = this.idmap.node;
      if (getAttribute(node.attributes, 'data') !== blocks)
        edits.push({
          start: node.open.start,
          end: node.open.end,
          text: editTag(this.text.slice(node.open.start, node.open.end), [
            ['data', blocks],
          ]),
        });
    } else if (this.added.size > 0) {
      const at = root.node.open.end;
      edits.push({
        start: at,
        end: at,
        text: `<o:shapelayout xmlns:o="${NS_O}" xmlns:v="${NS_V}" v:ext="edit"><o:idmap v:ext="edit" data="${blocks}"/></o:shapelayout>`,
      });
    }
    if (this.clones.length > 0) {
      const at = root.node.close.start;
      edits.push({ start: at, end: at, text: this.clones.join('') });
    }
    if (this.added.size > 0) {
      const declare = !(
        root.bindings.get('v') === NS_V &&
        root.bindings.get('o') === NS_O &&
        root.bindings.get('x') === NS_X
      );
      let xml = this.hasNoteType ? '' : declareIn(SHAPE_TYPE, declare);
      let z = this.zBase();
      for (const shape of this.added.values())
        xml += newShape(shape, ++z, declare);
      edits.push({
        start: root.node.close.start,
        end: root.node.close.start,
        text: xml,
      });
    }
    return splice(this.text, edits);
  }

  /**
   * The `z-index` new shapes go above: the highest any shape has (VML
   * draws higher ones in front), and at least the number of shapes, as
   * Excel numbers them.
   */
  private zBase(): number {
    if (this.topZ !== undefined) return this.topZ;
    let top = this.shapes.size + this.others;
    for (const match of decodeNumericReferences(this.text).matchAll(
      /z-index\s*:\s*(-?\d+)/gi,
    ))
      top = Math.max(top, Number(match[1]));
    return top;
  }

  /**
   * Edits shaping a note shape read from the file: showing or hiding it,
   * and what its box says. Only what differs is touched, so the shape
   * keeps everything else it was written with — and both go through one
   * edit of the `<v:shape>` tag, since `splice` writes each span once.
   */
  private shapeEdits(shape: NoteShape): Edit[] {
    const visible = this.visibility.get(shape);
    const box = this.boxes.get(shape);
    const was = shape.box;
    const attributes: [string, string | undefined][] = [];
    if (visible !== undefined) {
      const style = getAttribute(shape.node.attributes, 'style') ?? '';
      const shown = visible ? 'visible' : 'hidden';
      attributes.push([
        'style',
        /visibility\s*:\s*[a-z]+/i.test(style)
          ? style.replace(/visibility\s*:\s*[a-z]+/i, `visibility:${shown}`)
          : `${style}${style && !style.endsWith(';') ? ';' : ''}visibility:${shown}`,
      ]);
    }
    if (box && box.insetMode !== was.insetMode)
      // Written with the name the shape already spells it with, so a
      // shape binding two prefixes for Office gets one `insetmode`, not
      // two. `checkBox` refused a shape with no prefix for Office.
      attributes.push([shape.insetModeName!, box.insetMode]);
    const edits: Edit[] = [];
    if (attributes.length > 0)
      edits.push({
        start: shape.node.open.start,
        end: shape.node.open.end,
        text: editTag(
          this.text.slice(shape.node.open.start, shape.node.open.end),
          attributes,
        ),
      });
    if (!box) {
      pushAll(edits, this.visibleEdits(shape, visible));
      return edits;
    }
    if (box.inset !== was.inset) {
      // `checkBox` refused a shape with no `<v:textbox>`.
      const { open } = shape.textbox!;
      edits.push({
        start: open.start,
        end: open.end,
        text: editTag(this.text.slice(open.start, open.end), [
          ['inset', box.inset],
        ]),
      });
    }
    // The two `WithCells` flags are reversed, so a box that moves with
    // its cells is one whose `<x:MoveWithCells/>` is *not* written.
    if (box.movesWithCells !== was.movesWithCells)
      edits.push(
        ...this.flagEdits(
          shape,
          'MoveWithCells',
          shape.moveElement,
          box.movesWithCells ? undefined : true,
        ),
      );
    if (box.sizesWithCells !== was.sizesWithCells)
      edits.push(
        ...this.flagEdits(
          shape,
          'SizeWithCells',
          shape.sizeElement,
          box.sizesWithCells ? undefined : true,
        ),
      );
    if (box.locked !== was.locked)
      edits.push(
        ...this.flagEdits(shape, 'Locked', shape.lockedElement, box.locked),
      );
    if (box.lockText !== was.lockText)
      edits.push(
        ...this.flagEdits(
          shape,
          'LockText',
          shape.lockTextElement,
          box.lockText,
        ),
      );
    // Last, because `<x:Visible>` comes after all four in Excel's order
    // and `splice` keeps edits that start together in the order given.
    pushAll(edits, this.visibleEdits(shape, visible));
    return edits;
  }

  /** Edits showing or hiding a note shape read from the file. */
  private visibleEdits(shape: NoteShape, visible: boolean | undefined): Edit[] {
    if (visible === undefined) return [];
    if (!visible)
      return [
        {
          start: shape.visibleElement!.open.start,
          end: shape.visibleElement!.close.end,
          text: '',
        },
      ];
    const at = this.clientDataPoint(shape, 'Visible');
    return [{ start: at, end: at, text: `<${this.xPrefix(shape)}Visible/>` }];
  }

  /** The prefix the shape's `<x:ClientData>` is written with (`x:`). */
  private xPrefix(shape: NoteShape): string {
    const name = shape.clientData.name;
    return name.includes(':') ? name.slice(0, name.indexOf(':') + 1) : '';
  }

  /**
   * Edits writing one `<x:…>` flag of a note's `<x:ClientData>`: the
   * element's text where it is already written, the element itself
   * where it is not, and nothing left behind for `undefined`. A new one
   * goes where Excel writes it, among the children the schema orders.
   */
  private flagEdits(
    shape: NoteShape,
    local: string,
    node: OutlineNode | undefined,
    wanted: boolean | undefined,
  ): Edit[] {
    if (wanted === undefined)
      return [{ start: node!.open.start, end: node!.close.end, text: '' }];
    const said = wanted ? 'True' : 'False';
    if (node !== undefined) {
      // A flag written as one tag (`<x:Locked/>`) has no text to put
      // anything in, so the tag is opened up as written — keeping its
      // name and anything it declares for itself.
      if (node.close.start === node.open.start) {
        const tag = this.text.slice(node.open.start, node.open.end);
        return [
          {
            start: node.open.start,
            end: node.close.end,
            text: `${opened(tag)}${said}</${node.name}>`,
          },
        ];
      }
      return this.textEdits(node, said);
    }
    const prefix = this.xPrefix(shape);
    const at = this.clientDataPoint(shape, local);
    return [
      {
        start: at,
        end: at,
        text: wanted
          ? `<${prefix}${local}/>`
          : `<${prefix}${local}>${said}</${prefix}${local}>`,
      },
    ];
  }

  /**
   * Edits putting `said` where an element's text already stands, with
   * the comments the element holds left in their places around it: what
   * a file says to itself is not the value, and P2 keeps what is not
   * being changed. An element that says nothing yet is given its text
   * ahead of whatever it holds.
   */
  private textEdits(node: OutlineNode, said: string): Edit[] {
    const spans: { start: number; end: number }[] = [];
    let at = node.open.end;
    for (const comment of this.text
      .slice(node.open.end, node.close.start)
      .matchAll(/<!--[\s\S]*?-->/g)) {
      spans.push({ start: at, end: node.open.end + comment.index });
      at = node.open.end + comment.index + comment[0].length;
    }
    spans.push({ start: at, end: node.close.start });
    const spoken = spans.findIndex(
      (span) => this.text.slice(span.start, span.end).trim() !== '',
    );
    return spans.flatMap(({ start, end }, which) => {
      const text = which === Math.max(spoken, 0) ? said : '';
      return start === end && text === '' ? [] : [{ start, end, text }];
    });
  }

  /**
   * Where a `<x:ClientData>` child goes: before the first child the
   * schema puts after it, or at the end. One xcelljs does not know
   * counts as the next one it does, so nothing lands behind it.
   */
  private clientDataPoint(shape: NoteShape, local: string): number {
    const target = CLIENT_DATA_ORDER.indexOf(local);
    const kids = shape.clientData.children;
    let next = CLIENT_DATA_ORDER.length;
    const ranks = kids
      .map((kid) =>
        CLIENT_DATA_ORDER.indexOf(kid.name.slice(kid.name.indexOf(':') + 1)),
      )
      .reverse()
      .map((rank) => (rank === -1 ? next : (next = rank)))
      .reverse();
    const index = ranks.findIndex((rank) => rank > target);
    return index === -1
      ? shape.clientData.close.start
      : kids[index]!.open.start;
  }
}

/**
 * Whether a (well-formed) VML part names one of its relationships: an
 * attribute in the relationships namespace (`r:id`, `r:pict`, …) or
 * Office's `o:relid`, found by namespace on every element, however deep.
 */
function relatesToParts(text: string): boolean {
  const visit = (element: Located): boolean =>
    element.node.attributes.some(({ name }) => {
      const colon = name.indexOf(':');
      if (colon === -1 || name.startsWith('xmlns:')) return false;
      const uri = element.bindings.get(name.slice(0, colon));
      return (
        uri === NS_RELATIONSHIPS ||
        uri === NS_RELATIONSHIPS_STRICT ||
        (uri === NS_O && name.slice(colon + 1) === 'relid')
      );
    }) || children(element).some(visit);
  return visit(enter(new Map(), outline(text, Number.MAX_SAFE_INTEGER)));
}

/**
 * A note box's anchor (left column and offset, top row and offset, right
 * column and offset, bottom row and offset; from 0) moved by whole rows and
 * columns, kept on the sheet.
 */
function moveBox(
  anchor: readonly number[],
  rows: number,
  cols: number,
): number[] {
  const out = [...anchor];
  const shift = (a: number, b: number, by: number, last: number) => {
    let d = by;
    d = Math.min(d, last - 1 - Math.max(out[a]!, out[b]!));
    d = Math.max(d, -Math.min(out[a]!, out[b]!));
    out[a]! += d;
    out[b]! += d;
  };
  shift(2, 6, rows, LAST_ROW);
  shift(0, 4, cols, LAST_COL);
  return out;
}

/**
 * The box of a note's copy on cell (`row`, `col`), as Excel's paste puts
 * it: where Excel places a new note's box for the cell ({@link noteAnchor}),
 * the size of the original box `anchor`. Offsets that run past a column or
 * row are carried at the default sizes (64 and 20 pixels), and the box is
 * kept on the sheet.
 */
export function copiedBox(
  anchor: readonly number[],
  row: number,
  col: number,
): number[] {
  const place = noteAnchor(row, col);
  const box = place.slice(0, 4);
  const end = (at: number, size: number) => {
    let cell = box[at]! + anchor[at + 4]! - anchor[at]!;
    let pixels = box[at + 1]! + anchor[at + 5]! - anchor[at + 1]!;
    cell += Math.floor(pixels / size);
    pixels -= Math.floor(pixels / size) * size;
    box[at + 4] = cell;
    box[at + 5] = pixels;
  };
  end(0, 64);
  end(2, 20);
  return moveBox(box, 0, 0);
}

function isIndex(value: number | undefined, limit: number): value is number {
  return (
    value !== undefined &&
    Number.isInteger(value) &&
    value >= 0 &&
    value < limit
  );
}

const SHAPE_TYPE =
  '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">' +
  '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';

/** Declares the `v`, `o` and `x` prefixes on the element when the root does not bind them. */
function declareIn(markup: string, declare: boolean): string {
  if (!declare) return markup;
  const at = markup.search(/[\s/>]/);
  return `${markup.slice(0, at)} xmlns:v="${NS_V}" xmlns:o="${NS_O}" xmlns:x="${NS_X}"${markup.slice(at)}`;
}

/**
 * Where a note's box sits, as Excel places it: two columns right of the
 * cell and a row above it, four rows tall; turned back from the sheet's
 * last columns and rows. Columns and rows are taken at their default size.
 */
export function noteAnchor(row: number, col: number): number[] {
  const r = row - 1;
  const c = col - 1;
  let startCol = c + 1;
  if (startCol + 2 > LAST_COL - 1) startCol = c - 3;
  const [startRow, top, endRow, bottom] =
    r === 0
      ? [0, 2, 3, 16]
      : r + 3 > LAST_ROW - 1
        ? [LAST_ROW - 5, 10, LAST_ROW - 1, 4]
        : [r - 1, 10, r + 3, 4];
  return [startCol, 15, startRow, top, startCol + 2, 15, endRow, bottom];
}

/** A `ST_TrueFalseBlank` element as Excel writes it, or nothing for `undefined`. */
function flagMarkup(local: string, value: boolean | undefined): string {
  if (value === undefined) return '';
  return value ? `<x:${local}/>` : `<x:${local}>False</x:${local}>`;
}

function newShape(shape: AddedShape, z: number, declare: boolean): string {
  const anchor = shape.anchor ?? noteAnchor(shape.row, shape.col);
  const placed = shape.placed ?? anchor;
  // Default column width 48pt and row height 15pt; offsets are pixels (0.75pt).
  const left = placed[0]! * 48 + placed[1]! * 0.75;
  const top = placed[2]! * 15 + placed[3]! * 0.75;
  const style =
    `position:absolute;margin-left:${left}pt;margin-top:${top}pt;width:96pt;height:55.5pt;` +
    `z-index:${z};visibility:${shape.visible ? 'visible' : 'hidden'}`;
  const { box } = shape;
  const insetMode =
    box.insetMode === undefined
      ? ''
      : ` o:insetmode="${escapeAttribute(box.insetMode)}"`;
  const inset =
    box.inset === undefined ? '' : ` inset="${escapeAttribute(box.inset)}"`;
  return declareIn(
    `<v:shape id="_x0000_s${shape.id}" type="#_x0000_t202" style="${escapeAttribute(style)}" fillcolor="#ffffe1"${insetMode}>` +
      '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
      `<v:textbox style="mso-direction-alt:auto"${inset}><div style="text-align:left"></div></v:textbox>` +
      '<x:ClientData ObjectType="Note">' +
      // The two `WithCells` flags are reversed: a box that moves with its
      // cells is one whose element is left out.
      `${box.movesWithCells ? '' : '<x:MoveWithCells/>'}${box.sizesWithCells ? '' : '<x:SizeWithCells/>'}` +
      `<x:Anchor>${anchor.join(', ')}</x:Anchor>${flagMarkup('Locked', box.locked)}` +
      `<x:AutoFill>False</x:AutoFill>${flagMarkup('LockText', box.lockText)}` +
      `${shape.visible ? '<x:Visible/>' : ''}<x:Row>${shape.row - 1}</x:Row><x:Column>${shape.col - 1}</x:Column>` +
      '</x:ClientData></v:shape>',
    declare,
  );
}

/** Whether `name` is an attribute that holds a shape's id (`id`, `o:spid`). */
function isShapeId(element: Located, name: string): boolean {
  const colon = name.indexOf(':');
  if (colon === -1) return name === 'id';
  return (
    name.slice(colon + 1) === 'spid' &&
    element.bindings.get(name.slice(0, colon)) === NS_O
  );
}

/** Whether an element or anything under it holds a shape id in an attribute. */
function holdsShapeId(element: Located): boolean {
  return (
    element.node.attributes.some(({ value }) =>
      /^_x0000_s\d+$/.test(decodeNumericReferences(value)),
    ) || children(element).some(holdsShapeId)
  );
}
