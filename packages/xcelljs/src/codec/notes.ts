import type { AxisEdit } from '../model/shift';
import type { Relationship } from '../opc';
import type { Spelling } from './namespace';
import type { RelationshipIds } from './relationship-ids';
import type { SharedString } from './shared-strings';
import type { NoteBox, NoteBoxInput } from './vml';

import { formatAddress } from '../model/address';
import { shiftIndex } from '../model/shift';
import { WriteError } from '../util/errors';
import {
  COMMENTS_CONTENT_TYPE,
  COMMENTS_RELATIONSHIP,
  CommentsPart,
} from './comments';
import { outline } from './outline';
import { Scope } from './scope';
import {
  PLAIN_BOX,
  VML_CONTENT_TYPE,
  VML_RELATIONSHIP,
  VmlDrawing,
} from './vml';

/** A patch with its `undefined` fields dropped, so they ask for nothing. */
function strip(patch: NoteBoxInput | undefined): Partial<NoteBox> {
  const kept: Record<string, unknown> = {};
  for (const [name, value] of Object.entries(patch ?? {}))
    if (value !== undefined) kept[name] = value;
  return kept as Partial<NoteBox>;
}

export const THREADED_COMMENT_RELATIONSHIP =
  'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';

/** A part a sheet relates to, as found in the package. */
export interface PartSource {
  readonly relationshipId: string;
  readonly partName: string;
  readonly text: string;
}

/** What a sheet's notes are read from. */
export interface NoteSources {
  /** The comments part (notes' text and authors). */
  readonly comments?: PartSource;
  /** Every VML drawing the sheet relates to; `<legacyDrawing>` picks one. */
  readonly drawings: readonly PartSource[];
  /** Whether the sheet has threaded comments (Excel's newer kind). */
  readonly threaded: boolean;
}

/** A note as the sheet holds it. */
export interface NoteModel {
  readonly text: SharedString;
  readonly author: string | undefined;
  /**
   * Whether the note is always shown (not only on hover), or
   * `undefined` when the sheet's VML drawing — which says so — is
   * missing or could not be read.
   */
  readonly visible: boolean | undefined;
  /**
   * What the note's box says — whether it moves and sizes with its
   * cells, its text insets, and whether it is locked. `undefined`
   * alongside `visible`, when no VML drawing says.
   */
  readonly box: NoteBox | undefined;
}

/**
 * What a copy of the sheet gets for its notes and form controls: the
 * comments part (a sheet with controls alone has none), the VML drawing
 * with shape ids of its own, and the number each control shape took.
 */
export interface NoteCopy {
  readonly comments?: string;
  readonly drawing: string;
  readonly shapeIds: ReadonlyMap<number, number>;
}

/** What adding a note may need from the workbook. */
export interface NoteContext {
  /** A new part for the sheet, and the relationship target to it. */
  newPart(kind: 'comments' | 'vml'): { partName: string; target: string };
  /** A shape-id block no drawing of the workbook uses (called unbound). */
  readonly allocateBlock: () => number;
}

interface Linked<T> {
  readonly part: T;
  readonly relationshipId: string;
  readonly partName: string;
}

/**
 * A sheet's notes: the comments part with their text and authors, and the
 * VML drawing with their boxes, which Excel needs to show them. Both stay
 * untouched until a note changes. Adding the first note creates the parts,
 * their relationships and `<legacyDrawing>` (an existing drawing, say of
 * form controls, takes the boxes); removing the last one removes them
 * again, keeping a drawing that holds other shapes.
 */
export class SheetNotes {
  private comments: Linked<CommentsPart> | undefined;
  private drawing: Linked<VmlDrawing> | undefined;
  /** Why notes cannot be changed here, if they cannot. */
  private readonly readOnly: string | undefined;
  private modified = false;
  private legacyChanged = false;
  private readonly addedRelationships = new Map<string, Relationship>();
  private readonly removedIds = new Set<string>();
  private readonly removedParts = new Set<string>();

  constructor(
    legacyDrawing: string | undefined,
    private readonly ns: Spelling,
    sources: NoteSources,
    private readonly ids: RelationshipIds,
  ) {
    let drawingId: string | undefined;
    if (legacyDrawing) {
      const node = outline(legacyDrawing, 0);
      drawingId = Scope.of(ns)
        .enter(node.attributes)
        .relationshipAttribute(node.attributes, 'id');
    }
    const drawing = sources.drawings.find(
      (d) => d.relationshipId === drawingId,
    );
    if (drawing)
      this.drawing = {
        part: VmlDrawing.parse(drawing.text),
        relationshipId: drawing.relationshipId,
        partName: drawing.partName,
      };
    const comments =
      sources.comments && CommentsPart.parse(sources.comments.text);
    if (comments)
      this.comments = {
        part: comments,
        relationshipId: sources.comments!.relationshipId,
        partName: sources.comments!.partName,
      };
    this.readOnly = ns.strict
      ? 'editing Strict OOXML workbooks is not supported'
      : sources.threaded
        ? 'the sheet has threaded comments, which are not supported yet'
        : sources.comments && !comments
          ? 'its comments part cannot be read'
          : legacyDrawing && !this.drawing?.part.editable
            ? 'its VML drawing is missing or cannot be read'
            : comments && !legacyDrawing
              ? 'its notes have no VML drawing'
              : undefined;
  }

  get isModified(): boolean {
    return this.modified;
  }

  get(row: number, col: number): NoteModel | undefined {
    const stored = this.comments?.part.get(row, col);
    if (!stored) return undefined;
    return {
      ...stored,
      visible: this.shown(row, col),
      box: this.boxOf(row, col),
    };
  }

  /**
   * Whether the note at a cell is always shown: the drawing says, and
   * a note with no shape of its own in it is not shown at all. Where
   * there is no drawing to read — none written, one whose bytes or
   * markup xcelljs could not read — nothing says, and neither does
   * this.
   */
  private shown(row: number, col: number): boolean | undefined {
    const drawing = this.drawing?.part;
    // One xcelljs could not read holds no shapes to look at, which is
    // not the same as a note having no box.
    if (!drawing?.editable) return undefined;
    return drawing.visible(row, col) ?? false;
  }

  /**
   * What the box of the note at a cell says. As with {@link shown}, a
   * drawing that is missing or unreadable says nothing; a note with no
   * shape of its own gets the plain box a new one would be written with.
   */
  private boxOf(row: number, col: number): NoteBox | undefined {
    const drawing = this.drawing?.part;
    if (!drawing?.editable) return undefined;
    return drawing.box(row, col) ?? PLAIN_BOX;
  }

  /** Every note with its cell, in file order. */
  list(): [number, number, NoteModel][] {
    return (this.comments?.part.entries() ?? []).map(([row, col, stored]) => [
      row,
      col,
      { ...stored, visible: this.shown(row, col), box: this.boxOf(row, col) },
    ]);
  }

  /**
   * Sets a cell's note. Without `author` an existing note keeps its own;
   * without `visible` it keeps being shown or hidden (a new one is hidden).
   */
  /**
   * What {@link set} would settle on for a cell, having turned down
   * anything it cannot write. Called by `set` itself as its first step,
   * so asking here says exactly what writing would say.
   */
  check(
    row: number,
    col: number,
    note: { visible?: boolean; box?: NoteBoxInput },
  ): { visible: boolean; box: NoteBox } {
    this.checkEditable();
    const had = this.get(row, col);
    const visible = note.visible ?? had?.visible ?? false;
    // Each field left out keeps what the note's box says, so a note read
    // back from one cell can be put on another as it stands.
    const box: NoteBox = { ...(had?.box ?? PLAIN_BOX), ...strip(note.box) };
    // Before anything is written: a box the shape cannot be given must
    // leave the note as it was, text and all.
    this.drawing?.part.checkBoxFor(row, col, box);
    return { visible, box };
  }

  set(
    row: number,
    col: number,
    note: {
      text: SharedString;
      author?: string;
      visible?: boolean;
      box?: NoteBoxInput;
    },
    context: NoteContext,
  ): void {
    const { visible, box } = this.check(row, col, note);
    this.comments ??= this.link(CommentsPart.create(), 'comments', context);
    if (!this.drawing) {
      this.drawing = this.link(
        VmlDrawing.create(context.allocateBlock()),
        'vml',
        context,
      );
      this.legacyChanged = true;
    }
    this.comments.part.set(row, col, note.text, note.author);
    this.drawing.part.set(row, col, visible, box, context.allocateBlock);
    this.modified = true;
  }

  /** Removes a cell's note; returns whether it had one. */
  remove(row: number, col: number): boolean {
    if (!this.comments?.part.get(row, col)) return false;
    this.checkEditable();
    const comments = this.comments;
    comments.part.remove(row, col);
    this.drawing?.part.remove(row, col);
    if (comments.part.isEmpty) {
      this.unlink(comments);
      this.comments = undefined;
    }
    if (this.drawing?.part.isEmpty) {
      this.unlink(this.drawing);
      this.drawing = undefined;
      this.legacyChanged = true;
    }
    this.modified = true;
    return true;
  }

  /**
   * Says why a row or column edit cannot move the notes, or `undefined`.
   * Nothing is changed.
   */
  checkShift(edit: AxisEdit): string | undefined {
    // First: threaded comments may be all the sheet has.
    if (this.readOnly) return this.readOnly;
    if (!this.comments && !this.drawing) return undefined;
    const reason =
      this.comments?.part.checkShift(edit) ??
      this.drawing?.part.checkShift(edit);
    if (reason) return reason;
    // A note shape no comment drives would stay behind. (Notes without a
    // drawing are read-only, refused above.)
    const drawing = this.drawing!.part;
    for (const { row, col } of drawing.cells()) {
      if (!this.comments?.part.get(row, col))
        return `its VML drawing has a note shape on ${formatAddress({ row, col })} without a note`;
      // Moving the shape rewrites its position; markup in it would be lost.
      const at = edit.axis === 'row' ? row : col;
      const to = shiftIndex(at, edit);
      if (to !== undefined && to !== at && drawing.marked(row, col))
        return `the position of the note shape on ${formatAddress({ row, col })} holds markup that moving it would lose`;
    }
    return undefined;
  }

  /**
   * Moves the form controls of the VML drawing with their cells, `move`
   * reading each formula of theirs (see {@link VmlDrawing.shiftControls}).
   * Check with {@link checkShift} first.
   */
  /** The shape ids of every form control of the VML drawing. */
  controlIds(): number[] {
    return this.drawing?.part.controlIds() ?? [];
  }

  /** The shape ids of the form controls drawn over those rows or columns. */
  controlsOver(axis: AxisEdit['axis'], first: number, last: number): number[] {
    return this.drawing?.part.controlsOver(axis, first, last) ?? [];
  }

  /**
   * Copies the shape of each form control of `ids` `d` rows or columns on
   * (see {@link VmlDrawing.copyControl}), giving back the shape id each
   * copy took, by the one it was copied from.
   */
  copyControls(
    ids: readonly number[],
    axis: AxisEdit['axis'],
    d: number,
    context: NoteContext,
    taken: ReadonlySet<number>,
  ): Map<number, number> {
    const copies = new Map<number, number>();
    // Read again, so a control copied earlier is a shape to copy like a
    // read one, and again after, so the copies are shapes it knows.
    const part = this.drawing!.part.reread();
    for (const id of ids)
      copies.set(
        id,
        part.copyControl(id, axis, d, context.allocateBlock, taken),
      );
    this.drawing = { ...this.drawing!, part: part.reread() };
    this.modified = true;
    return copies;
  }

  shiftControls(
    edit: AxisEdit,
    move: (formula: string) => string,
    own: boolean,
  ): void {
    const drawing = this.drawing?.part;
    if (!drawing) return;
    drawing.shiftControls(edit, move, own);
    if (drawing.isModified) this.modified = true;
  }

  /**
   * Moves the notes with their cells, boxes and all (see
   * {@link CommentsPart.shift}); notes whose cells are deleted go, and with
   * the last one go their parts. Check with {@link checkShift} first.
   */
  shift(edit: AxisEdit): void {
    const moves = this.comments?.part.shift(edit) ?? [];
    if (moves.length === 0) return;
    const drawing = this.drawing?.part;
    for (const { from, to } of moves) drawing?.move(from, to);
    drawing?.settle();
    if (this.comments!.part.isEmpty) {
      this.unlink(this.comments!);
      this.comments = undefined;
    }
    if (this.drawing?.part.isEmpty) {
      this.unlink(this.drawing);
      this.drawing = undefined;
      this.legacyChanged = true;
    }
    this.modified = true;
  }

  /**
   * Says why the notes of these cells cannot be copied, or `undefined`.
   * Nothing is changed.
   */
  checkCopy(
    cells: readonly { row: number; col: number }[],
  ): string | undefined {
    if (cells.length === 0) return undefined;
    if (this.readOnly) return this.readOnly;
    for (const { row, col } of cells) {
      const reason = this.drawing?.part.checkCopy(row, col);
      if (reason) return reason;
    }
    return undefined;
  }

  /**
   * Copies notes from cell to cell (onto cells without notes): text and
   * author, and the shape, shown or hidden as it is (see
   * {@link VmlDrawing.copy}). Check with {@link checkCopy} first.
   */
  copy(
    moves: readonly {
      from: { row: number; col: number };
      to: { row: number; col: number };
    }[],
    context: NoteContext,
  ): void {
    if (moves.length === 0) return;
    // Read again, notes added in memory have shapes to copy like read ones.
    const drawing = this.drawing && {
      ...this.drawing,
      part: this.drawing.part.reread(),
    };
    for (const { from, to } of moves) {
      this.comments!.part.copy(from, to);
      drawing?.part.copy(from, to, context.allocateBlock);
    }
    // And again, so the copies are shapes the drawing knows.
    this.drawing = drawing && { ...drawing, part: drawing.part.reread() };
    this.modified = true;
  }

  /**
   * Says why the notes cannot be copied with their sheet, or `undefined`.
   * Nothing is changed.
   */
  checkSheetCopy(): string | undefined {
    // First: notes it cannot read would be lost, not missing.
    if (this.readOnly) return this.readOnly;
    if (!this.drawing) return undefined;
    const drawing = this.drawing.part;
    const reason = drawing.checkSheetCopy();
    if (reason) return reason;
    // A note shape needs its note to come along.
    for (const { row, col } of drawing.cells())
      if (!this.comments?.part.get(row, col))
        return `its VML drawing has a note shape on ${formatAddress({ row, col })} without a note`;
    return undefined;
  }

  /**
   * The parts a copy of the sheet gets for its notes (see
   * {@link addCopy}): the comments as they are (less revision ids) and the
   * drawing with shape ids of its own (see {@link VmlDrawing.copiedText});
   * `undefined` when the sheet has no VML drawing. Check with
   * {@link checkSheetCopy} first.
   */
  copiedParts(
    allocateBlock: () => number,
    rename: (formula: string) => string = (formula) => formula,
  ): NoteCopy | undefined {
    // A drawing holding nothing (its notes went) is left behind.
    if (!this.drawing || (!this.comments && this.drawing.part.isEmpty))
      return undefined;
    const { text, shapeIds } = this.drawing.part.copiedText(
      allocateBlock,
      rename,
    );
    return {
      ...(this.comments ? { comments: this.comments.part.copiedText() } : {}),
      drawing: text,
      shapeIds,
    };
  }

  /**
   * Gives a sheet without notes (a copy, just added) the parts of another
   * sheet's notes (see {@link copiedParts}): new parts, their relationships
   * and `<legacyDrawing>`.
   */
  addCopy(parts: NoteCopy, context: NoteContext): void {
    if (parts.comments !== undefined)
      this.comments = this.link(
        CommentsPart.parse(parts.comments)!,
        'comments',
        context,
      );
    this.drawing = this.link(VmlDrawing.parse(parts.drawing), 'vml', context);
    this.legacyChanged = true;
    this.modified = true;
    this.copied = true;
  }

  /** Whether the parts are a copy's, new to the package and so written. */
  private copied = false;

  private checkEditable(): void {
    if (this.readOnly)
      throw new WriteError(
        `cannot change notes on this sheet: ${this.readOnly}`,
      );
  }

  private link<T>(
    part: T,
    kind: 'comments' | 'vml',
    context: NoteContext,
  ): Linked<T> {
    const { partName, target } = context.newPart(kind);
    const relationshipId = this.ids.allocate();
    this.addedRelationships.set(relationshipId, {
      id: relationshipId,
      type: kind === 'comments' ? COMMENTS_RELATIONSHIP : VML_RELATIONSHIP,
      target,
    });
    this.removedParts.delete(partName);
    return { part, relationshipId, partName };
  }

  private unlink(linked: Linked<unknown>): void {
    // An earlier write may already have put an added one in the package.
    this.addedRelationships.delete(linked.relationshipId);
    this.removedIds.add(linked.relationshipId);
    this.removedParts.add(linked.partName);
  }

  /** Part names in use (read or added). */
  partNames(): string[] {
    const names: string[] = [];
    if (this.comments) names.push(this.comments.partName);
    if (this.drawing) names.push(this.drawing.partName);
    return names;
  }

  /** Relationships to add to and remove from the sheet's `.rels`. */
  relationshipChanges(): {
    added: Relationship[];
    removed: ReadonlySet<string>;
  } {
    return {
      added: [...this.addedRelationships.values()],
      removed: this.removedIds,
    };
  }

  /** Parts to write (name, text, content type) and to remove. */
  partChanges(): {
    written: [string, string, string][];
    removed: string[];
  } {
    const written: [string, string, string][] = [];
    const { comments, drawing } = this;
    if (comments && (comments.part.isModified || this.copied))
      written.push([
        comments.partName,
        comments.part.serialize(),
        COMMENTS_CONTENT_TYPE,
      ]);
    if (drawing && (drawing.part.isModified || this.copied))
      written.push([
        drawing.partName,
        drawing.part.serialize(),
        VML_CONTENT_TYPE,
      ]);
    return { written, removed: [...this.removedParts] };
  }

  /**
   * The new `<legacyDrawing>` markup when it changed: `''` to remove it,
   * `undefined` to leave it as it is.
   */
  legacyDrawing(): string | undefined {
    if (!this.legacyChanged) return undefined;
    if (!this.drawing) return '';
    const scope = Scope.of(this.ns);
    const element = scope.element('legacyDrawing');
    return `<${element.open}${scope.relationshipAttributeMarkup(element, 'id', this.drawing.relationshipId)}/>`;
  }
}
