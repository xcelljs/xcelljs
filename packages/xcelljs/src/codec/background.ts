import type { Relationship } from '../opc';
import type { TagSpan } from '../xml';
import type { DrawingContext } from './drawing';
import type { ImageType } from './image-info';
import type { Spelling } from './namespace';
import type { RelationshipIds } from './relationship-ids';

import { IMAGE_RELATIONSHIP } from './drawing';
import { editStartTag } from './fragment';
import { IMAGE_FORMATS } from './image-info';
import { outline } from './outline';
import { Scope } from './scope';

/**
 * The picture Excel tiles behind a sheet's cells (`<picture r:id>`, the
 * worksheet's own element — not a drawing). One sheet has at most one,
 * and the image is a part of the package like any other, related to the
 * **sheet** rather than to a drawing.
 */
export class SheetBackground {
  /** The relationship the file's `<picture>` names, if it names one. */
  private readonly given: string | undefined;
  private added:
    | {
        readonly relationshipId: string;
        readonly partName: string;
        /** The part as the sheet's relationship writes it. */
        readonly target: string;
        /** Missing for a part the package already holds. */
        readonly data: Uint8Array | undefined;
        readonly contentType: string | undefined;
      }
    | undefined;
  private cleared = false;
  private changed = false;
  /** Parts this sheet has let go of; the writer keeps the ones still used. */
  private readonly dropped = new Set<string>();
  /**
   * The bytes of a part made here and let go again. They are still
   * written: a copy of this sheet made before it was let go names the
   * same part, and the writer drops it only where nothing does.
   */
  private readonly letGo: [string, Uint8Array, string][] = [];
  private readonly removedIds = new Set<string>();

  /** The `<picture>` the file wrote, kept so a change edits it in place. */
  private readonly written:
    | {
        readonly text: string;
        readonly open: TagSpan;
        readonly attribute: string;
      }
    | undefined;

  constructor(
    pictureElement: string | undefined,
    private readonly ns: Spelling,
    private readonly relationships: readonly Relationship[],
    private readonly sheetIds: RelationshipIds,
  ) {
    if (pictureElement === undefined) return;
    const node = outline(pictureElement, 0);
    const scope = Scope.of(ns).enter(node.attributes);
    this.given = scope.relationshipAttribute(node.attributes, 'id');
    if (this.given === undefined) return;
    // The attribute as the file spells it: another prefix may be bound
    // to the relationships namespace, and editing goes by name.
    const attribute = node.attributes.find(
      (a) => scope.relationshipAttribute([a], 'id') !== undefined,
    );
    this.written = {
      text: pictureElement,
      open: node.open,
      attribute: attribute!.name,
    };
  }

  get isModified(): boolean {
    return this.changed;
  }

  /** The relationship the sheet's background is named by, if it has one. */
  private get id(): string | undefined {
    if (this.added) return this.added.relationshipId;
    return this.cleared ? undefined : this.given;
  }

  /**
   * Where the background image is, as the relationship writes it
   * (`../media/image1.png`), or `undefined` where the sheet has none.
   * Resolving it against the sheet's own part name is the caller's.
   */
  get target(): string | undefined {
    const id = this.id;
    if (id === undefined) return undefined;
    if (this.added) return this.added.target;
    return this.relationships.find((r) => r.id === id)?.target;
  }

  /** The bytes of a background added here; a read one is in the package. */
  get addedData(): Uint8Array | undefined {
    return this.added?.data;
  }

  /** Puts a picture behind the cells, in place of the one there now. */
  set(
    image: { readonly data: Uint8Array; readonly type: ImageType },
    context: DrawingContext,
    /** The part the sheet shows now, for the writer to weigh dropping. */
    current?: string | undefined,
  ): void {
    this.forget(current);
    const format = IMAGE_FORMATS[image.type];
    const { partName, target } = context.newPart('media', format.extension);
    this.added = {
      relationshipId: this.sheetIds.allocate(),
      partName,
      target,
      data: image.data,
      contentType: format.contentType,
    };
    this.changed = true;
  }

  /**
   * Shows an image the package already holds, without bytes of its own:
   * one picture of the workbook may stand both behind the cells and on
   * them, and then it is one part.
   */
  show(partName: string, target: string, current?: string | undefined): void {
    if (this.target === target) return;
    this.forget(current);
    this.added = {
      relationshipId: this.sheetIds.allocate(),
      partName,
      target,
      data: undefined,
      contentType: undefined,
    };
    this.changed = true;
  }

  /** Takes the background away; `false` where there was none. */
  remove(current?: string | undefined): boolean {
    if (this.id === undefined) return false;
    this.forget(current);
    this.cleared = true;
    this.changed = true;
    return true;
  }

  /**
   * Lets go of the background there is now: its relationship goes, and
   * its part is offered to the writer, which keeps any part another
   * relationship still names.
   */
  private forget(current: string | undefined): void {
    const id = this.id;
    if (id !== undefined) this.removedIds.add(id);
    const part = this.added?.partName ?? current;
    if (part !== undefined) this.dropped.add(part);
    if (this.added?.data !== undefined)
      this.letGo.push([
        this.added.partName,
        this.added.data,
        this.added.contentType!,
      ]);
    this.added = undefined;
    this.cleared = false;
  }

  /** The `<picture>` element to write, or `''` to take it out. */
  markup(): string {
    const id = this.id;
    if (id === undefined) return '';
    // A `<picture>` the file wrote keeps everything else it says — the
    // attributes xcelljs does not model, and any comment inside it.
    const was = this.written;
    if (was) {
      const { text, open, attribute } = was;
      return (
        text.slice(0, open.start) +
        editStartTag(
          text.slice(open.start, open.end),
          new Map([[attribute, id]]),
        ) +
        text.slice(open.end)
      );
    }
    const scope = Scope.of(this.ns);
    const picture = scope.element('picture');
    return `<${picture.open}${scope.relationshipAttributeMarkup(picture, 'id', id)}/>`;
  }

  /** Relationships to add to and remove from the sheet's `.rels`. */
  relationshipChanges(): {
    added: Relationship[];
    removed: ReadonlySet<string>;
  } {
    return {
      added: this.added
        ? [
            {
              id: this.added.relationshipId,
              type: IMAGE_RELATIONSHIP,
              target: this.added.target,
            },
          ]
        : [],
      removed: this.removedIds,
    };
  }

  /** The image to write, and the parts added here and then let go. */
  partChanges(): {
    images: [string, Uint8Array, string][];
    /** The bytes of a background let go of, written only where nothing else writes that name. */
    spare: [string, Uint8Array, string][];
    orphans: string[];
  } {
    const images: [string, Uint8Array, string][] =
      this.added?.data === undefined
        ? []
        : [[this.added.partName, this.added.data, this.added.contentType!]];
    return {
      images,
      spare: this.letGo.filter(
        ([partName]) => partName !== this.added?.partName,
      ),
      orphans: [...this.dropped].filter(
        (part) => part !== this.added?.partName,
      ),
    };
  }
}
