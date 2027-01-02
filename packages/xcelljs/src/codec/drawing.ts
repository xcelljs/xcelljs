import type { AxisEdit } from '../model/shift';
import type { Relationship } from '../opc';
import type { PictureLink } from './hyperlinks';
import type { ImageType } from './image-info';
import type { Spelling } from './namespace';
import type { RelationshipIds } from './relationship-ids';

import { MAX_COLUMNS, MAX_ROWS, formatAddress } from '../model/address';
import { shiftIndex } from '../model/shift';
import { isExternal, relativeTarget } from '../opc';
import { pushAll } from '../util/arrays';
import { WriteError } from '../util/errors';
import { XML_DECLARATION, escapeAttribute } from '../xml';
import { type Edit, splice } from '../xml';
import { getAttribute, isTrue } from './attributes';
import { CHART_RELATIONSHIP, chartRefusal, copiedChartPart } from './chart';
import { textOf } from './fragment';
import { HYPERLINK_RELATIONSHIP, frozenLink } from './hyperlinks';
import { IMAGE_FORMATS, SVG_FORMAT } from './image-info';
import {
  type Located,
  children,
  decodeNumericReferences,
  enter,
  localIn,
} from './names';
import { NS_RELATIONSHIPS, NS_RELATIONSHIPS_STRICT } from './namespace';
import { type OutlineNode, outline } from './outline';
import { RelationshipIds as Ids } from './relationship-ids';
import { Scope } from './scope';
import { editTag, tagEdit } from './tag';
import { movedAnchorCells } from './vml';

export const DRAWING_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
export const DRAWING_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.drawing+xml';
export const IMAGE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

const NS_XDR =
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
/** The SVG twin of a picture: Excel 2016's extension of `<a:blip>`. */
const NS_ASVG = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';
const SVG_EXTENSION = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
/** Where a form control's shape keeps its VML shape id (`a14:compatExt`). */
const NS_A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';

export { EMU_PER_PIXEL } from '../model/units';

/** A chart part a drawing relates to, with its own text and relationships. */
export interface ChartSource {
  /** The drawing's relationship to the chart. */
  readonly relationshipId: string;
  readonly partName: string;
  readonly text: string;
  /** The chart's own relationships (style, colors, …) with their parts. */
  readonly relationships: readonly {
    readonly relationship: Relationship;
    readonly part: string | undefined;
  }[];
}

/** A drawing part a sheet relates to, with its own relationships. */
export interface DrawingSource {
  /** The sheet's relationship to the drawing. */
  readonly relationshipId: string;
  readonly partName: string;
  readonly text: string;
  readonly relationships: readonly Relationship[];
  /** Internal targets of those relationships, as part names. */
  readonly targets: ReadonlyMap<string, string>;
  /** The chart parts it relates to, read for a copy of the sheet. */
  readonly charts?: readonly ChartSource[];
}

/** A point on the grid: a cell (1-based) and an offset into it in EMUs. */
export interface CellPoint {
  readonly col: number;
  readonly row: number;
  readonly colOff: number;
  readonly rowOff: number;
}

/** Where a picture sits. Sizes and positions are EMUs. */
/** Where a picture of its own sits: the three anchors a drawing holds. */
export type TopPictureAnchor =
  | {
      readonly kind: 'oneCell';
      readonly from: CellPoint;
      readonly cx: number;
      readonly cy: number;
    }
  | {
      readonly kind: 'twoCell';
      readonly from: CellPoint;
      readonly to: CellPoint;
      /** `editAs`: how the picture follows its cells (`undefined` is `twoCell`). */
      readonly editAs: string | undefined;
    }
  | {
      readonly kind: 'absolute';
      readonly x: number;
      readonly y: number;
      readonly cx: number;
      readonly cy: number;
    };

/**
 * Where a picture inside a group sits. A group carries its own box through
 * the anchor it hangs on, and maps its children into that box through
 * `grpSpPr`'s `chOff`/`chExt`, so a child's place is given as fractions of
 * the group's box rather than in cells: the EMU a column spans depends on
 * the screen.
 */
export interface GroupedPictureAnchor {
  readonly kind: 'group';
  /** The anchor the group hangs on. */
  readonly group: TopPictureAnchor;
  /**
   * The picture's place in the group's box, each side 0 at its top left
   * and 1 at its bottom right. It is the box before any turn of the
   * picture's own (`spPr`'s `rot`), which Excel spins inside it, as a
   * picture of its own is given by its anchor.
   *
   * `undefined` where the file does not place it in a box that can be
   * worked out: a group of the chain that **turns or mirrors** its
   * children (`rot`, `flipH`, `flipV`), which moves them somewhere
   * xcelljs does not work out; a group with no child space (`chOff`,
   * `chExt`) or one of no width or height to divide by; or a picture with
   * no box of its own. The picture is on the sheet all the same, and the
   * anchor its group hangs on still says where the group is.
   */
  readonly box?: Box | undefined;
}

export type PictureAnchor = TopPictureAnchor | GroupedPictureAnchor;

/** A picture as the drawing holds it. */
export interface PictureModel {
  /** The shape id (`cNvPr id`), unique in the drawing. */
  readonly id: number;
  readonly name: string;
  readonly description: string | undefined;
  readonly anchor: PictureAnchor;
  /** The image part, or `undefined` when the relationship leads nowhere. */
  readonly partName: string | undefined;
  /**
   * Where the picture is linked from (`r:link`), as the relationship writes
   * it: a picture Excel loads from outside the file. Nothing of it is stored
   * here, so one with no {@link partName} has no bytes to read.
   */
  readonly link: string | undefined;
  /** Where clicking it goes (`<a:hlinkClick>`), if anywhere. */
  readonly hyperlink?: PictureLink | undefined;
}

/** A new picture's placement: at a cell with a size, or stretched over cells. */
export type NewAnchor =
  | {
      readonly kind: 'oneCell';
      readonly from: CellPoint;
      readonly cx: number;
      readonly cy: number;
    }
  | {
      readonly kind: 'twoCell';
      readonly from: CellPoint;
      readonly to: CellPoint;
      /** How it follows its cells; `undefined` is `twoCell` (move and size). */
      readonly editAs?: string | undefined;
    };

/** What adding a picture may need from the workbook. */
export interface DrawingContext {
  /**
   * A new part: the sheet's drawing (with the relationship target from the
   * sheet), or an image with the given extension.
   */
  newPart(
    kind: 'drawing' | 'media',
    extension?: string,
  ): {
    partName: string;
    target: string;
  };
}

/** A drawing as a copy of its sheet takes it (see {@link SheetDrawing.copiedPart}). */
export interface DrawingCopy {
  readonly text: string;
  /** Each relationship, with the part an internal one leads to. */
  readonly relationships: readonly {
    readonly relationship: Relationship;
    readonly part: string | undefined;
  }[];
  /** Images not yet written (part name, bytes, content type). */
  readonly images: readonly [string, Uint8Array, string][];
  /** The chart parts it leads to, as the copy's own (see {@link ChartSource}). */
  readonly charts?: readonly ChartSource[];
}

/** A `<xdr:from>` or `<xdr:to>` read from the file, with its elements. */
interface Marker {
  readonly point: CellPoint;
  /** `<xdr:col>`, `<xdr:colOff>`, `<xdr:row>`, `<xdr:rowOff>`, when there. */
  readonly elements: ReadonlyMap<string, OutlineNode>;
  /** The axes whose elements hold markup besides their text. */
  readonly marked: ReadonlySet<'row' | 'col'>;
}

/** Where a child read from the file sits, as far as row and column edits go. */
interface Place {
  readonly kind: 'oneCell' | 'twoCell' | 'absolute';
  readonly editAs: string | undefined;
  readonly from: Marker | undefined;
  readonly to: Marker | undefined;
}

/** Where an anchor's cell points are now (absolute anchors have none). */
interface Points {
  readonly from: CellPoint;
  readonly to: CellPoint | undefined;
}

/**
 * An anchor of a form control's shape in the drawing: the elements holding
 * the cells it is drawn over, and those cells as an `<x:Anchor>` writes
 * them (offsets left at 0, which nothing reads).
 */
interface ControlAnchor {
  readonly cells: readonly OutlineNode[];
  readonly anchor: readonly number[] | undefined;
}

interface Item {
  /** The element, for children read from the file. */
  readonly node: OutlineNode | undefined;
  picture: PictureModel | undefined;
  /** Pictures inside a group on this anchor, which are listed but not edited. */
  grouped?: readonly PictureModel[];
  /**
   * The name of a shape (`<xdr:sp>`) read from the file whose text is not
   * linked to a cell, which copies like a picture.
   */
  readonly shape?: string;
  /** Relationship ids referenced inside (`r:embed`, `r:id`, …). */
  readonly refs: readonly string[];
  /** Where a child read from the file sits, or why it cannot follow rows. */
  readonly place?: Place | string;
  /**
   * The cells each anchor of a form control's shape is drawn over, for a
   * child that is one (an `mc:AlternateContent` of its own).
   */
  readonly controls?: readonly ControlAnchor[] | undefined;
  /** Those anchors once moved, in the same order. */
  movedControls?: (readonly number[])[];
  /** Its cell points once moved. */
  moved?: Points;
  /** A picture added here: its markup and image. */
  readonly added?: {
    markup: string;
    readonly embed: string;
    readonly media: string;
    readonly data: Uint8Array;
    readonly contentType: string;
    /** Its SVG twin, which Excel shows in place of the image. */
    readonly svg?: {
      readonly embed: string;
      readonly media: string;
      readonly data: Uint8Array;
      readonly contentType: string;
    };
    /** The hyperlink relationship it points at, so a rebuild keeps it. */
    readonly click?: {
      readonly id: string;
      readonly tooltip?: string | undefined;
    };
  };
}

/** The image parts written for a picture added here: its own, and an SVG twin. */
function addedFiles(item: {
  added?: {
    media: string;
    data: Uint8Array;
    contentType: string;
    svg?: { media: string; data: Uint8Array; contentType: string };
  };
}): { media: string; data: Uint8Array; contentType: string }[] {
  const added = item.added;
  if (!added) return [];
  return added.svg ? [added, added.svg] : [added];
}

interface Linked {
  readonly partName: string;
  readonly relationshipId: string;
}

/**
 * A sheet's drawing, as far as pictures go: anchors whose shape is an
 * `<xdr:pic>` holding an image (`r:embed`) or linked to one outside the
 * file (`r:link`), and the pictures inside the groups on them, which are
 * listed and read but never edited. Everything else (charts, shapes, the
 * groups themselves) is kept byte for byte and not listed, and so are
 * pictures left alone. Elements are found by namespace. A part that is not a well-formed Transitional drawing is kept
 * but cannot be edited.
 */
export class SheetDrawing {
  private readonly items = new Set<Item>();
  private readonly pictures = new Map<number, Item>();
  /**
   * Pictures inside groups, by id: listed and read, never edited. The
   * picture is held, not its anchor's item, so reading one's bytes is a
   * lookup however many are in the group.
   */
  private readonly grouped = new Map<number, PictureModel>();
  /** How many children reference each relationship id. */
  private readonly uses = new Map<string, number>();
  private text: string | undefined;
  private root: Located | undefined;
  private linked: Linked | undefined;
  private readonly readOnly: string | undefined;
  private relationships: readonly Relationship[] = [];
  /** {@link relationships} by id, built once for the list it was built from. */
  private indexed: {
    of: readonly Relationship[];
    by: Map<string, Relationship>;
  } = { of: [], by: new Map() };
  private get relationshipsById(): Map<string, Relationship> {
    if (this.indexed.of !== this.relationships)
      this.indexed = {
        of: this.relationships,
        by: new Map(this.relationships.map((r) => [r.id, r])),
      };
    return this.indexed.by;
  }

  /** Internal targets of the drawing's relationships (read and added), as part names. */
  private targets = new Map<string, string>();
  private drawingIds: RelationshipIds = new Ids();
  private maxId = 0;
  /** Every `<xdr:cNvPr id>` of the drawing: ids are unique within one. */
  private readonly shapeNumbers = new Set<number>();
  /** The cells shapes' text is linked to (`textlink`), as read. */
  private readonly links: string[] = [];
  private modified = false;
  private elementChanged = false;
  private readonly addedSheetRelationships = new Map<string, Relationship>();
  private readonly removedSheetIds = new Set<string>();
  private readonly addedRelationships = new Map<string, Relationship>();
  /** Images of pictures added here and taken off again; see {@link remove}. */
  private readonly letGo = new Map<string, [string, Uint8Array, string]>();
  private readonly removedRelationships = new Set<string>();
  private readonly removedParts = new Set<string>();
  /** Children read from the file and removed since. */
  private removedNodes: OutlineNode[] = [];
  /** Image parts that may have lost their last reference. */
  private readonly orphans = new Set<string>();

  constructor(
    drawingElement: string | undefined,
    private readonly ns: Spelling,
    sources: readonly DrawingSource[],
    private readonly sheetIds: RelationshipIds,
  ) {
    let source: DrawingSource | undefined;
    if (drawingElement) {
      const node = outline(drawingElement, 0);
      const id = Scope.of(ns)
        .enter(node.attributes)
        .relationshipAttribute(node.attributes, 'id');
      source = sources.find((s) => s.relationshipId === id);
    }
    if (source) {
      this.charts = source.charts ?? [];
      this.linked = {
        partName: source.partName,
        relationshipId: source.relationshipId,
      };
      this.relationships = source.relationships;
      this.targets = new Map(source.targets);
      this.drawingIds = new Ids(source.relationships.map((r) => r.id));
      this.read(source.text);
    }
    this.readOnly = ns.strict
      ? 'editing Strict OOXML workbooks is not supported'
      : drawingElement && !this.root
        ? 'its drawing is missing or cannot be read'
        : undefined;
  }

  private read(text: string): void {
    let node: OutlineNode;
    try {
      node = outline(text, Infinity);
    } catch {
      return;
    }
    if (node.open === node.close) {
      // An empty drawing, which Google Sheets gives every sheet: written
      // as two tags, so there is somewhere to put what is added. The part
      // itself is written anew only once something is.
      const { end } = node.open;
      const slash = text.lastIndexOf('/', end);
      this.read(`${text.slice(0, slash)}></${node.name}>${text.slice(end)}`);
      return;
    }
    const root = enter(new Map(), node);
    if (localIn(root, NS_XDR) !== 'wsDr') return;
    this.text = text;
    this.root = root;
    for (const child of children(root)) {
      const refs: string[] = [];
      this.scan(child, refs);
      this.insert(this.itemFor(child, refs));
    }
  }

  /** Collects relationship references and shape ids at every depth. */
  private scan(element: Located, refs: string[]): void {
    for (const { name, value } of element.node.attributes) {
      const colon = name.indexOf(':');
      if (colon === -1) continue;
      const uri = element.bindings.get(name.slice(0, colon));
      if (uri === NS_RELATIONSHIPS || uri === NS_RELATIONSHIPS_STRICT)
        refs.push(value);
    }
    if (localIn(element, NS_XDR) === 'sp') {
      const link = getAttribute(element.node.attributes, 'textlink');
      if (link) this.links.push(link);
    }
    if (localIn(element, NS_XDR) === 'cNvPr') {
      const id = Number(getAttribute(element.node.attributes, 'id'));
      if (Number.isInteger(id)) {
        this.maxId = Math.max(this.maxId, id);
        this.shapeNumbers.add(id);
      }
    }
    for (const child of children(element)) this.scan(child, refs);
  }

  /**
   * One child of the drawing root, with the pictures it names. A repeated
   * shape id names no picture of its own: it is kept, not listed. Group
   * children are counted with the rest, so a copy of a group whose ids were
   * not renumbered adds nothing to the list.
   */
  private itemFor(child: Located, refs: string[]): Item {
    const listed = (p: PictureModel | undefined) =>
      p && !this.pictures.has(p.id) && !this.grouped.has(p.id) ? p : undefined;
    const own = listed(this.pictureOf(child));
    const grouped: PictureModel[] = [];
    const item: Item = {
      node: child.node,
      picture: own,
      grouped,
      ...shapeOf(child),
      refs,
      controls: controlAnchors(this.text!, child),
      place: this.placeOf(child),
    };
    if (own) this.pictures.set(own.id, item);
    for (const inGroup of this.groupedOf(child)) {
      const one = listed(inGroup);
      if (!one) continue;
      grouped.push(one);
      this.grouped.set(one.id, one);
    }
    return item;
  }

  private pictureOf(anchor: Located): PictureModel | undefined {
    const parts = anchorParts(anchor);
    const pic = parts?.get('pic');
    if (!parts || !pic) return undefined;
    const placement = this.placementOf(anchor, parts);
    return placement && this.pictureAt(pic, placement);
  }

  /**
   * The pictures inside the anchor's group, with where each sits in the
   * group's box. Nested groups compose: a child's place is read in its
   * group's own child space (`chOff`/`chExt`) and carried out to the
   * outermost box. Every `<xdr:pic>` under the group is listed, as both
   * readers list it; one whose place cannot be worked out — a group that
   * turns or mirrors its children, a group with no child space or one of
   * no size, a picture with no box of its own — comes back with no `box`
   * rather than not at all.
   */
  private groupedOf(anchor: Located): PictureModel[] {
    const parts = anchorParts(anchor);
    const group = parts?.get('grpSp');
    // An anchor holds one shape, so a picture of its own leaves no group.
    if (!parts || !group || parts.has('pic')) return [];
    const placement = this.placementOf(anchor, parts);
    if (!placement) return [];
    const found: PictureModel[] = [];
    this.walkGroup(group, placement, { x: 0, y: 0, cx: 1, cy: 1 }, found);
    return found;
  }

  /**
   * Collects the pictures of one group, whose box is `box` of `outer`.
   * `box` is `undefined` once a group of the chain says nothing this can
   * be worked out from: the pictures under it are still listed, with no
   * box of their own.
   */
  private walkGroup(
    group: Located,
    outer: TopPictureAnchor,
    box: Box | undefined,
    found: PictureModel[],
  ): void {
    const space = childSpace(xfrmOf(group, 'grpSpPr'));
    for (const child of children(group)) {
      const local = localIn(child, NS_XDR);
      if (local !== 'pic' && local !== 'grpSp') continue;
      const place = offExt(xfrmOf(child, local === 'pic' ? 'spPr' : 'grpSpPr'));
      const inner: Box | undefined =
        box && space && place
          ? {
              x: box.x + ((place.x - space.x) / space.cx) * box.cx,
              y: box.y + ((place.y - space.y) / space.cy) * box.cy,
              cx: (place.cx / space.cx) * box.cx,
              cy: (place.cy / space.cy) * box.cy,
            }
          : undefined;
      if (local === 'grpSp') this.walkGroup(child, outer, inner, found);
      else {
        const picture = this.pictureAt(child, {
          kind: 'group',
          group: outer,
          box: inner,
        });
        if (picture) found.push(picture);
      }
    }
  }

  /** The anchor's own placement, whatever shape hangs on it. */
  private placementOf(
    anchor: Located,
    parts: Map<string, Located>,
  ): TopPictureAnchor | undefined {
    const kind = localIn(anchor, NS_XDR);
    const ext = parts.get('ext');
    const size = ext && this.extent(ext);
    const from = parts.get('from');
    const point = from && this.point(from);
    if (kind === 'oneCellAnchor')
      return point && size
        ? { kind: 'oneCell', from: point, ...size }
        : undefined;
    if (kind === 'twoCellAnchor') {
      const to = parts.get('to');
      const end = to && this.point(to);
      return point && end
        ? {
            kind: 'twoCell',
            from: point,
            to: end,
            editAs: getAttribute(anchor.node.attributes, 'editAs'),
          }
        : undefined;
    }
    const pos = parts.get('pos');
    const x = Number(pos && getAttribute(pos.node.attributes, 'x'));
    const y = Number(pos && getAttribute(pos.node.attributes, 'y'));
    return size && Number.isFinite(x) && Number.isFinite(y)
      ? { kind: 'absolute', x, y, ...size }
      : undefined;
  }

  /** The picture an `<xdr:pic>` holds, placed at `placement`. */
  private pictureAt(
    pic: Located,
    placement: PictureAnchor,
  ): PictureModel | undefined {
    const cNvPr = cNvPrIn(pic, 'nvPicPr');
    let embed: string | undefined;
    let link: string | undefined;
    let svgEmbed: string | undefined;
    let svgLink: string | undefined;
    for (const part of children(pic)) {
      if (localIn(part, NS_XDR) === 'blipFill') {
        const blip = children(part).find((c) => localIn(c, NS_A) === 'blip');
        embed = blip && relationshipAttribute(blip, 'embed');
        link = blip && relationshipAttribute(blip, 'link');
        // The vector twin, which names an image of its own the same way.
        const svg = blip && svgBlipOf(blip);
        svgEmbed = svg && relationshipAttribute(svg, 'embed');
        svgLink = svg && relationshipAttribute(svg, 'link');
      }
    }
    const id = Number(cNvPr && getAttribute(cNvPr.node.attributes, 'id'));
    // A picture holds its image (`r:embed`), is linked to one outside the
    // file (`r:link`), or both, which is what Excel's "Insert and Link"
    // writes; either may be the SVG twin's instead.
    const names = embed ?? link ?? svgEmbed ?? svgLink;
    if (!cNvPr || !Number.isInteger(id) || names === undefined)
      return undefined;
    return {
      id,
      name: getAttribute(cNvPr.node.attributes, 'name') ?? '',
      description: getAttribute(cNvPr.node.attributes, 'descr'),
      anchor: placement,
      // The raster is the picture; its SVG twin stands in when there is none.
      partName: this.partOf(embed) ?? this.partOf(svgEmbed),
      link: this.linkOf(link) ?? this.linkOf(svgLink),
      hyperlink: this.hyperlinkOf(cNvPr),
    };
  }

  /** Where clicking the picture goes, read from its `<a:hlinkClick>`. */
  private hyperlinkOf(cNvPr: Located): PictureLink | undefined {
    const click = children(cNvPr).find(
      (c) => localIn(c, NS_A) === 'hlinkClick',
    );
    if (!click) return undefined;
    const id = relationshipAttribute(click, 'id');
    const relationship =
      id === undefined ? undefined : this.relationshipsById.get(id);
    // Only an external hyperlink is an address; one leading into the file
    // (a place in the workbook, say) is not one this reads.
    if (
      !relationship ||
      !isExternal(relationship) ||
      relationship.type !== HYPERLINK_RELATIONSHIP
    )
      return undefined;
    const tooltip = getAttribute(click.node.attributes, 'tooltip');
    return frozenLink({
      url: relationship.target,
      ...(tooltip === undefined ? {} : { tooltip }),
    });
  }

  /** The image part a relationship id leads to, if it leads to one. */
  private partOf(id: string | undefined): string | undefined {
    return id === undefined ? undefined : this.targets.get(id);
  }

  /**
   * Where a relationship id points outside the file, if it points at an
   * image there. A `r:link` is an external image relationship; one naming
   * anything else (a part of the file, a hyperlink) is no picture's source.
   */
  private linkOf(id: string | undefined): string | undefined {
    if (id === undefined) return undefined;
    const relationship = this.relationshipsById.get(id);
    return relationship &&
      isExternal(relationship) &&
      relationship.type === IMAGE_RELATIONSHIP
      ? relationship.target
      : undefined;
  }

  /**
   * Where a child sits, for moving it with rows and columns; or why it
   * cannot move: content xcelljs cannot read (alternate content, form
   * controls), text linked to a cell, or markers that do not read.
   */
  private placeOf(child: Located): Place | string {
    const kind = localIn(child, NS_XDR);
    if (
      kind !== 'oneCellAnchor' &&
      kind !== 'twoCellAnchor' &&
      kind !== 'absoluteAnchor'
    )
      return 'its drawing holds content xcelljs cannot move (alternate content or form controls)';
    const reason = this.fixedIn(child);
    if (reason) return reason;
    if (kind === 'absoluteAnchor')
      return {
        kind: 'absolute',
        editAs: undefined,
        from: undefined,
        to: undefined,
      };
    const markers = new Map<string, Located>();
    for (const part of children(child)) {
      const local = localIn(part, NS_XDR);
      if ((local === 'from' || local === 'to') && !markers.has(local))
        markers.set(local, part);
    }
    const from = markers.get('from');
    const to = markers.get('to');
    const start = from && this.marker(from);
    const end = to && this.marker(to);
    if (!start || (kind === 'twoCellAnchor' && !end))
      return 'its drawing has an anchor whose cells do not read';
    return {
      kind: kind === 'oneCellAnchor' ? 'oneCell' : 'twoCell',
      editAs:
        kind === 'twoCellAnchor'
          ? getAttribute(child.node.attributes, 'editAs')
          : undefined,
      from: start,
      to: kind === 'twoCellAnchor' ? end : undefined,
    };
  }

  /** Why something inside an anchor cannot follow its cells, if anything. */
  private fixedIn(element: Located): string | undefined {
    const local = element.node.name.slice(element.node.name.indexOf(':') + 1);
    if (local === 'AlternateContent' || local === 'compatExt')
      return 'its drawing holds content xcelljs cannot move (alternate content or form controls)';
    for (const child of children(element)) {
      const reason = this.fixedIn(child);
      if (reason) return reason;
    }
    return undefined;
  }

  private marker(element: Located): Marker | undefined {
    const point = this.point(element);
    if (!point) return undefined;
    const elements = new Map<string, OutlineNode>();
    const marked = new Set<'row' | 'col'>();
    for (const child of children(element)) {
      const local = localIn(child, NS_XDR);
      if (
        local !== 'col' &&
        local !== 'colOff' &&
        local !== 'row' &&
        local !== 'rowOff'
      )
        continue;
      const { node } = child;
      elements.set(local, node);
      if (
        /<(?!!\[CDATA\[)/.test(
          this.text!.slice(node.open.end, node.close.start),
        )
      )
        marked.add(local.startsWith('row') ? 'row' : 'col');
    }
    return { point, elements, marked };
  }

  private extent(ext: Located): { cx: number; cy: number } | undefined {
    const cx = Number(getAttribute(ext.node.attributes, 'cx'));
    const cy = Number(getAttribute(ext.node.attributes, 'cy'));
    return Number.isFinite(cx) && Number.isFinite(cy) ? { cx, cy } : undefined;
  }

  private point(element: Located): CellPoint | undefined {
    const values = new Map<string, number>();
    for (const child of children(element)) {
      const local = localIn(child, NS_XDR);
      if (local)
        values.set(
          local,
          Number(textOf(this.text!, child.node).trim() || 'NaN'),
        );
    }
    const col = values.get('col');
    const row = values.get('row');
    const colOff = values.get('colOff') ?? 0;
    const rowOff = values.get('rowOff') ?? 0;
    if (
      !Number.isInteger(col) ||
      !Number.isInteger(row) ||
      col! < 0 ||
      row! < 0 ||
      !Number.isFinite(colOff) ||
      !Number.isFinite(rowOff)
    )
      return undefined;
    return { col: col! + 1, row: row! + 1, colOff, rowOff };
  }

  private insert(item: Item): void {
    this.items.add(item);
    if (item.picture) this.pictures.set(item.picture.id, item);

    for (const ref of new Set(item.refs))
      this.uses.set(ref, (this.uses.get(ref) ?? 0) + 1);
  }

  get isModified(): boolean {
    return this.modified;
  }

  /**
   * Where the pictures' links point inside the workbook, as the file
   * writes them (`#Sheet1!A1` is `Sheet1!A1` here). A picture's link is
   * a relationship of the drawing part, so renaming or removing a sheet
   * has to look here as well as at the cells' links.
   */
  internalLinks(): string[] {
    const places: string[] = [];
    for (const r of this.currentRelationships())
      if (isInternalLink(r)) places.push(r.target.slice(1));
    return places;
  }

  /** Rewrites where those links point, after a sheet has been renamed. */
  mapInternalLinks(rename: (place: string) => string): void {
    const moved = (target: string) => {
      const place = rename(target.slice(1));
      return place === target.slice(1) ? undefined : `#${place}`;
    };
    const changes = new Map<string, string>();
    for (const r of this.currentRelationships()) {
      if (!isInternalLink(r)) continue;
      const target = moved(r.target);
      if (target !== undefined) changes.set(r.id, target);
    }
    if (changes.size === 0) return;
    const now = new Map<string, string>();
    this.relationships = this.relationships.map((r) => {
      const target = changes.get(r.id);
      if (target === undefined) return r;
      now.set(r.target, target);
      return { ...r, target };
    });
    for (const [id, target] of changes) {
      const added = this.addedRelationships.get(id);
      if (!added) continue;
      now.set(added.target, target);
      this.addedRelationships.set(id, { ...added, target });
    }
    // The pictures were read with the old address on them; they name it
    // rather than the relationship, so the address is what matches.
    const moveLink = (picture: PictureModel): PictureModel => {
      const url = picture.hyperlink && now.get(picture.hyperlink.url);
      return url === undefined
        ? picture
        : { ...picture, hyperlink: frozenLink({ ...picture.hyperlink!, url }) };
    };
    for (const item of this.items) {
      if (item.picture) item.picture = moveLink(item.picture);
      // The pictures inside a group are listed from the item and looked
      // up by id, and both hold the same models.
      if (item.grouped) item.grouped = item.grouped.map(moveLink);
    }
    for (const [id, picture] of this.grouped)
      this.grouped.set(id, moveLink(picture));
    this.modified = true;
  }

  /** The pictures, in drawing order. */
  list(): PictureModel[] {
    const pictures: PictureModel[] = [];
    for (const item of this.items) {
      if (item.picture) pictures.push(item.picture);
      if (item.grouped) pushAll(pictures, item.grouped);
    }
    return pictures;
  }

  /** A picture's image: the bytes of one added here, else its part name. */
  /** The part holding a picture's bytes, whether or not it was added here. */
  imagePartOf(id: number): string | undefined {
    return (this.pictures.get(id)?.picture ?? this.grouped.get(id))?.partName;
  }

  image(id: number): Uint8Array | string | undefined {
    const item = this.pictures.get(id);
    const partName = (item?.picture ?? this.grouped.get(id))?.partName;
    return (
      item?.added?.data ??
      (partName && this.carried.get(partName)?.[0]) ??
      partName
    );
  }

  /** The chart parts the drawing relates to (see {@link ChartSource}). */
  private charts: readonly ChartSource[] = [];

  /**
   * Images a copy's drawing took from pictures added to its original and
   * not yet written (by part name: bytes, content type), written with it.
   */
  private readonly carried = new Map<string, [Uint8Array, string]>();

  /**
   * How many of the drawing's relationships lead to each carried image, so
   * that {@link carried} holds those still in use and no more (see
   * {@link forget}).
   */
  private readonly carriedUses = new Map<string, number>();

  /**
   * Forgets the carried image a removed relationship led to once nothing
   * leads to it, so a picture added later under the same name is not taken
   * for it.
   */
  private forget(partName: string): void {
    const left = (this.carriedUses.get(partName) ?? 0) - 1;
    if (left > 0) {
      this.carriedUses.set(partName, left);
      return;
    }
    this.carriedUses.delete(partName);
    this.carried.delete(partName);
  }

  /** The drawing's relationships now: those read and not removed, and those added. */
  private currentRelationships(): Relationship[] {
    return [
      ...this.relationships.filter((r) => !this.removedRelationships.has(r.id)),
      ...this.addedRelationships.values(),
    ];
  }

  /**
   * Says why the drawing cannot be copied with its sheet (see
   * {@link copiedPart}), or `undefined`: one that cannot be read, shapes
   * whose text is linked to cells, and relationships other than images and
   * hyperlinks (charts and the like, whose parts would have to be copied).
   * Nothing is changed.
   */
  checkSheetCopy(): string | undefined {
    if (this.readOnly) return this.readOnly;
    if (!this.linked) return undefined;
    if (this.links.length > 0)
      return 'its drawing has shapes whose text is linked to cells, which copying cannot carry yet';
    for (const r of this.currentRelationships()) {
      if (r.type === IMAGE_RELATIONSHIP || r.type === HYPERLINK_RELATIONSHIP)
        continue;
      // A chart is copied into a part of its own (see {@link chartCopies}).
      if (r.type === CHART_RELATIONSHIP) {
        const chart = this.charts.find((c) => c.relationshipId === r.id);
        if (!chart) return 'a chart part of its drawing cannot be read';
        const reason = chartRefusal(chart.text);
        if (reason) return reason;
        if (
          chart.relationships.some(
            (own) => !own.part || !copiedChartPart(own.relationship.type),
          )
        )
          return 'a chart of it relates to parts xcelljs does not model, which copying cannot carry yet';
        continue;
      }
      return 'its drawing relates to other parts (embedded objects, ActiveX controls, …), which copying cannot carry yet';
    }
    return undefined;
  }

  /**
   * The chart parts a copy of the sheet needs of its own, by the
   * relationship leading to each (see {@link ChartSource}); the copy's
   * drawing takes them through {@link copiedPart}. Check with
   * {@link checkSheetCopy} first.
   */
  chartCopies(): readonly ChartSource[] {
    const ids = new Set(
      this.currentRelationships()
        .filter((r) => r.type === CHART_RELATIONSHIP)
        .map((r) => r.id),
    );
    return this.charts.filter((c) => ids.has(c.relationshipId));
  }

  /**
   * What a copy of the sheet gets for its drawing (see {@link addCopy}):
   * the drawing's text as it is now, its relationships (internal ones with
   * the part they lead to, so the copy shares its images) and the images of
   * pictures added here; `undefined` without a drawing. Form control
   * shapes (`a14:compatExt`) take the numbers `shapeIds` gives them, so
   * they still name the copy's own VML shapes. Check with
   * {@link checkSheetCopy} first.
   */
  copiedPart(shapeIds?: ReadonlyMap<number, number>): DrawingCopy | undefined {
    if (!this.linked) return undefined;
    const images: [string, Uint8Array, string][] = [...this.carried].map(
      ([partName, [data, contentType]]) => [partName, data, contentType],
    );
    for (const item of this.items)
      for (const file of addedFiles(item))
        images.push([file.media, file.data, file.contentType]);
    return {
      text: renumberControls(this.serialize(), shapeIds ?? new Map()),
      relationships: this.currentRelationships().map((relationship) => ({
        relationship,
        part: this.targets.get(relationship.id),
      })),
      images,
    };
  }

  /**
   * Gives a sheet without a drawing (a copy, just added) another sheet's
   * drawing (see {@link copiedPart}): a new part with the same children and
   * relationships (leading to the same images), its relationship and
   * `<drawing>`.
   */
  addCopy(copy: DrawingCopy, context: DrawingContext): void {
    const { partName, target } = context.newPart('drawing');
    const relationshipId = this.sheetIds.allocate();
    this.addedSheetRelationships.set(relationshipId, {
      id: relationshipId,
      type: DRAWING_RELATIONSHIP,
      target,
    });
    this.removedParts.delete(partName);
    this.linked = { partName, relationshipId };
    this.relationships = copy.relationships.map(({ relationship, part }) =>
      part
        ? { ...relationship, target: relativeTarget(partName, part) }
        : relationship,
    );
    this.targets = new Map();
    for (const { relationship, part } of copy.relationships)
      if (part) this.targets.set(relationship.id, part);
    this.drawingIds = new Ids(this.relationships.map((r) => r.id));
    this.charts = copy.charts ?? [];
    this.read(copy.text);
    for (const [media, data, contentType] of copy.images)
      this.carried.set(media, [data, contentType]);
    // Counted by the relationships leading to them; one no relationship
    // leads to is no picture's (its pictures went before the copy).
    for (const { part } of copy.relationships)
      if (part !== undefined && this.carried.has(part))
        this.carriedUses.set(part, (this.carriedUses.get(part) ?? 0) + 1);
    for (const media of this.carried.keys())
      if (!this.carriedUses.has(media)) this.carried.delete(media);
    this.elementChanged = true;
    this.modified = true;
  }

  /**
   * Adds a picture and returns its id. The sheet gets a drawing when it has
   * none; an existing one (say with charts) takes the picture.
   */
  add(
    image: {
      data: Uint8Array;
      type: ImageType;
      svg?: Uint8Array;
      /** An image part of the workbook's to show, instead of a new one. */
      part?: string | undefined;
    },
    anchor: NewAnchor,
    name: string | undefined,
    description: string | undefined,
    context: DrawingContext,
    hyperlink?: PictureLink | undefined,
  ): number {
    if (this.readOnly)
      throw new WriteError(
        `cannot change pictures on this sheet: ${this.readOnly}`,
      );
    // Before anything changes: the next shape id must be one.
    if (Math.max(this.maxId, 1) + 1 > MAX_SHAPE_ID)
      throw new WriteError(
        `cannot add a picture: its drawing has shape ids up to ${MAX_SHAPE_ID}`,
      );
    if (!this.linked) {
      const { partName, target } = context.newPart('drawing');
      const relationshipId = this.sheetIds.allocate();
      this.addedSheetRelationships.set(relationshipId, {
        id: relationshipId,
        type: DRAWING_RELATIONSHIP,
        target,
      });
      this.removedParts.delete(partName);
      this.linked = { partName, relationshipId };
      this.relationships = [];
      this.targets = new Map();
      this.drawingIds = new Ids();
      this.read(
        `${XML_DECLARATION}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}" xmlns:r="${NS_RELATIONSHIPS}"></xdr:wsDr>`,
      );

      this.elementChanged = true;
    }
    const format = IMAGE_FORMATS[image.type];
    // A part the workbook already holds shows the same bytes to every
    // picture naming it; writing them there again changes nothing.
    const media =
      image.part ?? context.newPart('media', format.extension).partName;
    const relationshipId = this.drawingIds.allocate();
    this.addedRelationships.set(relationshipId, {
      id: relationshipId,
      type: IMAGE_RELATIONSHIP,
      target: relativeTarget(this.linked.partName, media),
    });
    this.orphans.delete(media);
    this.carried.delete(media);
    this.carriedUses.delete(media);
    this.targets.set(relationshipId, media);
    // An SVG twin is a second image part, which the picture names in an
    // extension of its blip; Excel writes one the same way.
    let svg;
    if (image.svg) {
      const part = context.newPart('media', SVG_FORMAT.extension).partName;
      const id = this.drawingIds.allocate();
      this.addedRelationships.set(id, {
        id,
        type: IMAGE_RELATIONSHIP,
        target: relativeTarget(this.linked.partName, part),
      });
      this.orphans.delete(part);
      this.carried.delete(part);
      this.carriedUses.delete(part);
      this.targets.set(id, part);
      svg = {
        embed: id,
        media: part,
        data: image.svg,
        contentType: SVG_FORMAT.contentType,
      };
    }
    // Where it is linked to: an external relationship of the drawing's,
    // which the picture names in `<a:hlinkClick>`.
    let click;
    if (hyperlink) {
      const id = this.drawingIds.allocate();
      this.addedRelationships.set(id, {
        id,
        type: HYPERLINK_RELATIONSHIP,
        target: hyperlink.url,
        targetMode: 'External',
      });
      click = { id, tooltip: hyperlink.tooltip };
    }
    // Excel numbers shapes from 2.
    const id = this.freeId();
    const picture: PictureModel = {
      id,
      name: name ?? `Picture ${id}`,
      description,
      link: undefined,
      hyperlink,
      anchor:
        anchor.kind === 'oneCell'
          ? anchor
          : {
              kind: 'twoCell',
              from: anchor.from,
              to: anchor.to,
              editAs: anchor.editAs,
            },
      partName: media,
    };
    this.insert({
      node: undefined,
      picture,
      refs: [
        relationshipId,
        ...(svg ? [svg.embed] : []),
        ...(click ? [click.id] : []),
      ],
      added: {
        markup: this.anchorMarkup(
          picture,
          anchor,
          relationshipId,
          svg?.embed,
          click,
        ),
        embed: relationshipId,
        media,
        data: image.data,
        contentType: format.contentType,
        ...(svg ? { svg } : {}),
        ...(click ? { click } : {}),
      },
    });
    this.modified = true;
    return id;
  }

  /** Removes a picture; returns whether there was one with that id. */
  remove(id: number): boolean {
    const item = this.pictures.get(id);
    if (!item) {
      // Removing one would mean rewriting the group's transform around the
      // rest; the whole anchor is kept as it is instead.
      if (this.grouped.has(id))
        throw new WriteError(
          `picture ${id} is inside a group, which xcelljs does not edit`,
        );
      return false;
    }
    if (this.readOnly)
      throw new WriteError(
        `cannot change pictures on this sheet: ${this.readOnly}`,
      );
    this.items.delete(item);
    this.pictures.delete(id);
    if (item.node) this.removedNodes.push(item.node);
    // Its bytes are still written: a background or another picture may
    // be showing the same part, and the writer drops a part only where
    // nothing names it.
    for (const file of addedFiles(item))
      this.letGo.set(file.media, [file.media, file.data, file.contentType]);
    for (const ref of new Set(item.refs)) {
      const left = this.uses.get(ref)! - 1;
      this.uses.set(ref, left);
      if (left > 0) continue;
      // An earlier write may already have put an added one in the package.
      this.addedRelationships.delete(ref);
      this.removedRelationships.add(ref);
      // Whatever it led to (the image, an SVG twin) may be referenced no more.
      const target = this.targets.get(ref);
      if (target) {
        this.orphans.add(target);
        this.forget(target);
      }
    }
    if (this.items.size === 0) {
      const linked = this.linked!;
      this.addedSheetRelationships.delete(linked.relationshipId);
      this.removedSheetIds.add(linked.relationshipId);
      this.removedParts.add(linked.partName);
      this.linked = undefined;
      this.root = undefined;
      this.text = undefined;
      this.removedNodes = [];
      this.elementChanged = true;
    }
    this.modified = true;
    return true;
  }

  /**
   * The formulas shapes take their text from (`textlink`, a reference
   * like `Data!$A$1`), on any sheet. They stay as written: an edit moving
   * the cells they name is refused.
   */
  textLinks(): readonly string[] {
    return this.links;
  }

  /**
   * Says why the anchors on rows or columns `first` to `last` along the
   * axis cannot be copied `d` further on once `insert` has made room for
   * the copies (`first` and `last` are where the originals are then), or
   * `undefined`. Pictures are copied (see {@link copy}); charts and shapes
   * cannot be yet, nor shapes whose text is linked to a cell, nor pictures
   * that do not move with their cells, whose
   * markers hold markup, that the insert grows over the copies (Excel then
   * leaves them out), or whose copies would leave the sheet (Excel cuts
   * them). Nothing is changed.
   */
  checkCopy(
    insert: AxisEdit,
    first: number,
    last: number,
    d: number,
  ): string | undefined {
    if (this.readOnly) return this.readOnly;
    const { axis } = insert;
    const noun = axis === 'row' ? 'row' : 'column';
    let ids = 0;
    for (const item of this.items) {
      // A form control shape is copied by its VML shape, not here.
      if (item.controls) continue;
      const now = this.current(item);
      if (typeof now === 'string') return now;
      // Absolute anchors are on no cells.
      if (!now.points) continue;
      const plan = moveAnchor(now.points, insert, now.editAs);
      // What the insert refuses, it says itself.
      if (!('from' in plan)) continue;
      const [lo, hi] = span(plan, axis);
      if (lo > last || hi < first) continue;
      const at = formatAddress(now.points.from);
      if (!item.picture && item.shape === undefined)
        return `the chart, group or linked shape anchored at ${at} is on the copied cells, and copying cannot carry it yet`;
      const what = item.picture
        ? `the picture "${item.picture.name}" anchored at ${at}`
        : `the shape "${item.shape}" anchored at ${at}`;
      if (now.editAs === 'absolute')
        return `${what} does not move with its cells, and copying cannot carry it yet`;
      if (
        now.place &&
        (now.place.from!.marked.has(axis) || now.place.to?.marked.has(axis))
      )
        return `${what} has cells that hold markup, which copying it would lose`;
      if (lo <= last + d && hi >= first + d)
        return `the copies would land on ${what}, which the insert would grow over them`;
      const end = plan.to ? along(plan.to, axis)[0] : lo;
      if (lo + d < 1)
        return `the copy of ${what} would start before the sheet's first ${noun}`;
      if (end + d > lastOf(axis))
        return `the copy of ${what} would go past the sheet's end`;
      ids += item.node ? shapeIds(enter(this.root!.bindings, item.node)) : 1;
    }
    // Shape ids are unsigned 32-bit numbers, the copies' after the last.
    if (Math.max(this.maxId, 1) + ids > MAX_SHAPE_ID)
      return `the copies would need shape ids past ${MAX_SHAPE_ID}`;
    return undefined;
  }

  /**
   * Copies the pictures on rows or columns `first` to `last` along `axis`
   * `d` further on, as Excel's paste does: each picture with any of its
   * cells there, whole, both points moved by `d`, keeping its name, size
   * and image (the image relationship is shared). A copy of a picture read
   * from the file keeps its markup with a shape id of its own. Check with
   * {@link checkCopy} first.
   */
  copy(axis: 'row' | 'col', first: number, last: number, d: number): void {
    // In their originals' order: markup of read ones, items of added ones.
    const copies: (string | Item)[] = [];
    for (const item of [...this.items]) {
      const now = this.current(item);
      if (
        (!item.picture && item.shape === undefined) ||
        typeof now === 'string' ||
        !now.points
      )
        continue;
      const [lo, hi] = span(now.points, axis);
      if (lo > last || hi < first) continue;
      const moved = (point: CellPoint) => {
        const [index, offset] = along(point, axis);
        return placed(point, axis, index + d, offset);
      };
      const points = {
        from: moved(now.points.from),
        to: now.points.to && moved(now.points.to),
      };
      const id = this.freeId();
      this.modified = true;
      // Shapes are read ones, copied as written.
      if (!item.added) {
        copies.push(this.cloneOf(item, points, id));
        continue;
      }
      const anchor = item.picture!.anchor as Exclude<
        TopPictureAnchor,
        { kind: 'absolute' }
      >;
      const picture: PictureModel = {
        ...item.picture!,
        id,
        anchor:
          anchor.kind === 'oneCell'
            ? { ...anchor, from: points.from }
            : { ...anchor, from: points.from, to: points.to! },
      };
      copies.push({
        node: undefined,
        picture,
        refs: item.refs,
        added: {
          ...item.added,
          markup: this.anchorMarkup(
            picture,
            picture.anchor as NewAnchor,
            item.added.embed,
            item.added.svg?.embed,
            item.added.click,
          ),
        },
      });
    }
    // The read ones are put in the text, which is read once.
    const markup = copies.filter((c) => typeof c === 'string').join('');
    const read = markup ? this.append(markup) : [];
    let next = 0;
    for (const copy of copies)
      this.insert(typeof copy === 'string' ? read[next++]! : copy);
  }

  /**
   * Copies the drawing's shape for each form control of `copies` (the
   * shape id it names now, and the one its copy took) `d` rows or columns
   * on, as Excel's paste does: the markup as it stands, over the cells the
   * copy is drawn on, naming the VML shape the copy has of its own.
   */
  copyControls(
    axis: 'row' | 'col',
    d: number,
    copies: ReadonlyMap<number, { shapeId: number; name: string }>,
  ): void {
    const markup: string[] = [];
    for (const item of [...this.items]) {
      const anchors = item.controls;
      if (!anchors || !item.node) continue;
      // A control's shape always names its VML shape; that is what makes
      // it one (see `controlAnchors`).
      const spid = this.controlShapeId(item)!;
      const copy = copies.get(spid);
      if (!copy) continue;
      const to = copy.shapeId;
      // The shape names its VML shape by number where it can; ids are
      // unique within a drawing, so a taken one is stepped past.
      // The shape and its VML shape share the number: Excel reads the two
      // as one by it, so the VML side keeps clear of the drawing's ids
      // (see {@link shapeIds}).
      this.shapeNumbers.add(to);
      this.maxId = Math.max(this.maxId, to);
      const base = item.node.open.start;
      const text = this.text!;
      const edits: Edit[] = [];
      const moved = axis === 'col' ? [0, 2] : [1, 3];
      anchors.forEach((anchor, at) => {
        const now = item.movedControls?.[at] ?? anchor.anchor;
        anchor.cells.forEach((cell, i) => {
          if (!moved.includes(i)) return;
          edits.push({
            start: cell.open.end - base,
            end: cell.close.start - base,
            text: String(now![CONTROL_ORDER[i]!]! + d),
          });
        });
      });
      // The shape the copy names, in the drawing and in the VML part.
      const rebased = (edit: Edit): Edit => ({
        ...edit,
        start: edit.start - base,
        end: edit.end - base,
      });
      const visit = (element: Located): void => {
        if (localIn(element, NS_XDR) === 'cNvPr') {
          const compat = findCompatExt(element);
          if (!compat) {
            // Another shape of the block (a markup compatibility fallback):
            // it needs an id of its own too.
            edits.push(
              rebased(
                tagEdit(text, element.node, [['id', String(this.freeId())]]),
              ),
            );
            return;
          }
          edits.push(
            rebased(
              tagEdit(text, element.node, [
                ['id', String(to)],
                ['name', copy.name],
              ]),
            ),
          );
          edits.push(
            rebased(tagEdit(text, compat.node, [['spid', `_x0000_s${to}`]])),
          );
          return;
        }
        for (const child of children(element)) visit(child);
      };
      visit(enter(this.root!.bindings, item.node));
      markup.push(splice(text.slice(base, item.node.close.end), edits));
      this.modified = true;
    }
    for (const item of this.append(markup.join(''))) this.insert(item);
  }

  /** A shape id no shape of the drawing has: ids are unique within one. */
  private freeId(): number {
    const id = (this.maxId = Math.max(this.maxId, 1) + 1);
    this.shapeNumbers.add(id);
    return id;
  }

  /** Every shape id the drawing uses, which a form control's copy keeps clear of. */
  shapeIds(): ReadonlySet<number> {
    return this.shapeNumbers;
  }

  /** The VML shapes the drawing's form control shapes name. */
  controlShapeIds(): number[] {
    const ids: number[] = [];
    for (const item of this.items) {
      if (!item.controls || !item.node) continue;
      ids.push(this.controlShapeId(item)!);
    }
    return ids;
  }

  /** The VML shape a read form control's drawing shape names. */
  private controlShapeId(item: Item): number | undefined {
    let found: number | undefined;
    const visit = (element: Located): void => {
      if (localIn(element, NS_XDR) === 'cNvPr') {
        found ??= findCompatExt(element)?.id;
        return;
      }
      for (const child of children(element)) visit(child);
    };
    visit(enter(this.root!.bindings, item.node!));
    return found;
  }

  /** The markup of a read child at other cell points, with shape id `id`. */
  private cloneOf(item: Item, points: Points, id: number): string {
    const node = item.node!;
    const place = item.place as Place;
    const base = node.open.start;
    const text = this.text!;
    const edits: Edit[] = [];
    const fill = (marker: Marker, point: CellPoint) => {
      const values: [string, number, number][] = [
        ['col', marker.point.col - 1, point.col - 1],
        ['colOff', marker.point.colOff, point.colOff],
        ['row', marker.point.row - 1, point.row - 1],
        ['rowOff', marker.point.rowOff, point.rowOff],
      ];
      for (const [local, before, after] of values) {
        if (before === after) continue;
        // An offset that changes was not 0, so its element is there.
        const element = marker.elements.get(local)!;
        edits.push({
          start: element.open.end - base,
          end: element.close.start - base,
          text: String(after),
        });
      }
    };
    fill(place.from!, points.from);
    if (place.to) fill(place.to, points.to!);
    // Every shape id in it is new (the first is `id`), and connections
    // inside a group follow theirs.
    const ids = new Map<string, string>();
    const connections: OutlineNode[] = [];
    const visit = (element: Located) => {
      if (localIn(element, NS_XDR) === 'cNvPr') {
        const now = ids.size === 0 ? id : (this.maxId = this.maxId + 1);
        ids.set(getAttribute(element.node.attributes, 'id')!, String(now));
        const open = element.node.open;
        edits.push({
          start: open.start - base,
          end: open.end - base,
          text: editTag(text.slice(open.start, open.end), [
            ['id', String(now)],
          ]),
        });
      }
      const local = localIn(element, NS_A);
      if (local === 'stCxn' || local === 'endCxn')
        connections.push(element.node);
      for (const child of children(element)) visit(child);
    };
    visit(enter(this.root!.bindings, node));
    for (const { open, attributes } of connections) {
      const to = ids.get(getAttribute(attributes, 'id')!)!;
      edits.push({
        start: open.start - base,
        end: open.end - base,
        text: editTag(text.slice(open.start, open.end), [['id', to]]),
      });
    }
    return splice(text.slice(base, node.close.end), edits);
  }

  /**
   * Puts read markup after every child and returns it read as children of
   * its own, in order, for {@link insert}. The children before keep their
   * places in the text.
   */
  private append(markup: string): Item[] {
    const at = this.root!.node.close.start;
    const text = this.text!.slice(0, at) + markup + this.text!.slice(at);
    this.text = text;
    this.root = enter(new Map(), outline(text, Infinity));
    const items: Item[] = [];
    for (const child of children(this.root)) {
      if (child.node.open.start < at) continue;
      const refs: string[] = [];
      this.scan(child, refs);
      items.push(this.itemFor(child, refs));
    }
    return items;
  }

  /** Where a child's cell points are now, and how it may follow its cells. */
  private current(item: Item):
    | {
        points: Points | undefined;
        editAs: string | undefined;
        place: Place | undefined;
      }
    | string {
    if (item.added) {
      const anchor = item.picture!.anchor as NewAnchor;
      return {
        points: item.moved ?? {
          from: anchor.from,
          to: anchor.kind === 'twoCell' ? anchor.to : undefined,
        },
        editAs: undefined,
        place: undefined,
      };
    }
    const place = item.place!;
    if (typeof place === 'string') return place;
    return {
      points:
        item.moved ??
        (place.from && { from: place.from.point, to: place.to?.point }),
      editAs: place.editAs,
      place,
    };
  }

  /**
   * Says why a row or column edit cannot move the drawing's anchors, or
   * `undefined`. Nothing is changed.
   */
  checkShift(edit: AxisEdit): string | undefined {
    if (this.readOnly) return this.readOnly;
    for (const item of this.items) {
      if (item.controls) {
        for (const [i, { anchor }] of item.controls.entries()) {
          const now = item.movedControls?.[i] ?? anchor;
          if (!now)
            return 'its drawing has a form control shape with no anchor xcelljs can read';
          if (!movedAnchorCells(now, edit))
            return 'it would push a form control shape of its drawing off the sheet';
        }
        continue;
      }
      const now = this.current(item);
      if (typeof now === 'string') return now;
      const { points, editAs, place } = now;
      // Absolute anchors stay where they are.
      if (!points) continue;
      const plan = moveAnchor(points, edit, editAs);
      if ('refused' in plan) return plan.refused;
      if ('removed' in plan) {
        if (!item.picture)
          return 'it would delete a chart or shape in its drawing, which xcelljs cannot do yet';
        continue;
      }
      if (!place) continue;
      const changed = (marker: Marker | undefined, to: CellPoint | undefined) =>
        marker !== undefined &&
        marker.marked.has(edit.axis) &&
        !samePoint(marker.point, to!, edit.axis);
      if (changed(place.from, plan.from) || changed(place.to, plan.to))
        return `its drawing has an anchor at ${formatAddress(points.from)} whose cells hold markup that moving it would lose`;
    }
    return undefined;
  }

  /**
   * Moves the drawing's anchors with their cells (see {@link moveAnchor});
   * pictures whose cells are all deleted go. Check with {@link checkShift}
   * first.
   */
  shift(edit: AxisEdit): void {
    const removed: number[] = [];
    for (const item of this.items) {
      if (item.controls) {
        // A form control shape moves with the cell it starts on and keeps
        // the cells it spans (see {@link movedAnchorCells}).
        const now = item.controls.map(
          ({ anchor }, i) => item.movedControls?.[i] ?? anchor!,
        );
        const moved = now.map((anchor) => movedAnchorCells(anchor, edit)!);
        if (moved.some((to, i) => to.join() !== now[i]!.join())) {
          item.movedControls = moved;
          this.modified = true;
        }
        continue;
      }
      const now = this.current(item) as Exclude<
        ReturnType<SheetDrawing['current']>,
        string
      >;
      if (!now.points) continue;
      // Refusals were ruled out by checkShift.
      const plan = moveAnchor(now.points, edit, now.editAs) as
        Points | { readonly removed: true };
      if ('removed' in plan) {
        removed.push(item.picture!.id);
        continue;
      }
      if (
        samePoint(plan.from, now.points.from, edit.axis) &&
        (!plan.to || samePoint(plan.to, now.points.to!, edit.axis))
      )
        continue;
      item.moved = plan;
      const picture = item.picture;
      if (picture) {
        const anchor = picture.anchor as Exclude<
          TopPictureAnchor,
          { kind: 'absolute' }
        >;
        item.picture = {
          ...picture,
          anchor:
            anchor.kind === 'oneCell'
              ? { ...anchor, from: plan.from }
              : { ...anchor, from: plan.from, to: plan.to! },
        };
      }
      // The pictures in a group follow the anchor the group hangs on; where
      // each sits inside it is a fraction, so only that anchor changes.
      if (item.grouped?.length)
        item.grouped = item.grouped.map((inGroup) => {
          const anchor = inGroup.anchor as GroupedPictureAnchor;
          const group = anchor.group as Exclude<
            TopPictureAnchor,
            { kind: 'absolute' }
          >;
          const moved: PictureModel = {
            ...inGroup,
            anchor: {
              ...anchor,
              group:
                group.kind === 'oneCell'
                  ? { ...group, from: plan.from }
                  : { ...group, from: plan.from, to: plan.to! },
            },
          };
          this.grouped.set(moved.id, moved);
          return moved;
        });
      if (item.added)
        item.added.markup = this.anchorMarkup(
          item.picture!,
          item.picture!.anchor as NewAnchor,
          item.added.embed,
          item.added.svg?.embed,
          item.added.click,
        );
      this.modified = true;
    }
    for (const id of removed) this.remove(id);
  }

  /** A new anchor's markup, with the prefixes the drawing's root binds or its own. */
  private anchorMarkup(
    picture: PictureModel,
    anchor: NewAnchor,
    embed: string,
    svg?: string,
    hyperlink?: { readonly id: string; readonly tooltip?: string | undefined },
  ): string {
    const bindings = this.root!.bindings;
    const prefixFor = (uri: string) => {
      for (const [prefix, bound] of bindings) if (bound === uri) return prefix;
      return undefined;
    };
    const found = {
      xdr: prefixFor(NS_XDR),
      a: prefixFor(NS_A),
      r: [...bindings].find(
        ([p, u]) => p !== '' && u === NS_RELATIONSHIPS,
      )?.[0],
    };
    // Missing ones are declared on the anchor, under names not taken above.
    const taken = new Set(Object.values(found));
    let declarations = '';
    const declare = (wanted: string, uri: string) => {
      let name = wanted;
      for (let n = 2; taken.has(name); n++) name = `${wanted}${n}`;
      taken.add(name);
      declarations += ` xmlns:${name}="${uri}"`;
      return name;
    };
    const p = {
      // The root is an xdr element, so its namespace is bound.
      xdr: found.xdr!,
      a: found.a ?? declare('a', NS_A),
      r: found.r ?? declare('r', NS_RELATIONSHIPS),
    };
    // The SVG blip declares its own namespace, as Office does, so the name
    // must not be one this markup already uses for another namespace: inside
    // that element the relationship prefix has to keep its meaning.
    let svgPrefix = 'asvg';
    for (let n = 2; taken.has(svgPrefix); n++) svgPrefix = `asvg${n}`;
    const x = (local: string) => (p.xdr ? `${p.xdr}:${local}` : local);
    const a = (local: string) => (p.a ? `${p.a}:${local}` : local);
    const point = (tag: string, at: CellPoint) =>
      `<${x(tag)}><${x('col')}>${at.col - 1}</${x('col')}><${x('colOff')}>${Math.round(at.colOff)}</${x('colOff')}>` +
      `<${x('row')}>${at.row - 1}</${x('row')}><${x('rowOff')}>${Math.round(at.rowOff)}</${x('rowOff')}></${x(tag)}>`;
    const tag = anchor.kind === 'oneCell' ? 'oneCellAnchor' : 'twoCellAnchor';
    // Left off where it is `twoCell`, which is what a missing one means.
    const editAs =
      anchor.kind === 'twoCell' && anchor.editAs !== undefined
        ? ` editAs="${escapeAttribute(anchor.editAs)}"`
        : '';
    let xml = `<${x(tag)}${editAs}${declarations}>${point('from', anchor.from)}`;
    if (anchor.kind === 'oneCell')
      xml += `<${x('ext')} cx="${Math.round(anchor.cx)}" cy="${Math.round(anchor.cy)}"/>`;
    else xml += point('to', anchor.to);
    const description =
      picture.description === undefined
        ? ''
        : ` descr="${escapeAttribute(picture.description)}"`;
    // `<a:hlinkClick>` is CT_NonVisualDrawingProps's first child, so the
    // start tag can no longer close itself where there is one.
    const click =
      hyperlink === undefined
        ? ''
        : `<${a('hlinkClick')} ${p.r}:id="${hyperlink.id}"` +
          (hyperlink.tooltip === undefined
            ? ''
            : ` tooltip="${escapeAttribute(hyperlink.tooltip)}"`) +
          '/>';
    const nonVisual =
      `<${x('cNvPr')} id="${picture.id}" name="${escapeAttribute(picture.name)}"${description}` +
      (click ? `>${click}</${x('cNvPr')}>` : '/>');
    xml +=
      `<${x('pic')}><${x('nvPicPr')}>${nonVisual}` +
      `<${x('cNvPicPr')}><${a('picLocks')} noChangeAspect="1"/></${x('cNvPicPr')}></${x('nvPicPr')}>` +
      `<${x('blipFill')}><${a('blip')} ${p.r}:embed="${embed}"` +
      (svg === undefined
        ? '/>'
        : `><${a('extLst')}><${a('ext')} uri="${SVG_EXTENSION}">` +
          `<${svgPrefix}:svgBlip xmlns:${svgPrefix}="${NS_ASVG}" ${p.r}:embed="${svg}"/>` +
          `</${a('ext')}></${a('extLst')}></${a('blip')}>`) +
      `<${a('stretch')}><${a('fillRect')}/></${a('stretch')}></${x('blipFill')}>` +
      `<${x('spPr')}><${a('prstGeom')} prst="rect"><${a('avLst')}/></${a('prstGeom')}></${x('spPr')}></${x('pic')}>` +
      `<${x('clientData')}/></${x(tag)}>`;
    return xml;
  }

  /** Part names in use: the drawing and images added here. */
  partNames(): string[] {
    const names = new Set<string>();
    if (this.linked) names.add(this.linked.partName);
    for (const item of this.items)
      for (const file of addedFiles(item)) names.add(file.media);
    for (const media of this.carried.keys()) names.add(media);
    return [...names];
  }

  /** Relationships to add to and remove from the sheet's `.rels`. */
  relationshipChanges(): {
    added: Relationship[];
    removed: ReadonlySet<string>;
  } {
    return {
      added: [...this.addedSheetRelationships.values()],
      removed: this.removedSheetIds,
    };
  }

  /**
   * What to write: the drawing (text) and its relationships, new images
   * (bytes, content type); parts to remove; and images that may have lost
   * their last reference, to remove once nothing in the package targets them.
   */
  partChanges(): {
    drawing:
      | { partName: string; text: string; relationships: Relationship[] }
      | undefined;
    images: [string, Uint8Array, string][];
    /** Images of pictures taken off again, written only where nothing else writes that name. */
    spare: [string, Uint8Array, string][];
    removed: string[];
    orphans: string[];
  } {
    // Copies share their original's image: each is written once.
    const media = new Map<string, [string, Uint8Array, string]>();
    for (const [partName, [data, contentType]] of this.carried)
      media.set(partName, [partName, data, contentType]);
    for (const item of this.items)
      for (const file of addedFiles(item))
        media.set(file.media, [file.media, file.data, file.contentType]);
    const images = [...media.values()];
    const spare = [...this.letGo]
      .filter(([partName]) => !media.has(partName))
      .map(([, file]) => file);
    return {
      spare,
      drawing: this.linked && {
        partName: this.linked.partName,
        text: this.serialize(),
        relationships: [
          ...this.relationships.filter(
            (r) => !this.removedRelationships.has(r.id),
          ),
          ...this.addedRelationships.values(),
        ],
      },
      images,
      removed: [...this.removedParts],
      orphans: [...this.orphans],
    };
  }

  private serialize(): string {
    const text = this.text!;
    const root = this.root!.node;
    const edits: Edit[] = this.removedNodes.map((node) => ({
      start: node.open.start,
      end: node.close.end,
      text: '',
    }));
    for (const item of this.items) {
      if (item.movedControls) {
        item.controls!.forEach(({ cells, anchor }, i) => {
          const to = item.movedControls![i]!;
          cells.forEach((node, c) => {
            // The cells are written `from` then `to`, each a column and a row.
            const at = (c >> 1) * 4 + (c % 2) * 2;
            if (to[at] === anchor![at]) return;
            edits.push({
              start: node.open.end,
              end: node.close.start,
              text: String(to[at]),
            });
          });
        });
        continue;
      }
      if (!item.moved || item.added) continue;
      const place = item.place as Place;
      const fill = (marker: Marker, point: CellPoint) => {
        const values: [string, number, number][] = [
          ['col', marker.point.col - 1, point.col - 1],
          ['colOff', marker.point.colOff, point.colOff],
          ['row', marker.point.row - 1, point.row - 1],
          ['rowOff', marker.point.rowOff, point.rowOff],
        ];
        for (const [local, before, after] of values) {
          if (before === after) continue;
          // An offset that changes was not 0, so its element is there.
          const node = marker.elements.get(local)!;
          edits.push({
            start: node.open.end,
            end: node.close.start,
            text: String(after),
          });
        }
      };
      fill(place.from!, item.moved.from);
      if (place.to) fill(place.to, item.moved.to!);
    }
    // In drawing order: pictures added here go after the children before
    // them, which copies read later (appended to the text) come after.
    let added = '';
    for (const item of this.items) {
      if (item.added) added += item.added.markup;
      else if (added) {
        const at = item.node!.open.start;
        edits.push({ start: at, end: at, text: added });
        added = '';
      }
    }
    edits.push({ start: root.close.start, end: root.close.start, text: added });
    return splice(text, edits);
  }

  /**
   * The new `<drawing>` markup when it changed: `''` to remove it,
   * `undefined` to leave it as it is.
   */
  drawingElement(): string | undefined {
    if (!this.elementChanged) return undefined;
    if (!this.linked) return '';
    const scope = Scope.of(this.ns);
    const element = scope.element('drawing');
    return `<${element.open}${scope.relationshipAttributeMarkup(element, 'id', this.linked.relationshipId)}/>`;
  }
}

/** The SVG twin inside a blip's extension list, if it has one. */
function svgBlipOf(blip: Located): Located | undefined {
  for (const child of children(blip)) {
    if (localIn(child, NS_A) !== 'extLst') continue;
    for (const ext of children(child)) {
      if (getAttribute(ext.node.attributes, 'uri') !== SVG_EXTENSION) continue;
      const svg = children(ext).find((c) => localIn(c, NS_ASVG) === 'svgBlip');
      if (svg) return svg;
    }
  }
  return undefined;
}

function relationshipAttribute(
  element: Located,
  local: string,
): string | undefined {
  for (const { name, value } of element.node.attributes) {
    const colon = name.indexOf(':');
    if (colon === -1 || name.slice(colon + 1) !== local) continue;
    const uri = element.bindings.get(name.slice(0, colon));
    if (uri === NS_RELATIONSHIPS || uri === NS_RELATIONSHIPS_STRICT)
      return value;
  }
  return undefined;
}

/**
 * An anchor's picture or shape properties (`pic` > `nvPicPr` > `cNvPr`,
 * `sp` > `nvSpPr` > `cNvPr`).
 */
/** A box inside a group's, each side a fraction of it. */
interface Box {
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
}

/** An anchor's children by local name, the first of each; `undefined` if it is no anchor. */
function anchorParts(anchor: Located): Map<string, Located> | undefined {
  const kind = localIn(anchor, NS_XDR);
  if (
    kind !== 'oneCellAnchor' &&
    kind !== 'twoCellAnchor' &&
    kind !== 'absoluteAnchor'
  )
    return undefined;
  const parts = new Map<string, Located>();
  for (const child of children(anchor)) {
    const local = localIn(child, NS_XDR);
    if (local !== undefined && !parts.has(local)) parts.set(local, child);
  }
  return parts;
}

/** A shape's own `cNvPr`, under the non-visual properties it keeps it in. */
function cNvPrIn(shape: Located, nonVisual: string): Located | undefined {
  const nv = children(shape).find((c) => localIn(c, NS_XDR) === nonVisual);
  return nv && children(nv).find((c) => localIn(c, NS_XDR) === 'cNvPr');
}

/** A shape's `a:xfrm`, under `spPr` or `grpSpPr`. */
function xfrmOf(shape: Located, properties: string): Located | undefined {
  const pr = children(shape).find((c) => localIn(c, NS_XDR) === properties);
  return pr && children(pr).find((c) => localIn(c, NS_A) === 'xfrm');
}

function pointOf(xfrm: Located | undefined, local: string): Box | undefined {
  const element =
    xfrm && children(xfrm).find((c) => localIn(c, NS_A) === local);
  if (!element) return undefined;
  const value = (name: string) =>
    Number(getAttribute(element.node.attributes, name));
  const [x, y, cx, cy] = [value('x'), value('y'), value('cx'), value('cy')];
  return { x, y, cx, cy };
}

/** A shape's place in its group's child space: `off` and `ext` together. */
function offExt(xfrm: Located | undefined): Box | undefined {
  const off = pointOf(xfrm, 'off');
  const ext = pointOf(xfrm, 'ext');
  if (!off || !ext) return undefined;
  const box = { x: off.x, y: off.y, cx: ext.cx, cy: ext.cy };
  return Object.values(box).every((v) => Number.isFinite(v)) ? box : undefined;
}

/**
 * The child space a group maps into its box (`chOff`/`chExt`), or
 * `undefined` when it has none to map from: no transform, a side of no
 * length to divide by, or a turn or mirror that moves the children.
 */
function childSpace(xfrm: Located | undefined): Box | undefined {
  if (!xfrm) return undefined;
  const attributes = xfrm.node.attributes;
  if (
    Number(getAttribute(attributes, 'rot') ?? 0) !== 0 ||
    isTrue(getAttribute(attributes, 'flipH')) ||
    isTrue(getAttribute(attributes, 'flipV'))
  )
    return undefined;
  const off = pointOf(xfrm, 'chOff');
  const ext = pointOf(xfrm, 'chExt');
  if (!off || !ext) return undefined;
  const space = { x: off.x, y: off.y, cx: ext.cx, cy: ext.cy };
  return Object.values(space).every((v) => Number.isFinite(v)) &&
    space.cx !== 0 &&
    space.cy !== 0
    ? space
    : undefined;
}

function cNvPrOf(anchor: Located): Located | undefined {
  for (const [shape, nonVisual] of [
    ['sp', 'nvSpPr'],
    ['grpSp', 'nvGrpSpPr'],
  ]) {
    const element = children(anchor).find((c) => localIn(c, NS_XDR) === shape);
    const cNvPr = element && cNvPrIn(element, nonVisual!);
    if (cNvPr) return cNvPr;
  }
  return undefined;
}

/** The largest shape id (`cNvPr id` is an unsigned 32-bit number). */
const MAX_SHAPE_ID = 4_294_967_295;

/** How many shape ids (`cNvPr`) an element holds, at any depth. */
function shapeIds(element: Located): number {
  let count = localIn(element, NS_XDR) === 'cNvPr' ? 1 : 0;
  for (const child of children(element)) count += shapeIds(child);
  return count;
}

/**
 * Whether a group (`<xdr:grpSp>`) copies as its shapes do: it holds only
 * shapes without linked text, pictures, connectors and groups, each with
 * a shape id, and its connectors join shapes in it.
 */
function copiedGroup(group: Located | undefined): boolean {
  if (!group) return false;
  const ids = new Set<string>();
  const joined: string[] = [];
  let fits = true;
  const visit = (element: Located, shape: boolean) => {
    const local = localIn(element, NS_XDR);
    if (shape) {
      if (
        local !== 'sp' &&
        local !== 'pic' &&
        local !== 'cxnSp' &&
        local !== 'grpSp'
      )
        fits = false;
      else if (
        local === 'sp' &&
        getAttribute(element.node.attributes, 'textlink')
      )
        fits = false;
    }
    if (local === 'cNvPr') {
      const id = getAttribute(element.node.attributes, 'id');
      if (id === undefined || !Number.isInteger(Number(id))) fits = false;
      else ids.add(id);
    }
    const connection = localIn(element, NS_A);
    if (connection === 'stCxn' || connection === 'endCxn')
      joined.push(getAttribute(element.node.attributes, 'id') ?? '');
    // A group's children past its own properties are shapes.
    for (const child of children(element)) {
      const name = localIn(child, NS_XDR);
      visit(
        child,
        local === 'grpSp' && name !== 'nvGrpSpPr' && name !== 'grpSpPr',
      );
    }
  };
  visit(group, false);
  return fits && joined.every((id) => ids.has(id));
}

/**
 * `{ shape: name }` for a cell anchor holding a shape (`<xdr:sp>`) with a
 * shape id and no text linked to a cell (`textlink`, which Excel's paste may
 * point elsewhere), else nothing.
 */
function shapeOf(anchor: Located): { shape?: string } {
  const kind = localIn(anchor, NS_XDR);
  if (kind !== 'twoCellAnchor' && kind !== 'oneCellAnchor') return {};
  const sp = children(anchor).find((c) => localIn(c, NS_XDR) === 'sp');
  const group = children(anchor).find((c) => localIn(c, NS_XDR) === 'grpSp');
  if (sp ? getAttribute(sp.node.attributes, 'textlink') : !copiedGroup(group))
    return {};
  const cNvPr = cNvPrOf(anchor);
  if (
    !cNvPr ||
    !Number.isInteger(Number(getAttribute(cNvPr.node.attributes, 'id')))
  )
    return {};
  return { shape: getAttribute(cNvPr.node.attributes, 'name') ?? '' };
}

/**
 * The rows or columns an anchor covers along an axis: from its start to
 * its end, an end at the very start of a cell (offset 0) ending the cells
 * before it (as in {@link moveAnchor}).
 */
function span(points: Points, axis: 'row' | 'col'): [number, number] {
  const [first] = along(points.from, axis);
  if (!points.to) return [first, first];
  const [last, offset] = along(points.to, axis);
  return [first, Math.max(first, offset === 0 ? last - 1 : last)];
}

const lastOf = (axis: 'row' | 'col') =>
  axis === 'row' ? MAX_ROWS : MAX_COLUMNS;

/** A point's index and offset along an axis. */
function along(point: CellPoint, axis: 'row' | 'col'): [number, number] {
  return axis === 'row' ? [point.row, point.rowOff] : [point.col, point.colOff];
}

function placed(
  point: CellPoint,
  axis: 'row' | 'col',
  index: number,
  offset: number,
): CellPoint {
  return axis === 'row'
    ? { ...point, row: index, rowOff: offset }
    : { ...point, col: index, colOff: offset };
}

function samePoint(a: CellPoint, b: CellPoint, axis: 'row' | 'col'): boolean {
  const [i, o] = along(a, axis);
  const [j, p] = along(b, axis);
  return i === j && o === p;
}

/**
 * Where an anchor's cell points go when rows or columns are inserted or
 * deleted, as Excel moves them (checked against Excel): a point
 * moves with its cell, and one in deleted cells goes to the
 * start of the cell after them. An end point at the very start of a cell
 * (offset 0) ends the cells before it, so it follows the last of them:
 * cells inserted right after the anchor do not grow it. A two-cell anchor
 * whose cells are all deleted is `'removed'`. One that keeps its size as
 * cells change (`editAs="oneCell"`) may only move whole, and one that stays
 * put (`editAs="absolute"`) may not move; otherwise, or when a point would
 * be pushed off the sheet, says why it cannot follow.
 */
export function moveAnchor(
  points: Points,
  edit: AxisEdit,
  editAs: string | undefined,
): Points | { readonly removed: true } | { readonly refused: string } {
  const { axis } = edit;
  const deleted = (i: number) =>
    edit.count < 0 && i >= edit.at && i < edit.at - edit.count;
  const start = (point: CellPoint): CellPoint | undefined => {
    const [i, offset] = along(point, axis);
    const moved = shiftIndex(i, edit);
    if (moved !== undefined) return placed(point, axis, moved, offset);
    return deleted(i) ? placed(point, axis, edit.at, 0) : undefined;
  };
  const end = (point: CellPoint): CellPoint | undefined => {
    const [i, offset] = along(point, axis);
    // (An end at the top of row 1 is the start too, moved with it above.)
    if (offset !== 0) return start(point);
    const before = shiftIndex(i - 1, edit);
    if (before !== undefined)
      return before === lastOf(axis)
        ? undefined
        : placed(point, axis, before + 1, 0);
    return deleted(i - 1) ? placed(point, axis, edit.at, 0) : undefined;
  };
  const { from, to } = points;
  const what = `the drawing anchored at ${formatAddress(from)}`;
  if (to) {
    const [i, o] = along(from, axis);
    const [j, p] = along(to, axis);
    if (j < i || (j === i && p < o))
      return { refused: `${what} ends before it starts` };
    // No size along the axis: both points are one, and move as one.
    if (j === i && p === o) {
      const point = start(from);
      if (!point) return { refused: `it would push ${what} off the sheet` };
      if (editAs === 'absolute' && !samePoint(point, from, axis))
        return {
          refused: `${what} does not size with its cells, and xcelljs cannot place it after this edit yet`,
        };
      return { from: point, to: placed(to, axis, ...along(point, axis)) };
    }
  }
  if (to) {
    const [first] = along(from, axis);
    const [last, offset] = along(to, axis);
    const covered = Math.max(first, offset === 0 ? last - 1 : last);
    if (deleted(first) && deleted(covered)) {
      if (editAs === 'oneCell' || editAs === 'absolute')
        return {
          refused: `it would delete ${what}, which does not size with its cells`,
        };
      return { removed: true };
    }
  }
  const moved = { from: start(from), to: to && end(to) };
  if (!moved.from || (to && !moved.to))
    return { refused: `it would push ${what} off the sheet` };
  if (editAs === 'absolute' || editAs === 'oneCell') {
    const same = (a: CellPoint, b: CellPoint) =>
      along(a, axis)[1] === along(b, axis)[1] &&
      along(a, axis)[0] - along(b, axis)[0] ===
        along(moved.from!, axis)[0] - along(from, axis)[0];
    const whole = same(moved.from, from) && same(moved.to!, to!);
    const still =
      samePoint(moved.from, from, axis) && samePoint(moved.to!, to!, axis);
    if (editAs === 'absolute' ? !still : !whole)
      return {
        refused: `${what} does not size with its cells, and xcelljs cannot place it after this edit yet`,
      };
  }
  return moved as Points;
}

/**
 * A drawing's text with every form control shape numbered afresh: the
 * `a14:compatExt` naming its VML shape takes the number `shapeIds` gives,
 * and so does the `xdr:cNvPr` around it, unless a shape of the drawing
 * already has that id (ids are unique within a drawing), in which case it
 * takes the next free one. Connectors naming a control (`a:stCxn`,
 * `a:endCxn`) name it by its new id. A shape the copy has not got is
 * refused.
 */
/**
 * The anchors of a form control's shape, or `undefined` when the child is
 * none: Excel writes each in an `mc:AlternateContent` of its own, with a
 * `a14:compatExt` naming the VML shape it belongs to.
 */
function controlAnchors(
  text: string,
  child: Located,
): ControlAnchor[] | undefined {
  if (localIn(child, NS_XDR) !== undefined) return undefined;
  let found = false;
  const anchors: ControlAnchor[] = [];
  const visit = (element: Located): void => {
    const local = localIn(element, NS_XDR);
    if (local === 'cNvPr') {
      if (findCompatExt(element)) found = true;
      return;
    }
    if (local === 'twoCellAnchor' || local === 'oneCellAnchor')
      anchors.push(anchorCellsOf(text, element));
    for (const item of children(element)) visit(item);
  };
  visit(child);
  return found ? anchors : undefined;
}

/** The cells an anchor is drawn over, read as an `<x:Anchor>` writes them. */
function anchorCellsOf(text: string, element: Located): ControlAnchor {
  const cells: OutlineNode[] = [];
  const anchor = [0, 0, 0, 0, 0, 0, 0, 0];
  let corner = 0;
  for (const side of children(element)) {
    const local = localIn(side, NS_XDR);
    if (local !== 'from' && local !== 'to') continue;
    for (const part of children(side)) {
      const name = localIn(part, NS_XDR);
      const at =
        name === 'col' ? corner * 4 : name === 'row' ? corner * 4 + 2 : -1;
      if (at === -1) continue;
      const value = Number(textOf(text, part.node).trim());
      if (!Number.isInteger(value) || value < 0)
        return { cells: [], anchor: undefined };
      anchor[at] = value;
      cells.push(part.node);
    }
    corner += 1;
  }
  // One corner (a `oneCellAnchor`) is a shape of no size here.
  if (cells.length === 2) {
    anchor[4] = anchor[0]!;
    anchor[6] = anchor[2]!;
  } else if (cells.length !== 4) return { cells: [], anchor: undefined };
  return { cells, anchor };
}

/** Where each cell of a control's anchor sits in its eight numbers. */
const CONTROL_ORDER = [0, 2, 4, 6];

function renumberControls(
  text: string,
  shapeIds: ReadonlyMap<number, number>,
): string {
  // Nothing to find without one, and a drawing may be large. An element
  // name cannot be spelt with character references, so this is exact.
  if (!text.includes('compatExt')) return text;
  /** Every `<xdr:cNvPr>`, with the VML shape id under it, if it has one. */
  const shapes: { element: Located; compat: CompatExt | undefined }[] = [];
  /** Every `<a:stCxn>` and `<a:endCxn>`: the shape a connector is tied to. */
  const connections: OutlineNode[] = [];
  const visit = (element: Located): void => {
    if (localIn(element, NS_XDR) === 'cNvPr') {
      shapes.push({ element, compat: findCompatExt(element) });
      return;
    }
    const local = localIn(element, NS_A);
    if (local === 'stCxn' || local === 'endCxn') connections.push(element.node);
    for (const child of children(element)) visit(child);
  };
  visit(enter(new Map(), outline(text, Number.MAX_SAFE_INTEGER)));
  // The ids of everything else in the drawing, which no copy may take.
  const taken = new Set<number>();
  for (const { element, compat } of shapes) {
    if (compat) continue;
    const id = Number(getAttribute(element.node.attributes, 'id'));
    if (Number.isInteger(id)) taken.add(id);
  }
  const edits: Edit[] = [];
  /** The id each control shape had, and the one it took. */
  const renamed = new Map<number, number>();
  for (const { element, compat } of shapes) {
    if (!compat) continue;
    const to = shapeIds.get(compat.id);
    if (to === undefined)
      throw new WriteError(
        `its drawing has a form control shape (${compat.spid}) its VML drawing has not got`,
      );
    let id = to;
    while (taken.has(id)) id++;
    taken.add(id);
    const was = Number(getAttribute(element.node.attributes, 'id'));
    if (Number.isInteger(was)) renamed.set(was, id);
    edits.push(tagEdit(text, element.node, [['id', String(id)]]));
    edits.push(tagEdit(text, compat.node, [['spid', `_x0000_s${to}`]]));
  }
  // A connector tied to a control follows it to its new id; one tied to
  // anything else is left alone.
  for (const node of connections) {
    const to = renamed.get(Number(getAttribute(node.attributes, 'id')));
    if (to !== undefined) edits.push(tagEdit(text, node, [['id', String(to)]]));
  }
  return splice(text, edits);
}

/** A `<a14:compatExt>` and the VML shape id it names. */
interface CompatExt {
  readonly node: OutlineNode;
  readonly spid: string;
  readonly id: number;
}

/** The `a14:compatExt` under a `<xdr:cNvPr>`, with the shape id it names. */
function findCompatExt(element: Located): CompatExt | undefined {
  for (const child of children(element)) {
    if (localIn(child, NS_A14) === 'compatExt') {
      const written = getAttribute(child.node.attributes, 'spid');
      const spid = written && decodeNumericReferences(written);
      const match = spid && /^_x0000_s(\d+)$/.exec(spid);
      if (match) return { node: child.node, spid, id: Number(match[1]) };
      continue;
    }
    const found = findCompatExt(child);
    if (found) return found;
  }
  return undefined;
}

/** Whether a relationship is a picture link into the workbook itself. */
function isInternalLink(relationship: Relationship): boolean {
  return (
    relationship.type === HYPERLINK_RELATIONSHIP &&
    isExternal(relationship) &&
    relationship.target.startsWith('#')
  );
}
