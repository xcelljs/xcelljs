import type {
  CellPoint,
  NewAnchor,
  PictureModel,
  TopPictureAnchor,
} from '../codec/drawing';
import type { PictureLink } from '../codec/hyperlinks';
import type { ImageType } from '../codec/image-info';
import type { WorksheetPart } from '../codec/worksheet';

import { EMU_PER_PIXEL } from '../codec/drawing';
import { checkPictureLink, frozenLink } from '../codec/hyperlinks';
import { imageInfo, looksLikeSvg } from '../codec/image-info';
import {
  MAX_COLUMNS,
  MAX_ROWS,
  formatAddress,
  parseAddress,
  parseRange,
} from '../model/address';
import { WriteError, XcellError } from '../util/errors';
import { assertXmlText } from '../xml';

/** A picture to put on a sheet. */
export interface ImageInput {
  /** PNG, JPEG, GIF or BMP data. */
  readonly data: Uint8Array;
  /**
   * The same picture drawn as an SVG, which Excel shows in place of
   * `data` where it can (that is how Excel writes one itself: the raster
   * image stays as what everything else shows). It must be an XML document
   * whose root element is `<svg>` in the SVG namespace and closes; its text
   * is not read, so entities it declares in a doctype are left alone.
   */
  readonly svg?: Uint8Array;
  /**
   * A cell (`'B2'`) for the picture's top-left corner, at its own size or
   * `width` × `height`; a range (`'B2:E10'`) the picture stretches over; or
   * the two points it is pinned between, as {@link ImageEntry.anchor} gives
   * them back — a cell and an offset into it, so that a picture can start
   * and end partway through a cell.
   */
  readonly at: string | { readonly from: PointInput; readonly to: PointInput };
  /**
   * How a picture between two points or over a range follows its cells:
   * `'twoCell'` (move and size, the default), `'oneCell'` (move), or
   * `'absolute'`.
   */
  readonly editAs?: 'twoCell' | 'oneCell' | 'absolute';
  /**
   * Size in pixels (with a cell). Missing ones come from the image at 96 DPI,
   * keeping its proportions when one is given.
   */
  readonly width?: number;
  readonly height?: number;
  /** Offset into the cell, in pixels (with a cell). */
  readonly offset?: { readonly x?: number; readonly y?: number };
  /** The picture's name (default `Picture N`). */
  readonly name?: string;
  /** Alternative text. */
  readonly description?: string;
  /**
   * Where clicking the picture goes. A place in the workbook is written
   * as a fragment of the address, the way Excel writes `'#Sheet1!A1'`.
   */
  readonly hyperlink?: PictureLink;
  /**
   * An image part the workbook already holds (or is about to write),
   * which this picture shows rather than taking a part of its own —
   * one picture standing in several places is one part, as Excel
   * writes it. `data` is still the bytes, which go to that part.
   */
  readonly part?: string;
}

/** A point to pin a picture to: a cell and an offset into it, in pixels. */
export interface PointInput {
  readonly cell: string;
  readonly x?: number;
  readonly y?: number;
}

/** A point on the grid: a cell and an offset into it, in pixels. */
export interface CellPosition {
  readonly cell: string;
  readonly x: number;
  readonly y: number;
}

/** Where a picture of its own sits. Pixels are at 96 DPI. */
export type TopImageAnchor =
  | {
      /** At a cell, with a fixed size. */
      readonly type: 'oneCell';
      readonly from: CellPosition;
      readonly width: number;
      readonly height: number;
    }
  | {
      /** Between two points of the grid. */
      readonly type: 'twoCell';
      readonly from: CellPosition;
      readonly to: CellPosition;
      /** How it follows its cells: `'twoCell'` (move and size), `'oneCell'` (move), `'absolute'`. */
      readonly editAs: string;
    }
  | {
      /** At a position on the sheet, with a fixed size. */
      readonly type: 'absolute';
      readonly x: number;
      readonly y: number;
      readonly width: number;
      readonly height: number;
    };

/**
 * Where a picture inside a group sits: the anchor the group hangs on, and
 * the picture's place in the group's box as fractions of it — 0 at the
 * group's top left, 1 at its bottom right — where the file places it at
 * all. A picture whose group says nothing this can be worked out from is
 * here all the same, with no `box`.
 *
 * It is not given in cells, because it cannot be worked out from the file
 * alone: how much of a column a fraction covers depends on the screen the
 * workbook is read on, not just on its fonts.
 *
 * A picture turned inside its group is given by the box it is turned in,
 * as a picture of its own is given by its anchor rather than by the corners
 * turning puts it on.
 */
export interface GroupedImageAnchor {
  readonly type: 'group';
  readonly group: TopImageAnchor;
  /**
   * `undefined` where the file does not place the picture in a box that
   * can be worked out: a group of the chain that turns or mirrors its
   * children, one with no child space or one of no size, or a picture
   * with no box of its own. The picture is on the sheet all the same,
   * and `group` still says where its group is.
   */
  readonly box?:
    | {
        readonly x: number;
        readonly y: number;
        readonly width: number;
        readonly height: number;
      }
    | undefined;
}

/**
 * Where a picture sits: at a cell, between two of them, or at a place on
 * the sheet — in pixels at 96 DPI — or inside a group, where its place is
 * given as fractions of the group's box instead, or not given at all.
 */
export type ImageAnchor = TopImageAnchor | GroupedImageAnchor;

/**
 * A picture on a sheet, including one inside a group (its anchor says so).
 * Charts and shapes are not listed.
 */
export interface ImageEntry {
  /** The id {@link Worksheet.removeImage} and {@link Worksheet.imageData} take. */
  readonly id: number;
  readonly name: string;
  readonly description: string | undefined;
  readonly anchor: ImageAnchor;
  /**
   * Where Excel loads the picture from (`r:link`), as the file writes it,
   * for a picture linked to one outside the workbook; the SVG twin's own
   * link when only it has one. Its bytes are not in the file, so
   * {@link Worksheet.imageData} has none to give unless the picture also
   * holds a copy (Excel's "Insert and Link"). Optional, so an entry written
   * by hand needs no `link`.
   */
  readonly link?: string | undefined;
  /**
   * The package part holding the picture's bytes
   * (`/xl/media/image1.png`), or `undefined` for one that is only linked.
   * Two pictures showing the same part name it the same.
   */
  readonly part?: string | undefined;
  /** Where clicking it goes, for a picture that is linked. */
  readonly hyperlink?: PictureLink | undefined;
}

const px = (emu: number) => emu / EMU_PER_PIXEL;

function position(point: CellPoint): CellPosition {
  return {
    cell: formatAddress({ row: point.row, col: point.col }),
    x: px(point.colOff),
    y: px(point.rowOff),
  };
}

/** The pictures of a sheet, in drawing order, as both readers list them. */
export function readImages(part: WorksheetPart): ImageEntry[] {
  return part.drawing.list().map(toImageEntry);
}

export function toImageEntry(picture: PictureModel): ImageEntry {
  const a = picture.anchor;
  if (a.kind === 'group')
    return {
      id: picture.id,
      name: picture.name,
      description: picture.description,
      anchor: {
        type: 'group',
        group: topAnchor(a.group),
        box: a.box && {
          x: a.box.x,
          y: a.box.y,
          width: a.box.cx,
          height: a.box.cy,
        },
      },
      link: picture.link,
      part: picture.partName,
      hyperlink: picture.hyperlink,
    };
  return {
    id: picture.id,
    name: picture.name,
    description: picture.description,
    anchor: topAnchor(a),
    link: picture.link,
    part: picture.partName,
    hyperlink: picture.hyperlink,
  };
}

function topAnchor(a: TopPictureAnchor): TopImageAnchor {
  return a.kind === 'oneCell'
    ? {
        type: 'oneCell',
        from: position(a.from),
        width: px(a.cx),
        height: px(a.cy),
      }
    : a.kind === 'twoCell'
      ? {
          type: 'twoCell',
          from: position(a.from),
          to: position(a.to),
          editAs: a.editAs ?? 'twoCell',
        }
      : {
          type: 'absolute',
          x: px(a.x),
          y: px(a.y),
          width: px(a.cx),
          height: px(a.cy),
        };
}

/** Checks a picture to add and works out its type and anchor. */
export function planImage(input: ImageInput): {
  image: {
    data: Uint8Array;
    type: ImageType;
    svg?: Uint8Array;
    part?: string | undefined;
  };
  anchor: NewAnchor;
  name: string | undefined;
  description: string | undefined;
  hyperlink: PictureLink | undefined;
} {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('an image must be an object');
  // Each is read once, so that what is checked is what is written.
  const { data, svg, at, width, height, offset, name, description, part } =
    input;
  const link = input.hyperlink;
  if (part !== undefined && typeof part !== 'string')
    throw new TypeError('an image part must be a string');
  // A copy of its own, frozen, as the image bytes are copied: what the
  // caller does with their object afterwards must not change the file,
  // and what a read hands back must not look changed when it is not.
  let hyperlink: PictureLink | undefined;
  if (link !== undefined) {
    if (typeof link !== 'object' || link === null)
      throw new TypeError('an image hyperlink must be an object');
    hyperlink = frozenLink(link);
    checkPictureLink('an image hyperlink', hyperlink);
  }
  const editAs = checkEditAs(input.editAs);
  if (!(data instanceof Uint8Array))
    throw new TypeError('image data must be a Uint8Array');
  const info = imageInfo(data);
  if (svg !== undefined) {
    if (!(svg instanceof Uint8Array))
      throw new TypeError('image svg must be a Uint8Array');
    if (!looksLikeSvg(svg))
      throw new WriteError('the svg of an image must be an SVG document');
  }
  for (const [field, value] of [
    ['name', name],
    ['description', description],
  ] as const) {
    if (value === undefined) continue;
    if (typeof value !== 'string')
      throw new TypeError(`an image ${field} must be a string`);
    assertXmlText(value);
  }
  if (typeof at !== 'string' && (typeof at !== 'object' || at === null))
    throw new TypeError(
      'at must be a cell ("B2"), a range ("B2:E10") or { from, to }',
    );
  // A copy of its own: the caller may reuse the buffer before the image is
  // written (a Node.js Buffer's slice() would share its memory).
  const copy = new Uint8Array(data);
  const vector = svg === undefined ? undefined : new Uint8Array(svg);
  const plan = (anchor: NewAnchor) => ({
    image: {
      data: copy,
      type: info.type,
      ...(vector ? { svg: vector } : {}),
      ...(part === undefined ? {} : { part }),
    },
    anchor,
    name,
    description,
    hyperlink,
  });
  if (typeof at !== 'string') {
    // The two points a picture is pinned between, as a read gives them
    // back: `to` is where it ends, which is a point like any other.
    if (width !== undefined || height !== undefined || offset !== undefined)
      throw new WriteError(
        'a picture pinned between two points takes its size from them: give width, height and offset with a cell only',
      );
    return plan({
      kind: 'twoCell',
      from: point('from', at.from),
      to: point('to', at.to),
      ...(editAs === undefined ? {} : { editAs }),
    });
  }
  const cell = parseAddress(at);
  if (!cell) {
    const range = parseRange(at);
    if (!range) throw new XcellError(`invalid cell or range: ${at}`);
    if (width !== undefined || height !== undefined || offset !== undefined)
      throw new WriteError(
        'a picture over a range takes its size from the cells: give width, height and offset with a cell only',
      );
    // The far corner is the start of the cell after the range.
    if (range.right === MAX_COLUMNS || range.bottom === MAX_ROWS)
      throw new WriteError(
        `a picture over ${at} would end past the sheet's last column or row`,
      );
    return plan({
      kind: 'twoCell',
      from: { col: range.left, row: range.top, colOff: 0, rowOff: 0 },
      to: { col: range.right + 1, row: range.bottom + 1, colOff: 0, rowOff: 0 },
      ...(editAs === undefined ? {} : { editAs }),
    });
  }
  const size = (field: string, value: number | undefined) => {
    if (value === undefined) return undefined;
    if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0)
      throw new TypeError(`${field} must be a positive number of pixels`);
    return value;
  };
  const w = size('width', width);
  const h = size('height', height);
  const shown = {
    width: w ?? (h === undefined ? info.width : (info.width * h) / info.height),
    height:
      h ?? (w === undefined ? info.height : (info.height * w) / info.width),
  };
  const shift = (field: string, value: number | undefined) => {
    if (value === undefined) return 0;
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0)
      throw new TypeError(`offset.${field} must be zero or more pixels`);
    return emu(`offset.${field}`, value);
  };
  if (offset !== undefined && (typeof offset !== 'object' || offset === null))
    throw new TypeError('offset must be { x?, y? }');
  if (editAs !== undefined)
    throw new WriteError(
      'editAs says how a picture follows the cells it is pinned between: give it with a range or two points',
    );
  return plan({
    kind: 'oneCell',
    from: {
      col: cell.col,
      row: cell.row,
      colOff: shift('x', offset?.x),
      rowOff: shift('y', offset?.y),
    },
    cx: emu('width', shown.width),
    cy: emu('height', shown.height),
  });
}

const EDIT_AS = ['twoCell', 'oneCell', 'absolute'];

function checkEditAs(given: unknown): string | undefined {
  if (given === undefined) return undefined;
  if (typeof given !== 'string' || !EDIT_AS.includes(given))
    throw new TypeError(`editAs must be one of ${EDIT_AS.join(', ')}`);
  return given;
}

/** One end of a picture pinned between two points. */
function point(field: string, given: PointInput): CellPoint {
  if (typeof given !== 'object' || given === null)
    throw new TypeError(`${field} must be { cell, x?, y? }`);
  const cell = parseAddress(given.cell);
  if (!cell) throw new XcellError(`invalid cell: ${String(given.cell)}`);
  const shift = (name: 'x' | 'y') => {
    const value = given[name];
    if (value === undefined) return 0;
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0)
      throw new TypeError(`${field}.${name} must be zero or more pixels`);
    return emu(`${field}.${name}`, value);
  };
  return {
    col: cell.col,
    row: cell.row,
    colOff: shift('x'),
    rowOff: shift('y'),
  };
}

/** DrawingML's largest coordinate (ST_Coordinate, ST_PositiveCoordinate), in EMUs. */
const MAX_COORDINATE = 27_273_042_316_900;

/** Pixels as whole EMUs, refused past what DrawingML can hold. */
function emu(field: string, pixels: number): number {
  const value = Math.round(pixels * EMU_PER_PIXEL);
  if (!(value <= MAX_COORDINATE))
    throw new WriteError(
      `${field} is too large: ${pixels} pixels is past DrawingML's limit`,
    );
  return value;
}
