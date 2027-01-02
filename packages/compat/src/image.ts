import type {
  ImageEntry,
  ImageInput,
  PictureLink,
  PointInput,
} from '@xcelljs/core';

import type { DeepReadonly } from './frozen';

import { XcellError, columnName, parseAddress } from '@xcelljs/core';

import { readPathNow } from './files';
import { deepFreeze, lazy } from './frozen';

/** A picture added to a workbook (ExcelJS 4.4.0 `Image`). */
export interface ImageLike {
  buffer?: Uint8Array | ArrayBuffer;
  base64?: string;
  /** The path of a file, read when the picture is added. */
  filename?: string;
  extension?: string;
}

/** A corner of a picture, in whole or fractional columns and rows from A1. */
export interface AnchorLike {
  /** Zero-based, so `A1` is `{col: 0, row: 0}`; `1.5` is halfway into B. */
  col?: number;
  row?: number;
  /** The same corner as the file writes it: a cell and an offset in EMUs. */
  nativeCol?: number;
  nativeColOff?: number;
  nativeRow?: number;
  nativeRowOff?: number;
  /** How large the cell is, in EMUs; only read, as ExcelJS's getters are. */
  readonly colWidth?: number;
  readonly rowHeight?: number;
}

/** Where a picture goes (ExcelJS 4.4.0 `ImageRange` / `ImagePosition`). */
export interface ImageRangeLike {
  tl?: AnchorLike;
  br?: AnchorLike;
  ext?: { width?: number; height?: number };
  editAs?: string;
  hyperlinks?: HyperlinksLike;
}

/** Where clicking a picture goes, as ExcelJS names it. */
export interface HyperlinksLike {
  hyperlink?: string;
  tooltip?: string;
}

/** A picture of a sheet, as `ws.getImages()` gives it. */
export interface ImageModel {
  readonly type: 'image';
  readonly imageId: number;
  readonly range: DeepReadonly<ImageRangeLike>;
}

/**
 * The picture bytes a workbook holds, by the id `addImage` gave out. A
 * picture read from a file whose part is missing has none.
 */
export interface HeldImage {
  readonly data?: Uint8Array | undefined;
  readonly extension: string;
  /**
   * The media part the bytes came out of, for a picture read from a
   * file: what `wb.media` calls the picture is this name's own, and a
   * picture given to `addImage` has no part until it is written.
   */
  readonly part?: string | undefined;
}

/**
 * A picture of the workbook, as `wb.media` and `wb.getImage` give it.
 * A picture read from a file says what the file calls it (`image1`) and
 * where in the list it sits; one just handed over says neither, which is
 * what ExcelJS's own two shapes say (4.4.0 measured, 2026-12-08).
 */
export interface MediaModel {
  readonly type: 'image';
  readonly name?: string;
  readonly extension: string;
  readonly buffer?: Uint8Array;
  readonly index?: number;
}

/** What a media part is called without its extension (`image1`). */
export function nameOfPart(part: string): string {
  const file = part.slice(part.lastIndexOf('/') + 1);
  const dot = file.lastIndexOf('.');
  return dot <= 0 ? file : file.slice(0, dot);
}

/**
 * What a media part's name says it holds (`/xl/media/image1.png`). A
 * package names an image part by its extension, which is how its type is
 * written down; one with no extension says nothing about its kind.
 */
export function extensionOf(part: string): string {
  return /\.(\w+)$/.exec(part)?.[1] ?? '';
}

/** What ExcelJS counts a column as when it has no width of its own. */
const COLUMN_UNITS = 640_000;
/** The same for a row with no height: 18 points. */
const ROW_UNITS = 180_000;
/** ExcelJS's own EMUs per width unit and per point of height. */
const PER_UNIT = 10_000;
/** Real EMUs per pixel at 96 DPI, which is what the core takes. */
const EMU_PER_PIXEL = 9525;
/** The width ExcelJS counts as no width of a column's own. */
const DEFAULT_COLUMN_WIDTH = 9;

const IMAGE_KEYS = ['buffer', 'base64', 'filename', 'extension'];
const RANGE_KEYS = ['tl', 'br', 'ext', 'editAs', 'hyperlinks'];
const ANCHOR_KEYS = [
  'col',
  'row',
  'nativeCol',
  'nativeColOff',
  'nativeRow',
  'nativeRowOff',
  // What ExcelJS's own `Anchor` carries to read its sizes with; the
  // sheet being written to is the one that counts here.
  'worksheet',
];

/** How wide a column and how tall a row are to a sheet, in ExcelJS's units. */
export interface SheetMetrics {
  /** The width of the column (1-based), or `undefined` for none of its own. */
  columnWidth(column: number): number | undefined;
  /** The height of the row (1-based), or `undefined` for none of its own. */
  rowHeight(row: number): number | undefined;
}

/** The bytes and the kind of a picture being added to a workbook. */
export function planImage(image: ImageLike): HeldImage {
  if (image === null || typeof image !== 'object')
    throw new XcellError('an image must be an object');
  refuse(image as unknown as Record<string, unknown>, IMAGE_KEYS, 'an image');
  const { buffer, base64, filename, extension } = image;
  if (typeof extension !== 'string' || extension === '')
    throw new XcellError('an image needs its extension');
  // ExcelJS looks for them in this order, and reads the file only when the
  // workbook is written. Here a file that is not there is said at once.
  if (filename)
    return {
      data: readPathNow(
        filename,
        'an image’s `filename`',
        'give its `buffer` or `base64`',
      ),
      extension,
    };
  if (buffer !== undefined) {
    const bytes =
      buffer instanceof ArrayBuffer ? new Uint8Array(buffer) : buffer;
    if (!(bytes instanceof Uint8Array))
      throw new XcellError('an image buffer must be bytes');
    // A copy of its own: the caller may write over the buffer before the
    // workbook is.
    return { data: new Uint8Array(bytes), extension };
  }
  if (typeof base64 === 'string')
    return { data: fromBase64(base64), extension };
  throw new XcellError('an image needs a filename, a buffer or base64');
}

/**
 * The bytes of a data URL or of plain base64. ExcelJS cuts everything up
 * to the first comma off (`lib/doc/workbook.js`), so a data URL and the
 * base64 alone both work.
 */
function fromBase64(given: string): Uint8Array {
  const comma = given.indexOf(',');
  const text = comma === -1 ? given : given.slice(comma + 1);
  let binary: string;
  try {
    binary = atob(text.trim());
  } catch {
    throw new XcellError('an image’s base64 cannot be read');
  }
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

/**
 * Where a picture goes, as the core takes it. ExcelJS counts columns and
 * rows from 0 and lets a corner sit partway through one, which it turns
 * into an offset with a width of its own: a column's `width × 10000`
 * EMUs, or 640000 for one with no width; a row's `height × 10000`, or
 * 180000 (`lib/doc/anchor.js`, 4.4.0). The core takes pixels, and its
 * rounding gives those EMUs back exactly.
 */
export function planPlacement(
  range: string | ImageRangeLike,
  sheet: SheetMetrics,
): Omit<ImageInput, 'data'> {
  if (typeof range === 'string') {
    // "over B2:D6", which ExcelJS writes as moving with its cells but not
    // sizing with them (`editAs="oneCell"`, measured 4.4.0, 2026-11-27).
    if (!range.includes(':'))
      throw new XcellError(
        `a picture covers two cells ("B2:D6"), not ${JSON.stringify(range)}: ExcelJS reads a single cell here as no cells at all and writes the picture at A1 with no size (measured 4.4.0, 2026-11-27). Give \`{tl, ext}\` for a picture at one cell. See https://xcelljs.github.io/xcelljs/migration`,
      );
    return { at: range, editAs: 'oneCell' };
  }
  if (range === null || typeof range !== 'object')
    throw new XcellError('a picture needs a range or a position');
  refuse(
    range as unknown as Record<string, unknown>,
    RANGE_KEYS,
    'an image range',
  );
  const hyperlink = linkOf(range.hyperlinks);
  const editAs = editAsOf(range.editAs);
  const from = point('tl', range.tl, sheet);
  if (range.ext !== undefined) {
    if (range.br !== undefined)
      throw new XcellError(
        'an image takes a size (`ext`) or a far corner (`br`), not both',
      );
    const { width, height } = range.ext;
    if (typeof width !== 'number' || typeof height !== 'number')
      throw new XcellError('an image’s ext needs a width and a height');
    return {
      at: cellOf(from),
      width,
      height,
      ...(from.x === 0 && from.y === 0
        ? {}
        : { offset: { x: from.x, y: from.y } }),
      ...(hyperlink ? { hyperlink } : {}),
    };
  }
  return {
    at: { from, to: point('br', range.br, sheet) },
    editAs,
    ...(hyperlink ? { hyperlink } : {}),
  };
}

const HYPERLINK_KEYS = ['hyperlink', 'tooltip'];

/**
 * Where clicking the picture goes. ExcelJS writes the address as an
 * external relationship whatever it says, `'#Sheet1!A1'` included
 * (measured 4.4.0, 2026-12-03), and the core writes it the same way.
 */
function linkOf(given: HyperlinksLike | undefined): PictureLink | undefined {
  if (given === undefined || given === null) return undefined;
  if (typeof given !== 'object')
    throw new XcellError('an image’s hyperlinks must be an object');
  refuse(
    given as unknown as Record<string, unknown>,
    HYPERLINK_KEYS,
    'an image’s hyperlinks',
  );
  const { hyperlink, tooltip } = given;
  if (typeof hyperlink !== 'string')
    throw new XcellError('an image’s hyperlinks needs a `hyperlink` address');
  return { url: hyperlink, ...(tooltip === undefined ? {} : { tooltip }) };
}

function editAsOf(given: unknown): 'twoCell' | 'oneCell' | 'absolute' {
  // ExcelJS writes `oneCell` where none is given (`image-xform.js`), so a
  // picture moves with its cells but keeps its size.
  if (given === undefined || given === null) return 'oneCell';
  if (given !== 'twoCell' && given !== 'oneCell' && given !== 'absolute')
    throw new XcellError(
      `@xcelljs/compat does not support \`${String(given)}\` as an image's editAs yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  return given;
}

/** The cell of a point whose offsets are both zero, for a one-cell anchor. */
function cellOf(from: Required<PointInput>): string {
  return from.cell;
}

/** One corner, in the cell and pixels the core takes. */
function point(
  field: string,
  given: AnchorLike | undefined,
  sheet: SheetMetrics,
): Required<PointInput> {
  if (given === null || given === undefined || typeof given !== 'object')
    throw new XcellError(`an image needs its \`${field}\` corner`);
  refuse(
    given as unknown as Record<string, unknown>,
    ANCHOR_KEYS,
    `an image's ${field}`,
  );
  // The file's own numbers win where they are given: that is what a read
  // of ExcelJS's gives back, and they say the offset exactly.
  const native = given.nativeCol !== undefined || given.nativeRow !== undefined;
  const col = whole(field, 'col', native ? given.nativeCol : given.col);
  const row = whole(field, 'row', native ? given.nativeRow : given.row);
  const colOff = native
    ? number(field, 'nativeColOff', given.nativeColOff ?? 0)
    : Math.floor(
        fraction(field, 'col', given.col) *
          columnUnits(sheet.columnWidth(col + 1)),
      );
  const rowOff = native
    ? number(field, 'nativeRowOff', given.nativeRowOff ?? 0)
    : Math.floor(
        fraction(field, 'row', given.row) * rowUnits(sheet.rowHeight(row + 1)),
      );
  return {
    cell: `${columnName(col + 1)}${row + 1}`,
    x: colOff / EMU_PER_PIXEL,
    y: rowOff / EMU_PER_PIXEL,
  };
}

/**
 * How much of a column a fraction of it covers. ExcelJS counts a column
 * as custom only where its width is set and is not the default 9
 * (`column.js` `isCustomWidth`, 4.4.0), so a column set to exactly 9
 * counts as 640000 like one with no width at all.
 */
function columnUnits(own: number | undefined): number {
  return own === undefined || own === DEFAULT_COLUMN_WIDTH
    ? COLUMN_UNITS
    : Math.floor(own * PER_UNIT);
}

/**
 * The same for a row. ExcelJS asks whether the height is truthy
 * (`anchor.js`), so a row of height 0 counts as the default 18 points.
 */
function rowUnits(own: number | undefined): number {
  return own ? Math.floor(own * PER_UNIT) : ROW_UNITS;
}

function whole(field: string, name: string, given: unknown): number {
  return Math.floor(number(field, name, given));
}

function fraction(field: string, name: string, given: unknown): number {
  const value = number(field, name, given);
  return value - Math.floor(value);
}

function number(field: string, name: string, given: unknown): number {
  if (typeof given !== 'number' || !Number.isFinite(given) || given < 0)
    throw new XcellError(
      `an image's ${field}.${name} must be zero or more, not ${JSON.stringify(given)}`,
    );
  return given;
}

/**
 * Whether ExcelJS would list the picture at all. It has no place to read
 * an `<xdr:absoluteAnchor>` from, so a picture pinned to the sheet — or a
 * group pinned there — is simply not in its `getImages()` (4.4.0,
 * measured 2026-12-16). The picture is in the file all the same, and the
 * core's `ws.core.images` says where: see apps/docs/migration.md.
 */
export function listedImage(entry: ImageEntry): boolean {
  const { anchor } = entry;
  return (
    (anchor.type === 'group' ? anchor.group.type : anchor.type) !== 'absolute'
  );
}

/**
 * A picture as `ws.getImages()` gives it, for one {@link listedImage}
 * says is listed. The corners come back as the file writes them — a cell
 * and an offset in EMUs — which is what ExcelJS holds too; its `col` and
 * `row` are worked out from those, and so are these.
 */
export function fromCoreImage(
  entry: ImageEntry,
  imageId: () => number,
  sheet: SheetMetrics,
): DeepReadonly<ImageModel> {
  const model: Record<string, unknown> = { type: 'image' };
  // A picture whose bytes are not in the package has no id to give. It
  // is read where it is read, so it hides neither the pictures beside it
  // nor the rest of its own — the same rule as a cell's style.
  lazy(model, 'imageId', imageId);
  // ExcelJS always carries the key and leaves it `undefined` where the
  // picture is not linked (measured 4.4.0, 2026-12-03).
  const link = entry.hyperlink;
  const hyperlinks =
    link === undefined
      ? undefined
      : {
          hyperlink: link.url,
          ...(link.tooltip === undefined ? {} : { tooltip: link.tooltip }),
        };
  // A picture inside a group is placed by the anchor the group hangs on,
  // which is what ExcelJS reports for it (4.4.0, measured 2026-12-16).
  // Where in the group's box it sits is in `ws.core.images`: it cannot be
  // said in cells from the file alone (apps/docs/migration.md).
  const top = entry.anchor.type === 'group' ? entry.anchor.group : entry.anchor;
  if (top.type === 'absolute')
    throw new XcellError(
      `the picture "${entry.name}" is pinned to the sheet rather than to its cells, so ExcelJS does not list it; see https://xcelljs.github.io/xcelljs/migration`,
    );
  model['range'] =
    top.type === 'twoCell'
      ? {
          tl: corner(top.from, sheet),
          br: corner(top.to, sheet),
          editAs: top.editAs,
          hyperlinks,
        }
      : {
          tl: corner(top.from, sheet),
          ext: { width: top.width, height: top.height },
          // A picture at one cell moves with it and keeps its size,
          // whatever it was asked to do: the file has no word for the
          // others there. ExcelJS writes the word all the same, where no
          // reader looks for it.
          editAs: 'oneCell',
          hyperlinks,
        };
  return deepFreeze(model) as DeepReadonly<ImageModel>;
}

/** A field read when it is read: `deepFreeze` leaves a getter alone. */
function corner(
  at: { cell: string; x: number; y: number },
  sheet: SheetMetrics,
): AnchorLike {
  const cell = parseAddress(at.cell)!;
  const nativeCol = cell.col - 1;
  const nativeRow = cell.row - 1;
  const nativeColOff = Math.round(at.x * EMU_PER_PIXEL);
  const nativeRowOff = Math.round(at.y * EMU_PER_PIXEL);
  const colWidth = columnUnits(sheet.columnWidth(cell.col));
  const rowHeight = rowUnits(sheet.rowHeight(cell.row));
  const anchor = {
    nativeCol,
    nativeColOff,
    nativeRow,
    nativeRowOff,
    // ExcelJS's own getters, which never run past the end of the cell.
    // A column of width 0 is custom to it and divides by nothing, where
    // this says the cell itself (apps/docs/migration.md).
    col: nativeCol + part(nativeColOff, colWidth),
    row: nativeRow + part(nativeRowOff, rowHeight),
  };
  // How large the cell is, in the same units as the offsets. ExcelJS has
  // these as getters, so they are read by name and not listed.
  return Object.defineProperties(anchor, {
    colWidth: { value: colWidth },
    rowHeight: { value: rowHeight },
  });
}

/** How far into a cell an offset reaches, never past its end. */
function part(offset: number, of: number): number {
  return of === 0 ? 0 : Math.min(of - 1, offset) / of;
}

function refuse(
  given: Record<string, unknown>,
  carried: readonly string[],
  what: string,
): void {
  for (const [key, value] of Object.entries(given)) {
    if (value === undefined || value === null) continue;
    if (!carried.includes(key))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in ${what} yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
  }
}
