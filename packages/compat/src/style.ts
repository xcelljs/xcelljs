import type {
  Alignment,
  Border,
  BorderEdge,
  BorderStyle,
  CellStyle,
  Fill,
  PatternType,
  Protection,
  StyleInput,
} from '@xcelljs/core';

import type { CompatColor, CompatFont } from './font';

import { XcellError } from '@xcelljs/core';

import { fromCoreColor, fromCoreFont, toCoreColor, toCoreFont } from './font';

export interface CompatBorderEdge {
  style?: BorderStyle;
  color?: CompatColor;
}

export interface CompatDiagonal extends CompatBorderEdge {
  up?: boolean;
  down?: boolean;
}

/**
 * The four edges and the diagonal, as ExcelJS writes them. The core also
 * models the `vertical` and `horizontal` edges a `<dxf>` can carry; they
 * are left alone rather than dropped.
 */
export interface CompatBorders {
  top?: CompatBorderEdge;
  left?: CompatBorderEdge;
  bottom?: CompatBorderEdge;
  right?: CompatBorderEdge;
  diagonal?: CompatDiagonal;
}

export interface CompatAlignment {
  horizontal?: Alignment['horizontal'];
  /** ExcelJS calls the middle `'middle'`; the file calls it `center`. */
  vertical?: 'top' | 'middle' | 'bottom' | 'distributed' | 'justify';
  wrapText?: boolean;
  shrinkToFit?: boolean;
  indent?: number;
  /** ExcelJS spells the file's 1 and 2 as `'ltr'` and `'rtl'`. */
  readingOrder?: 'ltr' | 'rtl';
  /** ExcelJS spells the file's 255 as `'vertical'`. */
  textRotation?: number | 'vertical';
}

export interface CompatFillPattern {
  type: 'pattern';
  pattern: PatternType;
  fgColor?: CompatColor;
  bgColor?: CompatColor;
}

/** One colour along a gradient, as ExcelJS declares it. */
export interface CompatGradientStop {
  position: number;
  color?: CompatColor;
}

/**
 * Where a path gradient runs out from, as ExcelJS declares it. ExcelJS
 * always says `left` and `top`, and says `right`·`bottom` only where they
 * differ from those two (4.4.0 measured, 2026-12-02).
 */
export interface CompatGradientCenter {
  left: number;
  top: number;
  right?: number;
  bottom?: number;
}

/**
 * A gradient fill as ExcelJS declares one. `gradient` is ExcelJS's word
 * for which way the colours run — `'angle'` is the file's linear — and
 * ExcelJS leaves it out altogether for a gradient the file says nothing
 * else about (4.4.0 measured, 2026-12-02).
 */
export interface CompatFillGradient {
  type: 'gradient';
  gradient?: 'angle' | 'path';
  degree?: number;
  center?: CompatGradientCenter;
  stops?: readonly CompatGradientStop[];
}

/** A fill as ExcelJS writes one, gradients and all. */
export type CompatFillLike = CompatFillPattern | CompatFillGradient;

export interface CompatStyle {
  numFmt?: string;
  font?: CompatFont;
  alignment?: CompatAlignment;
  protection?: Protection;
  border?: CompatBorders;
  fill?: CompatFillLike;
}

const EDGES = ['top', 'left', 'bottom', 'right'] as const;

/** `255` is how the file says "stacked"; ExcelJS says `'vertical'`. */
const VERTICAL_TEXT = 255;

/**
 * The angle as the file holds it. ExcelJS counts anticlockwise from -90 to
 * 90; the file counts 0 to 90 the same way and writes a negative angle as
 * `90 - angle`, so -45 is 135 (ExcelJS `alignment-xform.js`). An angle
 * outside that range is no angle to ExcelJS, which drops it without a word;
 * compat refuses it instead, since a dropped rotation is a silent change.
 */
function toCoreRotation(rotation: number | 'vertical'): number {
  if (rotation === 'vertical') return VERTICAL_TEXT;
  // ExcelJS reads the angle with `parseInt`, so it cuts the fraction off
  // rather than rounding: -45.6 is -45 there, and so here.
  const angle = Math.trunc(rotation);
  if (angle < -90 || angle > 90)
    throw new XcellError(
      `textRotation must be between -90 and 90, or 'vertical', not ${rotation}`,
    );
  return angle < 0 ? 90 - angle : angle;
}

/** The angle ExcelJS reads back: the file's 91 to 180 are -1 to -90. */
function fromCoreRotation(rotation: number): number | 'vertical' {
  if (rotation === VERTICAL_TEXT) return 'vertical';
  return rotation > 90 ? 90 - rotation : rotation;
}

/** The fields ExcelJS's alignment has; anything else is refused by name. */
const ALIGNMENT_KEYS = [
  'horizontal',
  'vertical',
  'wrapText',
  'shrinkToFit',
  'indent',
  'readingOrder',
  'textRotation',
];

export function toCoreAlignment(
  alignment: CompatAlignment,
): Record<string, unknown> {
  if (
    typeof alignment !== 'object' ||
    alignment === null ||
    Array.isArray(alignment)
  )
    throw new XcellError('an alignment must be an object');
  for (const [key, value] of Object.entries(alignment)) {
    if (value === undefined || value === null) continue;
    if (!ALIGNMENT_KEYS.includes(key))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in an alignment yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
  }
  const { vertical, readingOrder, textRotation, ...rest } = alignment;
  if (
    readingOrder !== undefined &&
    readingOrder !== 'ltr' &&
    readingOrder !== 'rtl'
  )
    throw new XcellError(
      `readingOrder must be 'ltr' or 'rtl', not ${JSON.stringify(readingOrder)}`,
    );
  return {
    ...rest,
    vertical: vertical === 'middle' ? 'center' : vertical,
    readingOrder:
      readingOrder === undefined ? undefined : readingOrder === 'rtl' ? 2 : 1,
    textRotation:
      textRotation === undefined ? undefined : toCoreRotation(textRotation),
  };
}

export function fromCoreAlignment(alignment: Alignment): CompatAlignment {
  const {
    vertical,
    readingOrder,
    textRotation,
    relativeIndent,
    justifyLastLine,
    ...rest
  } = alignment;
  // Kept by the core, not modelled by ExcelJS.
  void relativeIndent;
  void justifyLastLine;
  return {
    ...rest,
    ...(vertical === undefined
      ? {}
      : { vertical: vertical === 'center' ? 'middle' : vertical }),
    ...(readingOrder === undefined
      ? {}
      : { readingOrder: readingOrder === 2 ? 'rtl' : 'ltr' }),
    ...(textRotation === undefined
      ? {}
      : { textRotation: fromCoreRotation(textRotation) }),
  };
}

function toCoreEdge(
  edge: CompatBorderEdge | undefined,
): BorderEdge | undefined {
  if (edge === undefined) return undefined;
  const { color, ...rest } = edge;
  return {
    ...rest,
    ...(color === undefined ? {} : { color: toCoreColor(color) }),
  };
}

function fromCoreEdge(edge: BorderEdge): CompatBorderEdge {
  const { color, ...rest } = edge;
  return {
    ...rest,
    ...(color === undefined ? {} : { color: fromCoreColor(color) }),
  };
}

/**
 * The whole border, as ExcelJS replaces it: an edge left out is taken off,
 * not kept. The core's `vertical` and `horizontal` edges and its `outline`
 * flag are not touched, since ExcelJS has no place for them.
 */
export function toCoreBorder(borders: CompatBorders): Record<string, unknown> {
  const border: Record<string, unknown> = {};
  for (const edge of EDGES) border[edge] = toCoreEdge(borders[edge]);
  const { up, down, ...diagonal } = borders.diagonal ?? {};
  border['diagonal'] =
    borders.diagonal === undefined ? undefined : toCoreEdge(diagonal);
  border['diagonalUp'] = up;
  border['diagonalDown'] = down;
  return border;
}

export function fromCoreBorder(border: Border): CompatBorders | undefined {
  const out: CompatBorders = {};
  for (const edge of EDGES) {
    const read = border[edge];
    if (read !== undefined && Object.keys(read).length > 0)
      out[edge] = fromCoreEdge(read);
  }
  const diagonal = border.diagonal;
  if (diagonal !== undefined && Object.keys(diagonal).length > 0)
    out.diagonal = {
      ...fromCoreEdge(diagonal),
      ...(border.diagonalUp === undefined ? {} : { up: border.diagonalUp }),
      ...(border.diagonalDown === undefined
        ? {}
        : { down: border.diagonalDown }),
    };
  return Object.keys(out).length === 0 ? undefined : out;
}

export function toCoreFill(fill: CompatFillLike): Fill {
  if (fill.type === 'gradient') return toCoreGradient(fill);
  const { fgColor, bgColor, ...rest } = fill;
  return {
    ...rest,
    ...(fgColor === undefined ? {} : { fgColor: toCoreColor(fgColor) }),
    ...(bgColor === undefined ? {} : { bgColor: toCoreColor(bgColor) }),
  };
}

/** The file's default for every side of a path gradient's rectangle. */
const GRADIENT_DEFAULT = 0;

/** `0` is the file's own default, so saying it is saying nothing. */
function side(value: number | undefined): number | undefined {
  return value === GRADIENT_DEFAULT ? undefined : value;
}

function toCoreGradient(fill: CompatFillGradient): Fill {
  const { gradient, degree, center, stops } = fill;
  if (gradient !== undefined && gradient !== 'angle' && gradient !== 'path')
    throw new XcellError(
      `a gradient fill’s gradient must be 'angle' or 'path', not ${JSON.stringify(gradient)}`,
    );
  if (!Array.isArray(stops))
    throw new XcellError(
      'a gradient fill needs stops; ExcelJS breaks writing one without them',
    );
  // ExcelJS writes only the fields that go with the kind of gradient it
  // was told of, and drops the others without a word (4.4.0 measured,
  // 2026-12-02). A dropped angle or centre is a silent change, so each
  // one is named here instead.
  if (gradient !== 'path' && center !== undefined)
    throw new XcellError(
      'a gradient fill’s center needs gradient: ‘path’; ExcelJS drops it',
    );
  if (gradient !== 'angle' && degree !== undefined)
    throw new XcellError(
      'a gradient fill’s degree needs gradient: ‘angle’; ExcelJS drops it',
    );
  const colors = stops.map((stop: CompatGradientStop) => ({
    position: stop.position,
    ...(stop.color === undefined ? {} : { color: toCoreColor(stop.color) }),
  }));
  if (gradient === 'path') {
    if (center === undefined)
      throw new XcellError(
        'a path gradient needs a center; ExcelJS breaks writing one without it',
      );
    const { left, top, right, bottom } = center;
    return {
      type: 'gradient',
      gradient: 'path',
      // ExcelJS reads `right`·`bottom` back from `left`·`top` where the
      // file says nothing, and writes neither where they are 0.
      ...nonEmpty({
        left: side(left),
        right: side(right ?? left),
        top: side(top),
        bottom: side(bottom ?? top),
      }),
      stops: colors,
    };
  }
  return {
    type: 'gradient',
    ...(degree === undefined ? {} : { degree }),
    stops: colors,
  };
}

/** Drops the keys left undefined, so the fill says only what it knows. */
function nonEmpty(
  values: Record<string, number | undefined>,
): Record<string, number> {
  const out: Record<string, number> = {};
  for (const [name, value] of Object.entries(values))
    if (value !== undefined) out[name] = value;
  return out;
}

export function fromCoreFill(fill: Fill): CompatFillLike {
  if (fill.type === 'gradient') return fromCoreGradient(fill);
  const { fgColor, bgColor, pattern, ...rest } = fill;
  return {
    ...rest,
    pattern: pattern ?? 'none',
    ...(fgColor === undefined ? {} : { fgColor: fromCoreColor(fgColor) }),
    ...(bgColor === undefined ? {} : { bgColor: fromCoreColor(bgColor) }),
  };
}

function fromCoreGradient(
  fill: Extract<Fill, { type: 'gradient' }>,
): CompatFillGradient {
  const stops = fill.stops.map((stop) => {
    const color = stop.color && fromCoreColor(stop.color);
    // A colour that is only `auto` leaves nothing ExcelJS can say, and
    // ExcelJS gives such a stop no colour at all (4.4.0 measured).
    return color === undefined || Object.keys(color).length === 0
      ? { position: stop.position }
      : { position: stop.position, color };
  });
  if (fill.gradient === 'path') {
    const left = fill.left ?? GRADIENT_DEFAULT;
    const top = fill.top ?? GRADIENT_DEFAULT;
    const right = fill.right ?? GRADIENT_DEFAULT;
    const bottom = fill.bottom ?? GRADIENT_DEFAULT;
    return {
      type: 'gradient',
      gradient: 'path',
      center: {
        left,
        top,
        ...(right === left ? {} : { right }),
        ...(bottom === top ? {} : { bottom }),
      },
      stops,
    };
  }
  // ExcelJS says nothing of a gradient the file only gave stops to.
  return fill.degree === undefined
    ? { type: 'gradient', stops }
    : { type: 'gradient', gradient: 'angle', degree: fill.degree, stops };
}

/**
 * Each part of a style on its own, as ExcelJS hands it over: `null` when
 * the holder has nothing of its own there — which is what ExcelJS gives
 * for a cell it has no format record for.
 *
 * They are read one at a time on purpose: asking for one part of a cell's
 * format must not depend on compat being able to say the rest.
 */
export function numFmtOf(style: CellStyle, fallback: CellStyle): string | null {
  return style.numberFormat === fallback.numberFormat
    ? null
    : style.numberFormat;
}

export function fontOf(
  style: CellStyle,
  fallback: CellStyle,
): CompatFont | null {
  return same(style.font, fallback.font)
    ? null
    : freeze(fromCoreFont(style.font));
}

export function fillOf(
  style: CellStyle,
  fallback: CellStyle,
): CompatFillLike | null {
  return same(style.fill, fallback.fill)
    ? null
    : freeze(fromCoreFill(style.fill));
}

export function borderOf(
  style: CellStyle,
  fallback: CellStyle,
): CompatBorders | null {
  if (same(style.border, fallback.border)) return null;
  const border = fromCoreBorder(style.border);
  return border === undefined ? null : freeze(border);
}

export function alignmentOf(style: CellStyle): CompatAlignment | null {
  return style.alignment === undefined
    ? null
    : freeze(fromCoreAlignment(style.alignment));
}

export function protectionOf(style: CellStyle): Protection | null {
  return style.protection === undefined
    ? null
    : freeze({ ...style.protection });
}

function same(a: unknown, b: unknown): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}

/**
 * Whether two styles say the same thing. Both are built here, part by
 * part in one order, so comparing what they spell out compares them.
 */
export function sameStyle(a: CompatStyle, b: CompatStyle): boolean {
  return same(a, b);
}

/**
 * Styles are handed back frozen, as the core hands its own back
 * (AGENTS.md): a format is changed by assigning it, never by reaching
 * into what was read. ExcelJS lets `cell.font.bold = true` through and
 * keeps it; here that write would reach a copy and be lost, so it throws
 * instead of going quiet (apps/docs/migration.md).
 */
function freeze<T>(value: T): T {
  if (typeof value === 'object' && value !== null)
    for (const inner of Object.values(value)) freeze(inner);
  return Object.freeze(value);
}

/** Every part of a style, as ExcelJS hands one over. */
export function fromCoreStyle(
  style: CellStyle,
  fallback: CellStyle,
): CompatStyle {
  const numFmt = numFmtOf(style, fallback);
  const font = fontOf(style, fallback);
  const fill = fillOf(style, fallback);
  const border = borderOf(style, fallback);
  const alignment = alignmentOf(style);
  const protection = protectionOf(style);
  return freeze({
    ...(numFmt === null ? {} : { numFmt }),
    ...(font === null ? {} : { font }),
    ...(fill === null ? {} : { fill }),
    ...(border === null ? {} : { border }),
    ...(alignment === null ? {} : { alignment }),
    ...(protection === null ? {} : { protection }),
  });
}

/**
 * What to write so that a style becomes exactly what is given, as ExcelJS
 * replaces one. The core merges a patch into what is there, so every field
 * it knows is named, `undefined` for the ones left out.
 */
export function toCoreStyle(
  style: CompatStyle,
  fallback: CellStyle,
): StyleInput {
  return {
    numberFormat: style.numFmt ?? fallback.numberFormat,
    font: replacedFont(style.font, fallback),
    fill: style.fill === undefined ? fallback.fill : toCoreFill(style.fill),
    border: replacedBorder(style.border),
    alignment: replacedAlignment(style.alignment),
    protection: replacedProtection(style.protection),
  };
}

/** A border patch that leaves only the edges given. */
export function replacedBorder(
  border: CompatBorders | null | undefined,
): NonNullable<StyleInput['border']> {
  return toCoreBorder(border ?? {}) as NonNullable<StyleInput['border']>;
}

/** An alignment patch that leaves only what is given. */
export function replacedAlignment(
  alignment: CompatAlignment | null | undefined,
): NonNullable<StyleInput['alignment']> {
  return (
    alignment === null || alignment === undefined
      ? EMPTY_ALIGNMENT
      : { ...EMPTY_ALIGNMENT, ...toCoreAlignment(alignment) }
  ) as NonNullable<StyleInput['alignment']>;
}

/** What a protection says, with anything it may not say refused by name. */
export function toCoreProtection(protection: Protection): Protection {
  if (
    typeof protection !== 'object' ||
    protection === null ||
    Array.isArray(protection)
  )
    throw new XcellError('a protection must be an object');
  for (const [key, value] of Object.entries(protection)) {
    if (value === undefined || value === null) continue;
    if (key !== 'locked' && key !== 'hidden')
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in a protection yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
    if (typeof value !== 'boolean')
      throw new XcellError(
        `${key} must be true or false, not ${String(value)}`,
      );
  }
  return { ...protection };
}

/** A protection patch that leaves only what is given. */
export function replacedProtection(
  protection: Protection | null | undefined,
): NonNullable<StyleInput['protection']> {
  const given =
    protection === null || protection === undefined
      ? undefined
      : toCoreProtection(protection);
  return { locked: given?.locked, hidden: given?.hidden };
}

/** A font patch that leaves only what is given, on top of the default. */
export function replacedFont(
  font: CompatFont | null | undefined,
  fallback: CellStyle,
): NonNullable<StyleInput['font']> {
  const given =
    font === null || font === undefined ? fallback.font : toCoreFont(font);
  return { ...EMPTY_FONT, ...given };
}

/** Every field the core's font has, so that none is left over from before. */
const EMPTY_FONT = {
  name: undefined,
  size: undefined,
  bold: undefined,
  italic: undefined,
  underline: undefined,
  strike: undefined,
  outline: undefined,
  shadow: undefined,
  condense: undefined,
  extend: undefined,
  color: undefined,
  vertAlign: undefined,
  family: undefined,
  charset: undefined,
  scheme: undefined,
} as const;

/**
 * The whole of a style as a patch: every field the core knows is named, so
 * applying it leaves exactly this style and nothing of what was there. It is
 * built from the core's own parts rather than through {@link fromCoreStyle},
 * so what the core says but ExcelJS cannot — a gradient stop's automatic
 * colour, say — travels unchanged.
 */
export function fullPatch(style: CellStyle): StyleInput {
  return {
    numberFormat: style.numberFormat,
    font: { ...EMPTY_FONT, ...style.font },
    fill: style.fill,
    border: { ...EMPTY_BORDER, ...style.border },
    alignment: { ...EMPTY_ALIGNMENT, ...style.alignment },
    protection: { ...EMPTY_PROTECTION, ...style.protection },
  } as StyleInput;
}

/** The parts a style is made of, which merge one at a time. */
const PARTS = [
  'numberFormat',
  'font',
  'fill',
  'border',
  'alignment',
  'protection',
] as const satisfies readonly (keyof CellStyle)[];

/** One part of a style, as {@link mergedStyle} weighs them. */
export type StylePart = (typeof PARTS)[number];

/** The core part each name in a {@link CompatStyle} stands for. */
export const CORE_PART = {
  numFmt: 'numberFormat',
  font: 'font',
  fill: 'fill',
  border: 'border',
  alignment: 'alignment',
  protection: 'protection',
} as const satisfies Record<keyof CompatStyle, StylePart>;

/**
 * What ExcelJS shows on a cell that has no format of its own: the row's part
 * where the row sets one, else the column's (ExcelJS `cell.js`,
 * `_mergeStyle`). Excel itself takes the row's format whole or the column's
 * whole, which is what the core does, so compat has to put the two together.
 *
 * `named` is the parts the row was given here, which the file cannot tell
 * apart from the ones it never had: a row told to use `General` beats a
 * column's percentage in ExcelJS, though `General` is also what a row with
 * no number format of its own shows. ExcelJS loses the same distinction
 * when the workbook is read back, and so does compat.
 */
export function mergedStyle(
  row: CellStyle,
  column: CellStyle,
  fallback: CellStyle,
  named: ReadonlySet<StylePart>,
): CellStyle {
  const merged: { -readonly [K in keyof CellStyle]: CellStyle[K] } = {
    ...column,
  };
  for (const part of PARTS)
    if (named.has(part) || !same(row[part], fallback[part]))
      // Each part is read and written under the same key, so the pair
      // always lines up; TypeScript cannot see that through the loop.
      (merged[part] as CellStyle[typeof part]) = row[part];
  return merged;
}

const EMPTY_BORDER = {
  top: undefined,
  left: undefined,
  bottom: undefined,
  right: undefined,
  vertical: undefined,
  horizontal: undefined,
  diagonal: undefined,
  diagonalUp: undefined,
  diagonalDown: undefined,
  outline: undefined,
} as const;

const EMPTY_PROTECTION = {
  locked: undefined,
  hidden: undefined,
} as const;

const EMPTY_ALIGNMENT = {
  horizontal: undefined,
  vertical: undefined,
  wrapText: undefined,
  shrinkToFit: undefined,
  indent: undefined,
  relativeIndent: undefined,
  textRotation: undefined,
  readingOrder: undefined,
  justifyLastLine: undefined,
} as const;
