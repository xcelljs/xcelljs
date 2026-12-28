import type { Hyperlink } from '../codec/hyperlinks';
import type { OutlineSummary } from '../codec/sheet-settings';
import type {
  Freeze,
  PaneCorner,
  SheetLayout,
  SheetView,
  SheetViewInput,
} from '../codec/sheet-views';
import type { WorkbookView, WorkbookViewLike } from '../codec/workbook';
import type { WorksheetPart } from '../codec/worksheet';
import type { CellRange } from '../model/address';
import type { ExcelDate } from '../model/date';
import type {
  Alignment,
  Border,
  CellStyle,
  Color,
  Fill,
  Font,
  Protection,
} from '../model/style';
import type { CellValue, FormulaValue } from '../model/value';
import type { Shape } from '../util/freeze';

import { checkRawMarkup } from '../codec/raw-markup';
import {
  readOutlineSummary,
  writeAutoFilter,
  writeOutlineSummary,
  writeTabColor,
} from '../codec/sheet-settings';
import { MAX_STRING_LENGTH } from '../codec/worksheet';
import {
  MAX_COLUMNS,
  MAX_ROWS,
  formatRange,
  parseAddress,
  parseRange,
} from '../model/address';
import { toStoredFormula } from '../model/formula';
import { BORDER_EDGES } from '../model/style';
import { ERROR_CODES } from '../model/value';
import { XcellError } from '../util/errors';
import { deepFreeze, owned, ownedList } from '../util/freeze';
import { assertXmlText } from '../xml';
import { checkOutsideTables } from './table';

/**
 * What a cell accepts. Plain JS values map to the obvious cell value; pass a
 * {@link CellValue} for anything else (rich text, formulas, errors, dates).
 * `null` and `undefined` clear the value.
 */
export type CellInput =
  CellValue | string | number | boolean | null | undefined;

const COLOR: Shape = {
  rgb: true,
  theme: true,
  indexed: true,
  tint: true,
  auto: true,
} satisfies Record<keyof Color, true>;

/** What a rich-text run says, in the names the types give it. */
const RUN: Shape = {
  text: true,
  font: {
    name: true,
    size: true,
    bold: true,
    italic: true,
    underline: true,
    strike: true,
    outline: true,
    shadow: true,
    condense: true,
    extend: true,
    color: COLOR,
    vertAlign: true,
    family: true,
    charset: true,
    scheme: true,
    extra: true,
  } satisfies Record<keyof Font, true | Shape>,
};

const DATE: Shape = {
  year: true,
  month: true,
  day: true,
  hour: true,
  minute: true,
  second: true,
  millisecond: true,
} satisfies Record<keyof ExcelDate, true>;

/** What each kind of value says. A part `true` stands for is checked apart. */
const VALUES: ReadonlyMap<unknown, Shape> = new Map<CellValue['kind'], Shape>([
  ['empty', { kind: true }],
  ['number', { kind: true, value: true }],
  ['string', { kind: true, value: true }],
  ['boolean', { kind: true, value: true }],
  ['richText', { kind: true, runs: true }],
  ['error', { kind: true, code: true }],
  ['date', { kind: true, value: DATE }],
  [
    'formula',
    {
      kind: true,
      formula: true,
      result: true,
      shared: { index: true, ref: true },
      array: { ref: true },
      dynamic: true,
    } satisfies Record<keyof FormulaValue, true | Shape>,
  ],
]);

export function toCellValue(input: CellInput): CellValue {
  if (input === null || input === undefined) return { kind: 'empty' };
  switch (typeof input) {
    case 'string':
      if (input.length > MAX_STRING_LENGTH)
        throw new XcellError(
          `text is ${input.length} characters; Excel allows ${MAX_STRING_LENGTH}`,
        );
      checkCharacters(input);
      return { kind: 'string', value: input };
    case 'number':
      if (!Number.isFinite(input))
        throw new XcellError(`${input} cannot be stored in a cell`);
      return { kind: 'number', value: input };
    case 'boolean':
      return { kind: 'boolean', value: input };
    case 'object':
      if (input instanceof Date) {
        throw new XcellError(
          'a Date has no fixed calendar date until you pick a time zone; use cell.setDate(date, "utc" | "local")',
        );
      }
      return checkValue(input);
    default:
      throw new XcellError(`cannot store a ${typeof input} in a cell`);
  }
}

/**
 * Validates a {@link CellValue} object and returns one of our own, with colors
 * normalized. Only the copy is looked at, so what is checked is what is kept.
 * Rich-text run fonts get the same checks as cell fonts: they are written to
 * the file just the same.
 */
function checkValue(given: CellValue, isResult = false): CellValue {
  const kind: unknown = (given as CellValue | null)?.kind;
  if (isResult && kind === 'formula')
    throw new XcellError('a formula result cannot be another formula');
  const shape = VALUES.get(kind);
  if (!shape) throw new XcellError('not a cell value: expected { kind: ... }');
  const input = owned(given, shape, { kind });
  switch (input.kind) {
    case 'number':
      if (typeof input.value !== 'number' || !Number.isFinite(input.value))
        throw new XcellError(`${input.value} cannot be stored in a cell`);
      return input;
    case 'string':
      if (typeof input.value !== 'string')
        throw new XcellError('a string value needs text');
      checkLength(input.value.length);
      checkCharacters(input.value);
      return input;
    case 'boolean':
      if (typeof input.value !== 'boolean')
        throw new XcellError('a boolean value needs true or false');
      return input;
    case 'error':
      if (!(ERROR_CODES as readonly string[]).includes(input.code))
        throw new XcellError(`unknown error value ${input.code}`);
      return input;
    case 'richText': {
      if (!Array.isArray(input.runs) || input.runs.length === 0)
        throw new XcellError('rich text needs at least one run');
      let length = 0;
      const runs = ownedList(input.runs, (one, i) => {
        const run = owned(one, RUN);
        if (typeof run?.text !== 'string')
          throw new XcellError(`rich text run ${i} needs text`);
        checkCharacters(run.text);
        length += run.text.length;
        if (run.font === undefined) return run;
        validateStyleInput({ font: run.font });
        const font = normalizeFont(run.font) as Font;
        return font === run.font ? run : deepFreeze({ ...run, font });
      });
      checkLength(length);
      // Return the same object when nothing was normalized: a value read from a
      // file keeps pointing at its own shared-string entry.
      return runs === input.runs
        ? input
        : Object.freeze({ kind: 'richText', runs });
    }
    case 'formula': {
      if (typeof input.formula !== 'string')
        throw new XcellError('a formula value needs formula text');
      checkCharacters(input.formula);
      if (input.dynamic !== undefined && typeof input.dynamic !== 'boolean')
        throw new XcellError('dynamic must be true or false');
      let result = input.result;
      if (result !== undefined) {
        result = checkValue(result, true) as Exclude<CellValue, FormulaValue>;
      }
      // The text as Excel stores it (prefixes, `_xlpm.` names, `#` and `@`
      // spelled out). A formula written with a spilling function is a
      // dynamic array formula unless told otherwise; text already in stored
      // form (read from a file, say) keeps what it was, so setting a value
      // that was read changes nothing.
      const stored = toStoredFormula(input.formula);
      const dynamic =
        input.dynamic ??
        (!input.array &&
          !input.shared &&
          stored.dynamic &&
          stored.formula !== input.formula);
      if (
        result === input.result &&
        stored.formula === input.formula &&
        dynamic === (input.dynamic ?? false)
      )
        return input;
      const { dynamic: _, ...rest } = input;
      return Object.freeze({
        ...rest,
        formula: stored.formula,
        ...(result !== undefined ? { result } : {}),
        ...(dynamic ? { dynamic } : {}),
      });
    }
    default:
      return input;
  }
}

/**
 * Refuses half a surrogate pair now, with the value at hand: a file cannot
 * hold one, and found on writing it would cost the whole workbook. Control
 * characters are fine, as a cell's text has a way to spell them.
 */
function checkCharacters(text: string): void {
  if (/\p{Surrogate}/u.test(text))
    throw new XcellError(
      'text holds half of a surrogate pair, which no file can store; ' +
        'was it cut in the middle of a character?',
    );
}

export function checkLength(length: number): void {
  if (length > MAX_STRING_LENGTH)
    throw new XcellError(
      `text is ${length} characters; Excel allows ${MAX_STRING_LENGTH}`,
    );
}

/**
 * A style change. Omitted parts keep their current value; `font`, `border`,
 * `alignment` and `protection` are merged field by field, `fill` is replaced.
 * Colors accept `RRGGBB`, `#RRGGBB` or `AARRGGBB`.
 */
export interface StyleInput {
  readonly numberFormat?: string;
  readonly font?: Patch<Font>;
  readonly fill?: Fill;
  readonly border?: Patch<Border>;
  readonly alignment?: Patch<Alignment>;
  readonly protection?: Patch<Protection>;
}

/** Partial fields; `undefined` removes the field. */
export type Patch<T> = { readonly [K in keyof T]?: T[K] | undefined };

export function applyStyle(current: CellStyle, input: StyleInput): CellStyle {
  validateStyleInput(input);
  const style: { -readonly [K in keyof CellStyle]: CellStyle[K] } = {
    ...current,
  };
  if (input.numberFormat !== undefined) style.numberFormat = input.numberFormat;
  if (input.font)
    style.font = compact<Font>({
      ...current.font,
      ...normalizeFont(input.font),
    });
  if (input.fill) style.fill = normalizeFill(input.fill);
  if (input.border) {
    const border: Record<string, unknown> = {
      ...current.border,
      ...input.border,
    };
    // Only the edges being set: edges read from the file are kept as they are.
    for (const edge of BORDER_EDGES) {
      const value = input.border[edge];
      if (value?.color)
        border[edge] = { ...value, color: normalizeColor(value.color) };
    }
    style.border = compact<Border>(border);
  }
  if (input.alignment)
    style.alignment = compact<Alignment>({
      ...current.alignment,
      ...input.alignment,
    });
  if (input.protection)
    style.protection = compact<Protection>({
      ...current.protection,
      ...input.protection,
    });
  return style;
}

function normalizeFont(font: Patch<Font>): Patch<Font> {
  if (!font.color) return font;
  const color = normalizeColor(font.color);
  return color === font.color ? font : { ...font, color };
}

/**
 * A fill with its colours in the file's spelling (`AARRGGBB`), which is
 * also where a colour Excel could not read is turned down. Call it on
 * what a caller gives, once {@link validateStyleInput} has passed it.
 */
export function normalizeFill(fill: Fill): Fill {
  if (fill.type === 'gradient')
    return {
      ...fill,
      // Validation has seen to it that every stop names a colour.
      stops: fill.stops.map((stop) => ({
        ...stop,
        color: normalizeColor(stop.color!),
      })),
    };
  const out: { -readonly [K in keyof typeof fill]: (typeof fill)[K] } = {
    ...fill,
  };
  if (fill.fgColor) out.fgColor = normalizeColor(fill.fgColor);
  if (fill.bgColor) out.bgColor = normalizeColor(fill.bgColor);
  return out;
}

export function normalizeColor(color: Color): Color {
  if (color.rgb === undefined) return color;
  const hex = color.rgb.replace(/^#/, '').toUpperCase();
  if (!/^([0-9A-F]{6}|[0-9A-F]{8})$/.test(hex))
    throw new XcellError(
      `invalid color "${color.rgb}": use RRGGBB or AARRGGBB`,
    );
  const rgb = hex.length === 6 ? `FF${hex}` : hex;
  // Unchanged colors keep their object, so values read from a file keep their identity.
  return rgb === color.rgb ? color : { ...color, rgb };
}

/** Drops `undefined` fields so `{ bold: undefined }` removes bold instead of storing a hole. */
function compact<T>(value: object): T {
  const out = { ...value } as Record<string, unknown>;
  for (const key of Object.keys(out))
    if (out[key] === undefined) delete out[key];
  return out as T;
}

// ---------------------------------------------------------------- validation
// Values outside these ranges make Excel (and other readers) reject or repair
// the file (P3), so they are refused when the style is set. Ranges follow
// ECMA-376 Part 1 §18.8 and Excel's own limits.

const UNDERLINES = [
  'single',
  'double',
  'singleAccounting',
  'doubleAccounting',
  'none',
];
const VERT_ALIGNS = ['superscript', 'subscript', 'baseline'];
const SCHEMES = ['major', 'minor', 'none'];
const PATTERNS = [
  'none',
  'solid',
  'mediumGray',
  'darkGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gray125',
  'gray0625',
];
const BORDER_STYLES = [
  'none',
  'thin',
  'medium',
  'dashed',
  'dotted',
  'thick',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
];
const HORIZONTAL = [
  'general',
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
];
const VERTICAL = ['top', 'center', 'bottom', 'justify', 'distributed'];
const FONT_FLAGS = [
  'bold',
  'italic',
  'strike',
  'outline',
  'shadow',
  'condense',
  'extend',
] as const;

function fail(field: string, value: unknown, expected: string): never {
  throw new XcellError(
    `invalid ${field}: ${JSON.stringify(value)} (expected ${expected})`,
  );
}

function checkXmlText(field: string, value: string): void {
  try {
    assertXmlText(value);
  } catch {
    fail(field, value, 'text without control or invalid characters');
  }
}

function checkInteger(
  field: string,
  value: unknown,
  min: number,
  max: number,
): void {
  if (value === undefined) return;
  if (
    typeof value !== 'number' ||
    !Number.isInteger(value) ||
    value < min ||
    value > max
  )
    fail(field, value, `an integer from ${min} to ${max}`);
}

function checkNumber(
  field: string,
  value: unknown,
  min: number,
  max: number,
): void {
  if (value === undefined) return;
  if (
    typeof value !== 'number' ||
    !Number.isFinite(value) ||
    value < min ||
    value > max
  )
    fail(field, value, `a number from ${min} to ${max}`);
}

function checkEnum(
  field: string,
  value: unknown,
  allowed: readonly string[],
): void {
  if (value !== undefined && !allowed.includes(value as string))
    fail(field, value, allowed.join(' | '));
}

function checkBoolean(field: string, value: unknown): void {
  if (value !== undefined && typeof value !== 'boolean')
    fail(field, value, 'true or false');
}

export function checkColor(field: string, color: Color | undefined): void {
  if (color === undefined) return;
  if (typeof color !== 'object' || color === null)
    fail(field, color, 'a color object');
  checkInteger(`${field}.theme`, color.theme, 0, 65_535);
  checkInteger(`${field}.indexed`, color.indexed, 0, 65_535);
  checkNumber(`${field}.tint`, color.tint, -1, 1);
  checkBoolean(`${field}.auto`, color.auto);
  if (color.rgb !== undefined && typeof color.rgb !== 'string')
    fail(`${field}.rgb`, color.rgb, 'a hex string');
}

const GRADIENTS = ['linear', 'path'] as const;

/**
 * The sides of a path gradient's rectangle. Excel will not open a file
 * with a side outside 0 to 1 — it drops back to its start screen rather
 * than offering to repair (16.115.2 measured, 2026-12-02) — and the same
 * goes for a stop's position, so both are held to that range here. A
 * stop with no colour at all stops it opening too.
 */
const GRADIENT_SIDES = ['left', 'right', 'top', 'bottom'] as const;

function checkGradient(fill: Extract<Fill, { type: 'gradient' }>): void {
  checkEnum('fill.gradient', fill.gradient, GRADIENTS);
  // Excel opened 400 and -45 all the same (16.115.2 measured), so the
  // angle is held only to being a number.
  checkNumber('fill.degree', fill.degree, -Infinity, Infinity);
  for (const side of GRADIENT_SIDES)
    checkNumber(`fill.${side}`, fill[side], 0, 1);
  const stops: unknown = fill.stops;
  if (!Array.isArray(stops)) fail('fill.stops', stops, 'an array of stops');
  for (const [at, stop] of (stops as readonly unknown[]).entries()) {
    const where = `fill.stops[${at}]`;
    if (typeof stop !== 'object' || stop === null)
      fail(where, stop, 'a stop object');
    const { position, color } = stop as { position?: unknown; color?: Color };
    if (position === undefined) fail(`${where}.position`, position, 'a number');
    checkNumber(`${where}.position`, position, 0, 1);
    // Excel will not open a file whose stop has no colour either — a
    // `<stop position="0"/>` sends it back to its start screen, as a
    // position out of range does (16.115.2 measured, 2026-12-02).
    // ExcelJS writes one for a stop whose colour it could not say.
    if (color === undefined) fail(`${where}.color`, color, 'a color');
    checkColor(`${where}.color`, color);
  }
}

/** Markup a style read from a file carries along, written as it stands. */
function checkExtra(field: string, value: unknown): void {
  if (value === undefined) return;
  try {
    if (typeof value === 'string') return checkRawMarkup(value);
  } catch {
    // Said below, with the field.
  }
  fail(field, value, 'whole XML elements, as a style read from a file has');
}

export function validateStyleInput(input: StyleInput): void {
  if (input.numberFormat !== undefined) {
    if (typeof input.numberFormat === 'string')
      checkXmlText('numberFormat', input.numberFormat);
    if (
      typeof input.numberFormat !== 'string' ||
      input.numberFormat.length === 0 ||
      input.numberFormat.length > 255
    )
      fail(
        'numberFormat',
        input.numberFormat,
        'a format code of 1 to 255 characters',
      );
  }
  const font = input.font;
  if (font) {
    if (typeof font.name === 'string') checkXmlText('font.name', font.name);
    if (
      font.name !== undefined &&
      (typeof font.name !== 'string' ||
        font.name.length === 0 ||
        font.name.length > 31)
    )
      fail('font.name', font.name, 'a name of 1 to 31 characters');
    checkNumber('font.size', font.size, 1, 409);
    for (const flag of FONT_FLAGS) checkBoolean(`font.${flag}`, font[flag]);
    checkEnum('font.underline', font.underline, UNDERLINES);
    checkEnum('font.vertAlign', font.vertAlign, VERT_ALIGNS);
    checkEnum('font.scheme', font.scheme, SCHEMES);
    checkInteger('font.family', font.family, 0, 14);
    checkInteger('font.charset', font.charset, 0, 255);
    checkColor('font.color', font.color);
    checkExtra('font.extra', font.extra);
  }
  const fill = input.fill;
  if (fill) {
    const type: unknown = fill.type;
    if (type !== 'pattern' && type !== 'gradient')
      fail('fill.type', type, "'pattern' | 'gradient'");
    if (fill.type === 'pattern') {
      checkEnum('fill.pattern', fill.pattern, PATTERNS);
      checkColor('fill.fgColor', fill.fgColor);
      checkColor('fill.bgColor', fill.bgColor);
    } else checkGradient(fill);
  }
  const border = input.border;
  if (border) {
    for (const edge of BORDER_EDGES) {
      const value = border[edge];
      if (value === undefined) continue;
      checkEnum(`border.${edge}.style`, value.style, BORDER_STYLES);
      checkColor(`border.${edge}.color`, value.color);
    }
    checkBoolean('border.diagonalUp', border.diagonalUp);
    checkBoolean('border.diagonalDown', border.diagonalDown);
    checkBoolean('border.outline', border.outline);
    checkExtra('border.extra', border.extra);
  }
  const alignment = input.alignment;
  if (alignment) {
    checkEnum('alignment.horizontal', alignment.horizontal, HORIZONTAL);
    checkEnum('alignment.vertical', alignment.vertical, VERTICAL);
    checkInteger('alignment.indent', alignment.indent, 0, 250);
    checkInteger('alignment.relativeIndent', alignment.relativeIndent, -15, 15);
    if (alignment.textRotation !== undefined && alignment.textRotation !== 255)
      checkInteger('alignment.textRotation', alignment.textRotation, 0, 180);
    checkInteger('alignment.readingOrder', alignment.readingOrder, 0, 2);
    checkBoolean('alignment.wrapText', alignment.wrapText);
    checkBoolean('alignment.shrinkToFit', alignment.shrinkToFit);
    checkBoolean('alignment.justifyLastLine', alignment.justifyLastLine);
  }
  const protection = input.protection;
  if (protection) {
    checkBoolean('protection.locked', protection.locked);
    checkBoolean('protection.hidden', protection.hidden);
  }
}

/** Row heights and column widths: finite and within Excel's limits. */
export function checkSize(what: string, value: number, max: number): void {
  if (
    typeof value !== 'number' ||
    !Number.isFinite(value) ||
    value < 0 ||
    value > max
  )
    throw new XcellError(
      `invalid ${what}: ${JSON.stringify(value)} (expected 0 to ${max})`,
    );
}

export function checkOutlineLevel(level: number): void {
  checkInteger('outline level', level, 0, 7);
}

/** Excel draws text in whole pixels, so a digit is a whole number of them. */
export function checkDigitWidth(pixels: number): void {
  checkInteger('digit width', pixels, 1, 1000);
}

/** A font with `patch` merged in, validated like a cell font (used for the default font). */
export function mergeFont(current: Font, patch: Patch<Font>): Font {
  return applyStyle(
    {
      numberFormat: 'General',
      font: current,
      fill: { type: 'pattern' },
      border: {},
    },
    { font: patch },
  ).font;
}

/** Parses `'A1:C3'` (or `'B2'`), or throws. */
export function rangeOf(text: string): CellRange {
  const range = parseRange(text);
  if (!range) throw new XcellError(`invalid range: ${text}`);
  return range;
}

/** Frozen rows and columns as given to the API; missing counts are 0. */
export interface FreezeInput {
  readonly rows?: number;
  readonly columns?: number;
}

/** Validates frozen panes; `undefined` or nothing frozen unfreezes. */
export function checkFreeze(
  input: FreezeInput | undefined,
): Freeze | undefined {
  if (input === undefined) return undefined;
  const rows = input.rows ?? 0;
  const columns = input.columns ?? 0;
  if (!Number.isInteger(rows) || rows < 0 || rows >= MAX_ROWS)
    throw new XcellError(
      `frozen rows must be an integer from 0 to ${MAX_ROWS - 1}`,
    );
  if (!Number.isInteger(columns) || columns < 0 || columns >= MAX_COLUMNS)
    throw new XcellError(
      `frozen columns must be an integer from 0 to ${MAX_COLUMNS - 1}`,
    );
  return rows === 0 && columns === 0 ? undefined : { rows, columns };
}

/**
 * Sets (or with `undefined` removes) a sheet's autofilter and returns the
 * parsed range, for the workbook's `_xlnm._FilterDatabase` name.
 */
export function setAutoFilter(
  part: WorksheetPart,
  range: string | undefined,
): CellRange | undefined {
  const parsed = range === undefined ? undefined : rangeOf(range);
  if (parsed) checkOutsideTables(part, parsed, 'the autofilter');
  part.replaceSection(
    'autoFilter',
    writeAutoFilter(
      part.section('autoFilter'),
      part.ns,
      parsed && formatRange(parsed),
    ),
  );
  return parsed;
}

/** Changes one or both outline summary positions in `<sheetPr>`. */
export function setOutlineSummary(
  part: WorksheetPart,
  change: Partial<OutlineSummary>,
): void {
  for (const value of Object.values(change))
    if (typeof value !== 'boolean')
      throw new TypeError('summary positions must be true or false');
  const markup = part.section('sheetPr');
  part.replaceSection(
    'sheetPr',
    writeOutlineSummary(markup, part.ns, {
      ...readOutlineSummary(markup, part.ns),
      ...change,
    }),
  );
}

/** Colours the sheet's tab, or clears it for `undefined`. */
export function setTabColor(
  part: WorksheetPart,
  color: Color | undefined,
): void {
  checkColor('tabColor', color);
  part.replaceSection(
    'sheetPr',
    writeTabColor(
      part.section('sheetPr'),
      part.ns,
      color && normalizeColor(color),
    ),
  );
}

/** A hyperlink given to the API: a URL string, an object, or `undefined` to remove. */
export function toHyperlink(
  link: string | Hyperlink | undefined,
): Hyperlink | undefined {
  return typeof link === 'string' ? { url: link } : link;
}

/** The lowest and highest zoom Excel's own box takes (ECMA-376, CT_SheetView). */
export const MIN_ZOOM = 10;
export const MAX_ZOOM = 400;

/**
 * A sheet view as given to the API; what is left out is the file's
 * default. A value may be `undefined` as well as missing, so a view read
 * back from the sheet can be handed over as it stands.
 */
export interface SheetViewLike {
  readonly workbookView?: number | undefined;
  readonly selected?: boolean | undefined;
  readonly rightToLeft?: boolean | undefined;
  readonly showGridLines?: boolean | undefined;
  readonly showHeadings?: boolean | undefined;
  readonly showRuler?: boolean | undefined;
  readonly zoom?: number | undefined;
  readonly normalZoom?: number | undefined;
  readonly layout?: SheetLayout | undefined;
  readonly topLeftCell?: string | undefined;
  readonly pane?:
    | {
        readonly frozen?: boolean | undefined;
        readonly x?: number | undefined;
        readonly y?: number | undefined;
        readonly topLeftCell?: string | undefined;
        readonly active?: PaneCorner | undefined;
      }
    | undefined;
  readonly activeCell?: string | undefined;
}

/**
 * Validates the windows a workbook is told to open in. A value the
 * window at that place already has (`held`) is let through as it stands,
 * so reading the windows, changing one thing and giving them back cannot
 * be refused for a value xcelljs would not write itself.
 */
export function checkWorkbookViews(
  views: readonly WorkbookViewLike[],
  held: readonly WorkbookView[],
): WorkbookViewLike[] {
  if (!Array.isArray(views))
    throw new XcellError('a workbook’s views must be an array');
  return Array.from(views, (view, at) => checkWorkbookView(view, at, held[at]));
}

/** The highest `xsd:unsignedInt`, which is what CT_BookView counts in. */
const MAX_UNSIGNED = 4294967295;
/** The ends of `xsd:int`, which is what the window's place counts in. */
const MIN_SIGNED = -2147483648;
const MAX_SIGNED = 2147483647;

const VISIBILITIES: readonly string[] = ['visible', 'hidden', 'veryHidden'];

function checkWorkbookView(
  view: WorkbookViewLike,
  at: number,
  held?: WorkbookView,
): WorkbookViewLike {
  if (view === null || typeof view !== 'object')
    throw new XcellError(`a workbook view must be an object: view ${at}`);
  const same = (given: unknown, had: unknown) =>
    given !== undefined && Object.is(given, had);
  const whole = (
    name: keyof WorkbookView,
    least: number,
    most: number,
  ): void => {
    const given = view[name];
    if (given === undefined || same(given, held?.[name])) return;
    if (typeof given !== 'number' || !Number.isInteger(given))
      throw new XcellError(
        `a window’s ${String(name)} must be an integer from ${least} to ${most}`,
      );
    if (given < least || given > most)
      throw new XcellError(
        `a window’s ${String(name)} must be an integer from ${least} to ${most}`,
      );
  };
  const flag = (name: keyof WorkbookView): void => {
    const given = view[name];
    if (given !== undefined && typeof given !== 'boolean')
      throw new XcellError(`a window’s ${String(name)} must be true or false`);
  };
  whole('x', MIN_SIGNED, MAX_SIGNED);
  whole('y', MIN_SIGNED, MAX_SIGNED);
  whole('width', 0, MAX_UNSIGNED);
  whole('height', 0, MAX_UNSIGNED);
  whole('tabRatio', 0, MAX_UNSIGNED);
  whole('firstSheet', 0, MAX_UNSIGNED);
  whole('activeTab', 0, MAX_UNSIGNED);
  flag('minimized');
  flag('showHorizontalScroll');
  flag('showVerticalScroll');
  flag('showSheetTabs');
  flag('autoFilterDateGrouping');
  if (
    view.visibility !== undefined &&
    !VISIBILITIES.includes(view.visibility) &&
    !same(view.visibility, held?.visibility)
  )
    throw new XcellError(
      `a window’s visibility must be 'visible', 'hidden' or 'veryHidden': ${String(view.visibility)}`,
    );
  return view;
}

/**
 * Validates the sheet's views against the views it has and the windows
 * the workbook opens in. Two views of one window would leave one of them
 * saying nothing (Excel draws the last, measured 2026-11-30), so that is
 * refused too — unless the file already says it.
 */
export function checkSheetViews(
  views: readonly SheetViewLike[],
  held: readonly SheetView[],
  windows: number,
): SheetViewInput[] {
  const checked = Array.from(views, (view, at) =>
    checkSheetView(view, held[at], windows),
  );
  const seen = new Map<number, number>();
  checked.forEach((view, at) => {
    const window = view.workbookView ?? 0;
    const first = seen.get(window);
    if (first !== undefined && window !== held[at]?.workbookView)
      throw new XcellError(
        `views ${first} and ${at} are both of the workbook’s window ${window}`,
      );
    seen.set(window, at);
  });
  return checked;
}

/**
 * Validates one sheet view. A value the sheet's view at that place
 * already has (`held`) is let through as it stands: the file says it, so
 * reading a view, changing one thing and giving it back cannot be
 * refused for a value xcelljs would not write itself. `windows` is how
 * many windows the workbook opens in.
 */
export function checkSheetView(
  view: SheetViewLike,
  held?: SheetView,
  windows = 1,
): SheetViewInput {
  if (view === null || typeof view !== 'object')
    throw new XcellError('a sheet view must be an object');
  /** Whether the value is the one the file already says. */
  const same = (given: unknown, had: unknown) =>
    given !== undefined && Object.is(given, had);
  const whole = (name: string, given: number | undefined, most: number) => {
    if (given === undefined) return;
    if (!Number.isInteger(given) || given < 0 || given > most)
      throw new XcellError(`${name} must be an integer from 0 to ${most}`);
  };
  /** A split, which the file counts as a number (CT_Pane). */
  const size = (name: string, given: number | undefined, most: number) => {
    if (given === undefined) return;
    if (!Number.isFinite(given) || given < 0 || given > most)
      throw new XcellError(`${name} must be a number from 0 to ${most}`);
  };
  const zoom = (
    name: string,
    given: number | undefined,
    had: number | undefined,
    /** Whether `0` is a value of its own there: the automatic setting. */
    auto = false,
  ) => {
    if (given === undefined || same(given, had)) return;
    if (auto && given === 0) return;
    if (!Number.isInteger(given) || given < MIN_ZOOM || given > MAX_ZOOM)
      throw new XcellError(
        `${name} must be ${auto ? '0 (automatic) or ' : ''}an integer from ${MIN_ZOOM} to ${MAX_ZOOM}`,
      );
  };
  const cell = (name: string, given: string | undefined) => {
    if (given !== undefined && !parseAddress(given))
      throw new XcellError(`${name} must be one cell, like 'B2': ${given}`);
  };
  if (!same(view.workbookView, held?.workbookView)) {
    whole('a view’s workbook view', view.workbookView, 65535);
    // The window is the one at that place in the workbook's own views,
    // and a view of a window that is not there is a view of nothing.
    if (view.workbookView !== undefined && view.workbookView >= windows)
      throw new XcellError(
        `a view’s workbook view must be from 0 to ${windows - 1}: the workbook opens in ${windows} window${windows === 1 ? '' : 's'}`,
      );
  }
  zoom('a view’s zoom', view.zoom, held?.zoom);
  // `zoomScaleNormal` is the one of the two the file lets say automatic
  // (ISO/IEC 29500, CT_SheetView); `zoomScale` is 10 to 400 and nothing else.
  zoom('a view’s normal zoom', view.normalZoom, held?.normalZoom, true);
  cell('a view’s top-left cell', view.topLeftCell);
  cell('a view’s active cell', view.activeCell);
  if (
    view.layout !== undefined &&
    !['normal', 'pageBreakPreview', 'pageLayout'].includes(view.layout)
  )
    throw new XcellError(
      `a view’s layout must be 'normal', 'pageBreakPreview' or 'pageLayout': ${view.layout}`,
    );
  const pane = view.pane;
  if (pane !== undefined) {
    cell('a pane’s top-left cell', pane.topLeftCell);
    if (
      pane.active !== undefined &&
      !['topLeft', 'topRight', 'bottomLeft', 'bottomRight'].includes(
        pane.active,
      )
    )
      throw new XcellError(
        `a pane’s active corner must be 'topLeft', 'topRight', 'bottomLeft' or 'bottomRight': ${pane.active}`,
      );
    const had = pane.frozen === held?.pane?.frozen ? held?.pane : undefined;
    if (pane.frozen) {
      if (!same(pane.x, had?.x))
        whole('a frozen pane’s columns', pane.x, MAX_COLUMNS - 1);
      if (!same(pane.y, had?.y))
        whole('a frozen pane’s rows', pane.y, MAX_ROWS - 1);
    } else {
      // A split that is not frozen is twentieths of a point, which the
      // file counts as a number: Excel writes them whole and opens the
      // ones that are not (measured 2026-11-30).
      size('a split pane’s width', pane.x, 0xffffffff);
      size('a split pane’s height', pane.y, 0xffffffff);
    }
  }
  return view;
}
