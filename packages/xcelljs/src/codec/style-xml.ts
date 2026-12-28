import type {
  Alignment,
  Border,
  BorderEdge,
  BorderEdgeName,
  CellFormat,
  Color,
  DifferentialStyle,
  Fill,
  Font,
  GradientStop,
  Protection,
} from '../model/style';
import type { XmlAttribute } from '../xml';
import type { Spelling } from './namespace';
import type { OutlineNode } from './outline';

import { escapeAttribute } from '../xml';
import { bind } from './namespace';
import { markup, outline } from './outline';
import { attributeNames, startTagEnd } from './tag';

/** Parsing and serializing of style records (ECMA-376 18.8) and rich-text run properties. */

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
/** Like Mutable, but fields may be assigned `undefined`; strip them before returning. */
type Loose<T> = { -readonly [K in keyof T]?: T[K] | undefined };

function attribute(
  node: { attributes: readonly XmlAttribute[] },
  name: string,
): string | undefined {
  return node.attributes.find((a) => a.name === name)?.value;
}

function bool(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  return value === '1' || value === 'true';
}

function num(value: string | undefined): number | undefined {
  if (value === undefined || value.trim() === '') return undefined;
  const n = Number(value);
  return Number.isFinite(n) ? n : undefined;
}

function attrs(
  values: Record<string, string | number | boolean | undefined>,
): string {
  let out = '';
  for (const [name, value] of Object.entries(values)) {
    if (value === undefined) continue;
    const text =
      typeof value === 'boolean' ? (value ? '1' : '0') : String(value);
    out += ` ${name}="${escapeAttribute(text)}"`;
  }
  return out;
}

/**
 * A child's markup made self-contained: namespace declarations on the record
 * element (`<font xmlns:z="…">`) are copied onto the child, so the markup stays
 * valid when it is written into a different record or a regenerated one.
 */
export function detached(
  xml: string,
  root: OutlineNode,
  child: OutlineNode,
): string {
  const own = new Set(child.attributes.map((a) => a.name));
  const declarations = root.attributes
    .filter(
      (a) =>
        (a.name === 'xmlns' || a.name.startsWith('xmlns:')) && !own.has(a.name),
    )
    .map((a) => ` ${a.name}="${escapeAttribute(a.value)}"`)
    .join('');
  const text = markup(xml, child);
  if (!declarations) return text;
  const nameEnd = 1 + child.name.length;
  return text.slice(0, nameEnd) + declarations + text.slice(nameEnd);
}

/**
 * Adds attributes to the start tag of `markup`, skipping names it already has.
 * Used to carry a record element's unmodelled attributes (`xmlns:*`,
 * `mc:Ignorable`, …) onto a regenerated or derived record.
 */
export function withElementAttributes(
  markup: string,
  attributes: readonly XmlAttribute[],
): string {
  const close = startTagEnd(markup) - 1;
  const tag = markup
    .slice(0, markup[close - 1] === '/' ? close - 1 : close)
    .trimEnd();
  const end = tag.length;
  const names = attributeNames(tag);
  const extra = attributes
    .filter((a) => !names.has(a.name))
    .map((a) => ` ${a.name}="${escapeAttribute(a.value)}"`)
    .join('');
  return tag + extra + markup.slice(end);
}

// ---------------------------------------------------------------- color

export function parseColor(node: {
  attributes: readonly XmlAttribute[];
}): Color {
  const color: Mutable<Color> = {};
  const rgb = attribute(node, 'rgb');
  if (rgb !== undefined) color.rgb = rgb.toUpperCase();
  const theme = num(attribute(node, 'theme'));
  if (theme !== undefined) color.theme = theme;
  const indexed = num(attribute(node, 'indexed'));
  if (indexed !== undefined) color.indexed = indexed;
  const tint = num(attribute(node, 'tint'));
  if (tint !== undefined) color.tint = tint;
  if (attribute(node, 'auto') !== undefined)
    color.auto = bool(attribute(node, 'auto'), false);
  return color;
}

export function serializeColor(tag: string, color: Color): string {
  return `<${tag}${attrs({
    auto: color.auto,
    indexed: color.indexed,
    rgb: color.rgb,
    theme: color.theme,
    tint: color.tint,
  })}/>`;
}

// ---------------------------------------------------------------- font

type FontFlag =
  'bold' | 'italic' | 'strike' | 'condense' | 'extend' | 'outline' | 'shadow';
// Maps, not object literals: a child named `constructor` or `toString` must not
// match an Object.prototype member.
const FLAG_TAGS = new Map<string, FontFlag>([
  ['b', 'bold'],
  ['i', 'italic'],
  ['strike', 'strike'],
  ['condense', 'condense'],
  ['extend', 'extend'],
  ['outline', 'outline'],
  ['shadow', 'shadow'],
]);

/** Parses `<font>` or a rich-text run's `<rPr>` (which spells the name `rFont`). */
export function parseFont(xml: string, ns: Spelling): Font {
  const root = outline(xml, 1);
  const font: Loose<Font> = {};
  let extra = '';
  for (const child of root.children) {
    const local = ns.local(child.name);
    const val = attribute(child, 'val');
    const flag = local === undefined ? undefined : FLAG_TAGS.get(local);
    if (flag) font[flag] = bool(val, true);
    else if (local === 'u')
      font.underline = (val ?? 'single') as Font['underline'] & string;
    else if (local === 'vertAlign') font.vertAlign = val as Font['vertAlign'];
    else if (local === 'sz') font.size = num(val);
    else if (local === 'color') font.color = parseColor(child);
    else if (local === 'name' || local === 'rFont') font.name = val;
    else if (local === 'family') font.family = num(val);
    else if (local === 'charset') font.charset = num(val);
    else if (local === 'scheme') font.scheme = val as Font['scheme'];
    else extra += detached(xml, root, child);
  }
  if (extra) font.extra = extra;
  return stripUndefined(font) as Font;
}

/**
 * A font as a cell's `<font>`, as a rich-text run's `<rPr>`, or as the
 * `<font>` of a `<dxf>`.
 *
 * A cell's font and a run's say everything about the text, so a flag that is
 * off is left out, as Excel does: `<b val="0"/>` says the same, but ExcelJS
 * (4.4.0) reads it as bold. A `<dxf>` changes the font under it, where a flag
 * that is off turns bold off and one left out keeps it: there it is written.
 */
export function serializeFont(
  font: Font,
  ns: Spelling,
  as: 'font' | 'run' | 'dxf' = 'font',
): string {
  const run = as === 'run';
  const q = (local: string) => ns.qualify(local);
  const val = (local: string, value: string | number | undefined) =>
    value === undefined ? '' : `<${q(local)}${attrs({ val: value })}/>`;
  let body = '';
  for (const [tag, flag] of FLAG_TAGS) {
    if (font[flag]) body += `<${q(tag)}/>`;
    else if (font[flag] === false && as === 'dxf')
      body += `<${q(tag)} val="0"/>`;
  }
  if (font.underline !== undefined)
    body +=
      font.underline === 'single' ? `<${q('u')}/>` : val('u', font.underline);
  body += val('vertAlign', font.vertAlign);
  body += val('sz', font.size);
  if (font.color) body += serializeColor(q('color'), font.color);
  body += val(run ? 'rFont' : 'name', font.name);
  body += val('family', font.family);
  body += val('charset', font.charset);
  body += val('scheme', font.scheme);
  body += font.extra ?? '';
  const tag = q(run ? 'rPr' : 'font');
  return body ? `<${tag}>${body}</${tag}>` : `<${tag}/>`;
}

// ---------------------------------------------------------------- fill

export function parseFill(xml: string, ns: Spelling): Fill {
  // Three deep: a gradient's colours sit under its `<stop>` elements.
  const root = outline(xml, 3);
  for (const child of root.children) {
    const local = ns.local(child.name);
    if (local === 'gradientFill') return parseGradient(child, ns);
    if (local === 'patternFill') {
      const fill: Mutable<Extract<Fill, { type: 'pattern' }>> = {
        type: 'pattern',
      };
      const pattern = attribute(child, 'patternType');
      if (pattern !== undefined)
        fill.pattern = pattern as typeof fill.pattern & string;
      for (const color of child.children) {
        const name = ns.local(color.name);
        if (name === 'fgColor') fill.fgColor = parseColor(color);
        else if (name === 'bgColor') fill.bgColor = parseColor(color);
      }
      return fill;
    }
  }
  return { type: 'pattern' };
}

/** `<gradientFill>` (ECMA-376 18.8.24), whose only children are `<stop>`. */
function parseGradient(
  node: OutlineNode,
  ns: Spelling,
): Extract<Fill, { type: 'gradient' }> {
  const fill: Loose<Extract<Fill, { type: 'gradient' }>> = { type: 'gradient' };
  const kind = attribute(node, 'type');
  if (kind === 'linear' || kind === 'path') fill.gradient = kind;
  fill.degree = num(attribute(node, 'degree'));
  for (const side of GRADIENT_SIDES) fill[side] = num(attribute(node, side));
  // A `<gradientFill>` may bind its own prefix for the stops under it,
  // so the names are read against the namespaces in scope rather than
  // the one the part's root happens to use.
  const inside = bind(ns.bindings, node.attributes);
  const stops: GradientStop[] = [];
  for (const child of node.children) {
    if (!ns.isBound(child.name, 'stop', inside, child.attributes)) continue;
    const stop: Mutable<GradientStop> = {
      position: num(attribute(child, 'position')) ?? 0,
    };
    const under = bind(inside, child.attributes);
    for (const inner of child.children)
      if (ns.isBound(inner.name, 'color', under, inner.attributes))
        stop.color = parseColor(inner);
    stops.push(stop);
  }
  fill.stops = stops;
  return stripUndefined(fill) as Extract<Fill, { type: 'gradient' }>;
}

/** The sides of the rectangle a path gradient runs out from. */
const GRADIENT_SIDES = ['left', 'right', 'top', 'bottom'] as const;

function serializeGradient(
  fill: Extract<Fill, { type: 'gradient' }>,
  ns: Spelling,
): string {
  const q = (local: string) => ns.qualify(local);
  let body = '';
  for (const stop of fill.stops) {
    const color = stop.color ? serializeColor(q('color'), stop.color) : '';
    const open = `${q('stop')}${attrs({ position: stop.position })}`;
    body += color ? `<${open}>${color}</${q('stop')}>` : `<${open}/>`;
  }
  const open =
    `${q('gradientFill')}` +
    attrs({
      type: fill.gradient,
      degree: fill.degree,
      left: fill.left,
      right: fill.right,
      top: fill.top,
      bottom: fill.bottom,
    });
  return body ? `<${open}>${body}</${q('gradientFill')}>` : `<${open}/>`;
}

export function serializeFill(fill: Fill, ns: Spelling): string {
  const q = (local: string) => ns.qualify(local);
  if (fill.type === 'gradient')
    return `<${q('fill')}>${serializeGradient(fill, ns)}</${q('fill')}>`;
  let colors = '';
  if (fill.fgColor) colors += serializeColor(q('fgColor'), fill.fgColor);
  if (fill.bgColor) colors += serializeColor(q('bgColor'), fill.bgColor);
  const open = `${q('patternFill')}${attrs({ patternType: fill.pattern })}`;
  const pattern = colors
    ? `<${open}>${colors}</${q('patternFill')}>`
    : `<${open}/>`;
  return `<${q('fill')}>${pattern}</${q('fill')}>`;
}

// ---------------------------------------------------------------- border

const EDGE_ALIASES = new Map<string, BorderEdgeName>([
  ['left', 'left'],
  ['start', 'left'],
  ['right', 'right'],
  ['end', 'right'],
  ['top', 'top'],
  ['bottom', 'bottom'],
  ['diagonal', 'diagonal'],
  ['vertical', 'vertical'],
  ['horizontal', 'horizontal'],
]);

export function parseBorder(xml: string, ns: Spelling): Border {
  const root = outline(xml, 2);
  const border: Mutable<Border> = {};
  for (const flag of ['diagonalUp', 'diagonalDown', 'outline'] as const) {
    const value = attribute(root, flag);
    if (value !== undefined) border[flag] = bool(value, false);
  }
  let extra = '';
  for (const child of root.children) {
    const local = ns.local(child.name);
    const edge = local === undefined ? undefined : EDGE_ALIASES.get(local);
    if (!edge) {
      extra += detached(xml, root, child);
      continue;
    }
    const value: Mutable<BorderEdge> = {};
    const style = attribute(child, 'style');
    if (style !== undefined)
      value.style = style as BorderEdge['style'] & string;
    const color = child.children.find((c) => ns.is(c.name, 'color'));
    if (color) value.color = parseColor(color);
    border[edge] = value;
  }
  if (extra) border.extra = extra;
  return border;
}

/** Edges in schema order (CT_Border). Excel writes all five main edges even when empty. */
const EDGE_ORDER = [
  'left',
  'right',
  'top',
  'bottom',
  'diagonal',
  'vertical',
  'horizontal',
] as const;

export function serializeBorder(border: Border, ns: Spelling): string {
  const q = (local: string) => ns.qualify(local);
  let body = '';
  for (const edge of EDGE_ORDER) {
    const value = border[edge];
    if (!value && (edge === 'vertical' || edge === 'horizontal')) continue;
    const open = `${q(edge)}${attrs({ style: value?.style })}`;
    body += value?.color
      ? `<${open}>${serializeColor(q('color'), value.color)}</${q(edge)}>`
      : `<${open}/>`;
  }
  body += border.extra ?? '';
  const tag = q('border');
  return `<${tag}${attrs({
    diagonalUp: border.diagonalUp,
    diagonalDown: border.diagonalDown,
    outline: border.outline,
  })}>${body}</${tag}>`;
}

// ---------------------------------------------------------------- cell format

const ALIGNMENT_NUMBERS = [
  'indent',
  'relativeIndent',
  'textRotation',
  'readingOrder',
] as const;
const ALIGNMENT_FLAGS = ['wrapText', 'shrinkToFit', 'justifyLastLine'] as const;
const XF_FLAGS = [
  'applyNumberFormat',
  'applyFont',
  'applyFill',
  'applyBorder',
  'applyAlignment',
  'applyProtection',
  'quotePrefix',
  'pivotButton',
] as const;

function parseAlignment(node: OutlineNode): Alignment {
  const alignment: Loose<Alignment> = {};
  const horizontal = attribute(node, 'horizontal');
  if (horizontal !== undefined)
    alignment.horizontal = horizontal as Alignment['horizontal'];
  const vertical = attribute(node, 'vertical');
  if (vertical !== undefined)
    alignment.vertical = vertical as Alignment['vertical'];
  for (const name of ALIGNMENT_NUMBERS) {
    const value = num(attribute(node, name));
    if (value !== undefined) alignment[name] = value;
  }
  for (const name of ALIGNMENT_FLAGS) {
    const value = attribute(node, name);
    if (value !== undefined) alignment[name] = bool(value, false);
  }
  return stripUndefined(alignment) as Alignment;
}

function parseProtection(node: OutlineNode): Protection {
  const protection: Mutable<Protection> = {};
  for (const name of ['locked', 'hidden'] as const) {
    const value = attribute(node, name);
    if (value !== undefined) protection[name] = bool(value, false);
  }
  return protection;
}

export function parseCellFormat(xml: string, ns: Spelling): CellFormat {
  const root = outline(xml, 1);
  const format: Mutable<CellFormat> = {
    numFmtId: num(attribute(root, 'numFmtId')) ?? 0,
    fontId: num(attribute(root, 'fontId')) ?? 0,
    fillId: num(attribute(root, 'fillId')) ?? 0,
    borderId: num(attribute(root, 'borderId')) ?? 0,
  };
  const xfId = num(attribute(root, 'xfId'));
  if (xfId !== undefined) format.xfId = xfId;
  for (const name of XF_FLAGS) {
    const value = attribute(root, name);
    if (value !== undefined) format[name] = bool(value, false);
  }
  let extra = '';
  for (const child of root.children) {
    const local = ns.local(child.name);
    if (local === 'alignment') format.alignment = parseAlignment(child);
    else if (local === 'protection') format.protection = parseProtection(child);
    else extra += detached(xml, root, child);
  }
  if (extra) format.extra = extra;
  return format;
}

/** `<alignment>`, or nothing where there is none to write. */
function serializeAlignment(
  alignment: Alignment | undefined,
  ns: Spelling,
): string {
  if (!alignment || Object.keys(alignment).length === 0) return '';
  return `<${ns.qualify('alignment')}${attrs({
    horizontal: alignment.horizontal,
    vertical: alignment.vertical,
    textRotation: alignment.textRotation,
    wrapText: alignment.wrapText,
    indent: alignment.indent,
    relativeIndent: alignment.relativeIndent,
    justifyLastLine: alignment.justifyLastLine,
    shrinkToFit: alignment.shrinkToFit,
    readingOrder: alignment.readingOrder,
  })}/>`;
}

/** `<protection>`, or nothing where there is none to write. */
function serializeProtection(
  protection: Protection | undefined,
  ns: Spelling,
): string {
  if (!protection || Object.keys(protection).length === 0) return '';
  return `<${ns.qualify('protection')}${attrs({
    locked: protection.locked,
    hidden: protection.hidden,
  })}/>`;
}

export function serializeCellFormat(format: CellFormat, ns: Spelling): string {
  const q = (local: string) => ns.qualify(local);
  let body = '';
  body += serializeAlignment(format.alignment, ns);
  body += serializeProtection(format.protection, ns);
  body += format.extra ?? '';
  const open = `${q('xf')}${attrs({
    numFmtId: format.numFmtId,
    fontId: format.fontId,
    fillId: format.fillId,
    borderId: format.borderId,
    xfId: format.xfId,
    quotePrefix: format.quotePrefix,
    pivotButton: format.pivotButton,
    applyNumberFormat: format.applyNumberFormat,
    applyFont: format.applyFont,
    applyFill: format.applyFill,
    applyBorder: format.applyBorder,
    applyAlignment: format.applyAlignment,
    applyProtection: format.applyProtection,
  })}`;
  return body ? `<${open}>${body}</${q('xf')}>` : `<${open}/>`;
}

function stripUndefined<T extends object>(value: T): T {
  for (const key of Object.keys(value) as (keyof T)[]) {
    if (value[key] === undefined) delete value[key];
  }
  return value;
}

// ---------------------------------------------------------------- dxf

/**
 * A differential format as stored: what xcelljs models, plus the children
 * it does not (`extLst`) as raw markup.
 */
export interface StoredDxf extends DifferentialStyle {
  readonly extra?: string;
}

/**
 * Parses a `<dxf>`. A differential fill spells a solid fill without a
 * pattern type and with its color as `bgColor`; it is read back as a solid
 * fill whose color is `fgColor`, as cell fills have it.
 */
export function parseDxf(xml: string, ns: Spelling): StoredDxf {
  const root = outline(xml, 1);
  const dxf: Loose<StoredDxf> = {};
  let extra = '';
  // The prefixes the part is written with, and any the `<dxf>` binds
  // for itself (`<dxf xmlns:p="…"><p:alignment/></dxf>`).
  const bindings = bind(ns.bindings, root.attributes);
  for (const child of root.children) {
    const local =
      ns.local(child.name) ??
      ns.localBound(child.name, bindings, child.attributes);
    const part = () => detached(xml, root, child);
    if (local === 'font') dxf.font = parseFont(part(), ns);
    else if (local === 'numFmt')
      dxf.numberFormat = attribute(child, 'formatCode');
    else if (local === 'border') {
      // Empty edges (`<left/>`) change nothing in a differential format.
      const border: Record<string, unknown> = { ...parseBorder(part(), ns) };
      for (const [edge, value] of Object.entries(border))
        if (
          typeof value === 'object' &&
          Object.keys(value as object).length === 0
        )
          delete border[edge];
      dxf.border = border as Border;
    } else if (local === 'alignment') dxf.alignment = parseAlignment(child);
    else if (local === 'protection') dxf.protection = parseProtection(child);
    else if (local === 'fill') {
      const fill = parseFill(part(), ns);
      if (
        fill.type === 'pattern' &&
        (fill.pattern === undefined || fill.pattern === 'solid')
      ) {
        const color = fill.bgColor ?? fill.fgColor;
        dxf.fill = color
          ? { type: 'pattern', pattern: 'solid', fgColor: color }
          : { type: 'pattern' };
      } else {
        dxf.fill = fill;
      }
    } else {
      extra += detached(xml, root, child);
    }
  }
  if (extra) dxf.extra = extra;
  return stripUndefined(dxf) as StoredDxf;
}

/**
 * A new `<dxf>` in CT_Dxf's order — font, numFmt, fill, alignment,
 * border, protection — as Excel writes it.
 */
export function serializeDxf(
  dxf: StoredDxf,
  ns: Spelling,
  numFmtId: number | undefined,
): string {
  const q = (local: string) => ns.qualify(local);
  let body = '';
  if (dxf.font) body += serializeFont(dxf.font, ns, 'dxf');
  if (dxf.numberFormat !== undefined)
    body += `<${q('numFmt')}${attrs({ numFmtId: numFmtId!, formatCode: dxf.numberFormat })}/>`;
  const fill = dxf.fill;
  if (fill?.type === 'pattern' && fill.pattern === 'solid') {
    const color = fill.fgColor ?? fill.bgColor;
    body += color
      ? `<${q('fill')}><${q('patternFill')}>${serializeColor(q('bgColor'), color)}</${q('patternFill')}></${q('fill')}>`
      : `<${q('fill')}><${q('patternFill')}/></${q('fill')}>`;
  } else if (fill) {
    body += serializeFill(fill, ns);
  }
  // CT_Dxf's order puts the alignment between the fill and the border,
  // which is where Excel and ExcelJS write it (4.4.0, 2026-12-03).
  body += serializeAlignment(dxf.alignment, ns);
  if (dxf.border) body += serializeBorder(dxf.border, ns);
  body += serializeProtection(dxf.protection, ns);
  // Only records read from a file have it; it keeps them apart from new ones.
  body += dxf.extra ?? '';
  return body ? `<${q('dxf')}>${body}</${q('dxf')}>` : `<${q('dxf')}/>`;
}
