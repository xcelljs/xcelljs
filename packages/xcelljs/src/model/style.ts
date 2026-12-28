/**
 * Style records, mirroring SpreadsheetML's styles part (ECMA-376 18.8). Records
 * are immutable plain data. A workbook keeps one table per record kind and
 * cells refer to a cell format by index, so changing one cell's style creates
 * a new record instead of mutating a shared one.
 *
 * `extra` carries child elements xcelljs does not model (for example `extLst`)
 * as raw XML, so a record derived from one read from a file keeps them.
 */

/** A color: `rgb`, a `theme` or `indexed` one, or `auto`. */
export interface Color {
  /** `AARRGGBB`. */
  readonly rgb?: string;
  readonly theme?: number;
  readonly indexed?: number;
  /** -1 (darker) … 1 (lighter), applied to `theme` or `indexed`. */
  readonly tint?: number;
  readonly auto?: boolean;
}

export type UnderlineStyle =
  'single' | 'double' | 'singleAccounting' | 'doubleAccounting' | 'none';

export interface Font {
  readonly name?: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: UnderlineStyle;
  readonly strike?: boolean;
  readonly outline?: boolean;
  readonly shadow?: boolean;
  readonly condense?: boolean;
  readonly extend?: boolean;
  readonly color?: Color;
  readonly vertAlign?: 'superscript' | 'subscript' | 'baseline';
  readonly family?: number;
  readonly charset?: number;
  readonly scheme?: 'major' | 'minor' | 'none';
  readonly extra?: string;
}

export type PatternType =
  | 'none'
  | 'solid'
  | 'mediumGray'
  | 'darkGray'
  | 'lightGray'
  | 'darkHorizontal'
  | 'darkVertical'
  | 'darkDown'
  | 'darkUp'
  | 'darkGrid'
  | 'darkTrellis'
  | 'lightHorizontal'
  | 'lightVertical'
  | 'lightDown'
  | 'lightUp'
  | 'lightGrid'
  | 'lightTrellis'
  | 'gray125'
  | 'gray0625';

/** One colour along a gradient, at `position` of the way across it. */
export interface GradientStop {
  /** From 0 to 1. Excel will not open a file whose stop lies outside that. */
  readonly position: number;
  readonly color?: Color;
}

export type Fill =
  | {
      readonly type: 'pattern';
      readonly pattern?: PatternType;
      readonly fgColor?: Color;
      readonly bgColor?: Color;
    }
  | {
      readonly type: 'gradient';
      /**
       * How the colours run: `'linear'` across the cell at an angle,
       * `'path'` out from a rectangle inside it. The file's own default
       * is linear, and a file that does not say is left `undefined`
       * here so that writing it back says no more than it did.
       */
      readonly gradient?: 'linear' | 'path';
      /** The angle a linear gradient runs at, clockwise from the left. */
      readonly degree?: number;
      /**
       * The rectangle a path gradient runs out from, each side as a
       * fraction from 0 to 1 of the cell. Excel will not open a file
       * whose side lies outside that.
       */
      readonly left?: number;
      readonly right?: number;
      readonly top?: number;
      readonly bottom?: number;
      readonly stops: readonly GradientStop[];
    };

export type BorderStyle =
  | 'none'
  | 'thin'
  | 'medium'
  | 'dashed'
  | 'dotted'
  | 'thick'
  | 'double'
  | 'hair'
  | 'mediumDashed'
  | 'dashDot'
  | 'mediumDashDot'
  | 'dashDotDot'
  | 'mediumDashDotDot'
  | 'slantDashDot';

export interface BorderEdge {
  readonly style?: BorderStyle;
  readonly color?: Color;
}

export const BORDER_EDGES = [
  'left',
  'right',
  'top',
  'bottom',
  'diagonal',
  'vertical',
  'horizontal',
] as const;
export type BorderEdgeName = (typeof BORDER_EDGES)[number];

export interface Border {
  readonly left?: BorderEdge;
  readonly right?: BorderEdge;
  readonly top?: BorderEdge;
  readonly bottom?: BorderEdge;
  readonly diagonal?: BorderEdge;
  readonly vertical?: BorderEdge;
  readonly horizontal?: BorderEdge;
  readonly diagonalUp?: boolean;
  readonly diagonalDown?: boolean;
  readonly outline?: boolean;
  readonly extra?: string;
}

export interface Alignment {
  readonly horizontal?:
    | 'general'
    | 'left'
    | 'center'
    | 'right'
    | 'fill'
    | 'justify'
    | 'centerContinuous'
    | 'distributed';
  readonly vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  readonly wrapText?: boolean;
  readonly shrinkToFit?: boolean;
  readonly indent?: number;
  readonly relativeIndent?: number;
  /** 0–180, or 255 for vertical text. */
  readonly textRotation?: number;
  readonly readingOrder?: number;
  readonly justifyLastLine?: boolean;
}

export interface Protection {
  readonly locked?: boolean;
  readonly hidden?: boolean;
}

/** A cell format (`<xf>` in `cellXfs`): indexes into the other tables plus inline parts. */
export interface CellFormat {
  readonly numFmtId: number;
  readonly fontId: number;
  readonly fillId: number;
  readonly borderId: number;
  /** Index into `cellStyleXfs` (the named cell style). */
  readonly xfId?: number;
  readonly alignment?: Alignment;
  readonly protection?: Protection;
  readonly applyNumberFormat?: boolean;
  readonly applyFont?: boolean;
  readonly applyFill?: boolean;
  readonly applyBorder?: boolean;
  readonly applyAlignment?: boolean;
  readonly applyProtection?: boolean;
  readonly quotePrefix?: boolean;
  readonly pivotButton?: boolean;
  readonly extra?: string;
}

/**
 * A differential format (`<dxf>`): what a conditional format changes on top
 * of a cell's own style. Absent parts stay as the cell has them.
 */
export interface DifferentialStyle {
  readonly font?: Font;
  readonly numberFormat?: string;
  readonly fill?: Fill;
  readonly border?: Border;
  readonly alignment?: Alignment;
  readonly protection?: Protection;
}

/** A cell's complete, resolved style: what callers read and write. */
export interface CellStyle {
  /** Number format code, e.g. `General`, `0.00`, `yyyy-mm-dd`. */
  readonly numberFormat: string;
  readonly font: Font;
  readonly fill: Fill;
  readonly border: Border;
  readonly alignment?: Alignment;
  readonly protection?: Protection;
}
