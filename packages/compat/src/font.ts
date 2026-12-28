import type { Color, Font, UnderlineStyle } from '@xcelljs/core';

/**
 * A colour as ExcelJS writes one. ExcelJS spells the hex form `argb`; the
 * core spells it `rgb` and takes the same `AARRGGBB` text.
 */
export interface CompatColor {
  argb?: string;
  theme?: number;
  indexed?: number;
  tint?: number;
}

/**
 * A font as ExcelJS writes one (ExcelJS 4.4.0 `Font`). The differences from
 * the core font are the colour's name, `underline`, which ExcelJS writes as
 * `true` for a single underline, and the properties ExcelJS does not model
 * (`shadow`, `condense`, `extend`), which a round trip through compat keeps
 * because the core keeps them.
 */
export interface CompatFont {
  name?: string;
  size?: number;
  family?: number;
  scheme?: 'minor' | 'major' | 'none';
  charset?: number;
  color?: CompatColor;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean | UnderlineStyle;
  vertAlign?: 'superscript' | 'subscript';
  strike?: boolean;
  outline?: boolean;
}

export function toCoreColor(color: CompatColor): Color {
  const { argb, ...rest } = color;
  return argb === undefined ? rest : { ...rest, rgb: argb };
}

export function fromCoreColor(color: Color): CompatColor {
  const { rgb, auto, ...rest } = color;
  void auto; // ExcelJS has no `auto` colour; the core keeps it in the file.
  return rgb === undefined ? rest : { ...rest, argb: rgb };
}

export function toCoreFont(font: CompatFont): Font {
  const { color, underline, ...rest } = font;
  return {
    ...rest,
    ...(color === undefined ? {} : { color: toCoreColor(color) }),
    ...(underline === undefined
      ? {}
      : { underline: underline === true ? 'single' : underline || 'none' }),
  };
}

export function fromCoreFont(font: Font): CompatFont {
  const {
    color,
    underline,
    vertAlign,
    extra,
    shadow,
    condense,
    extend,
    ...rest
  } = font;
  // Kept by the core, not modelled by ExcelJS; left out of the compat shape.
  void extra;
  void shadow;
  void condense;
  void extend;
  return {
    ...rest,
    ...(color === undefined ? {} : { color: fromCoreColor(color) }),
    // ExcelJS writes `true` for a single underline and nothing for none.
    ...(underline === undefined
      ? {}
      : { underline: underline === 'single' ? true : underline }),
    ...(vertAlign === undefined || vertAlign === 'baseline'
      ? {}
      : { vertAlign }),
  };
}
