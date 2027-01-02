import type { Worksheet as CoreWorksheet } from '@xcelljs/core';

import type { CompatColor } from './font';

import { XcellError } from '@xcelljs/core';

import { toCoreColor } from './font';

/**
 * The bucket ExcelJS calls `worksheet.properties`. ExcelJS holds a plain
 * object; here each name reads and writes the sheet itself, so
 * `ws.properties.tabColor = …` reaches the file the way an assignment to
 * `ws.pageSetup` does. The names are ExcelJS's, not the core's.
 */
export interface SheetPropertiesLike {
  tabColor?: CompatColor | undefined;
  outlineLevelCol?: number | undefined;
  outlineLevelRow?: number | undefined;
  defaultRowHeight?: number | undefined;
  defaultColWidth?: number | undefined;
  outlineProperties?: OutlinePropertiesLike | undefined;
  /** Named but not modelled — reading or setting it says so. */
  dyDescent?: number | undefined;
}

/** Where group summaries sit, as ExcelJS writes them. */
export interface OutlinePropertiesLike {
  summaryBelow?: boolean | undefined;
  summaryRight?: boolean | undefined;
}

const NAMES = [
  'tabColor',
  'outlineLevelCol',
  'outlineLevelRow',
  'defaultRowHeight',
  'defaultColWidth',
  'outlineProperties',
  'dyDescent',
] as const;

/**
 * A live view of one sheet's properties. The names above are **own**
 * properties, so spreading or `JSON.stringify`ing the bucket reads the
 * sheet as it stands, the way it would read ExcelJS's plain object.
 */
export class SheetProperties {
  // Each name below is installed by the constructor as an own, enumerable
  // accessor over the sheet; `declare` says so without emitting a field.
  declare tabColor?: CompatColor | undefined;
  declare outlineLevelCol?: number | undefined;
  declare outlineLevelRow?: number | undefined;
  declare defaultRowHeight?: number | undefined;
  declare defaultColWidth?: number | undefined;
  declare outlineProperties?: OutlinePropertiesLike | undefined;
  declare dyDescent?: number | undefined;

  /**
   * The names this bucket has been told. A streamed sheet says its
   * properties before its rows and so carries over just these: what
   * nobody said is what the sheet would write anyway. It is a private
   * field, so it is not spread or stringified with the names themselves.
   */
  readonly #told = new Set<SheetPropertyName>();

  get assigned(): ReadonlySet<SheetPropertyName> {
    return this.#told;
  }

  // The sheet and the guard are held in the closure, not in fields: the
  // names are the bucket's own properties, so an own field would be
  // spread and stringified along with them.
  constructor(core: CoreWorksheet, tooLate?: () => void) {
    const told = this.#told;
    const changed = (name: SheetPropertyName) => {
      tooLate?.();
      told.add(name);
    };
    // The two objects are made once and handed out again each time, so
    // `ws.properties.tabColor.argb = …` reaches the sheet the way it
    // does with ExcelJS's plain objects.
    const tab = view<CompatColor>(COLOUR_NAMES, {
      get: (name) => {
        const color = core.tabColor;
        return color && color[name === 'argb' ? 'rgb' : name];
      },
      set: (name, value) => {
        changed('tabColor');
        core.tabColor = {
          ...core.tabColor,
          [name === 'argb' ? 'rgb' : name]: value,
        };
      },
    });
    const outline = view<OutlinePropertiesLike>(OUTLINE_NAMES, {
      get: (name) =>
        name === 'summaryBelow'
          ? core.summaryRowsBelow
          : core.summaryColumnsRight,
      set: (name, value) => {
        changed('outlineProperties');
        if (name === 'summaryBelow') core.summaryRowsBelow = value as boolean;
        else core.summaryColumnsRight = value as boolean;
      },
    });
    for (const name of NAMES)
      Object.defineProperty(this, name, {
        enumerable: true,
        configurable: true,
        get: () =>
          name === 'tabColor'
            ? core.tabColor && shownAsHeld(tab, COLOUR_NAMES)
            : name === 'outlineProperties'
              ? outline
              : read(core, name),
        set: (value: unknown) => {
          changed(name);
          write(core, name, value);
        },
      });
  }
}

/** One of the names the bucket carries. */
export type SheetPropertyName = (typeof NAMES)[number];

/** The names ExcelJS gives a colour; `auto` is the core's alone. */
const COLOUR_NAMES = ['argb', 'theme', 'indexed', 'tint'] as const;
const OUTLINE_NAMES = ['summaryBelow', 'summaryRight'] as const;

/**
 * Lists only the names that hold something, as ExcelJS's plain object
 * does: a colour of `{ argb }` has one key, and not three empty ones.
 */
function shownAsHeld<T extends object>(
  held: T,
  names: readonly (keyof T & string)[],
): T {
  for (const name of names)
    Object.defineProperty(held, name, { enumerable: held[name] !== undefined });
  return held;
}

/** An object of own, enumerable accessors over something else. */
function view<T>(
  names: readonly (keyof T & string)[],
  on: {
    get: (name: keyof T & string) => unknown;
    set: (name: keyof T & string, value: unknown) => void;
  },
): T {
  const out = {} as T;
  for (const name of names)
    Object.defineProperty(out, name, {
      enumerable: true,
      configurable: true,
      get: () => on.get(name),
      set: (value: unknown) => {
        on.set(name, value);
      },
    });
  return out;
}

function read(core: CoreWorksheet, name: SheetPropertyName): unknown {
  switch (name) {
    case 'outlineLevelCol':
      return core.columnOutlineLevel;
    case 'outlineLevelRow':
      return core.rowOutlineLevel;
    case 'defaultRowHeight':
      return core.defaultRowHeight;
    case 'dyDescent':
      return core.rowDescent;
    default:
      return core.defaultColumnWidth;
  }
}

function write(
  core: CoreWorksheet,
  name: SheetPropertyName,
  value: unknown,
): void {
  switch (name) {
    case 'tabColor':
      // `null` goes the way `undefined` does, as it does for `ws.fill`.
      core.tabColor =
        value === undefined || value === null
          ? undefined
          : toCoreColor(value as CompatColor);
      return;
    case 'outlineLevelCol':
      core.columnOutlineLevel = value as number;
      return;
    case 'outlineLevelRow':
      core.rowOutlineLevel = value as number;
      return;
    case 'defaultRowHeight':
      // ExcelJS writes a `<sheetFormatPr>` with no height at all for
      // `undefined`, and ECMA-376's CT_SheetFormatPr requires the
      // attribute, so it is refused.
      if (value === undefined)
        throw new XcellError(
          'a sheet needs a defaultRowHeight; ExcelJS writes a <sheetFormatPr> without one, which CT_SheetFormatPr requires',
        );
      core.defaultRowHeight = value as number;
      return;
    case 'defaultColWidth':
      core.defaultColumnWidth = value as number | undefined;
      return;
    case 'dyDescent':
      // `<sheetFormatPr>` holds it as `x14ac:dyDescent`; the core
      // declares that namespace on the element where the file binds
      // no prefix for it.
      core.rowDescent = value as number | undefined;
      return;
    default: {
      // ExcelJS replaces the whole `outlineProperties` object and writes
      // `<outlinePr>` from it, so a side it does not name falls back to
      // Excel's own default of `true`; this does the same rather than
      // merging into where the sheet stood. Both sides are looked at
      // before either is written, so a bad one leaves neither changed.
      const outline = (value ?? {}) as OutlinePropertiesLike;
      const below = outline.summaryBelow ?? true;
      const right = outline.summaryRight ?? true;
      for (const side of [below, right])
        if (typeof side !== 'boolean')
          throw new TypeError('summary positions must be true or false');
      core.summaryRowsBelow = below;
      core.summaryColumnsRight = right;
    }
  }
}

/**
 * Applies a properties bucket given to `addWorksheet`. Names the sheet
 * does not have are refused rather than dropped, and a name the sheet
 * turns down puts the ones before it back where they were: the sheet
 * itself stays (the core cannot take one away, and ExcelJS keeps it
 * too), but it is left saying what a sheet added without properties
 * says. What that puts back is read through the same names, so markup
 * the sheet would not otherwise carry can stay behind — `customHeight`,
 * an `<outlinePr>` — holding the value a new sheet has anyway.
 */
export function applyProperties(
  bucket: SheetProperties,
  properties: SheetPropertiesLike,
): void {
  const others = Object.keys(properties).filter(
    (key) => !(NAMES as readonly string[]).includes(key),
  );
  if (others.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${others.map((key) => `\`${key}\``).join(', ')} in worksheet properties yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  // A flat spread would keep the two live objects, which answer with
  // whatever the sheet says at the time; these are copies of now.
  const before: SheetPropertiesLike = {
    ...bucket,
    tabColor: bucket.tabColor && { ...bucket.tabColor },
    outlineProperties: { ...bucket.outlineProperties },
  };
  const done: SheetPropertyName[] = [];
  const loose = bucket as SheetPropertiesLike;
  try {
    for (const name of NAMES)
      if (properties[name] !== undefined) {
        loose[name] = properties[name] as never;
        done.push(name);
      }
  } catch (error) {
    // A height the sheet never had cannot be unsaid, and nothing else
    // can be left undefined, so that one name alone is left as it is.
    for (const name of done)
      if (name !== 'defaultRowHeight' || before[name] !== undefined)
        loose[name] = before[name] as never;
    throw error;
  }
}
