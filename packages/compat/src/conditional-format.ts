import type {
  ConditionalFormat,
  ConditionalFormatEntry,
  ConditionalStyle,
  DifferentialStyle,
  Protection,
  ThresholdInput,
} from '@xcelljs/core';
import type { CfExtensionRule } from '@xcelljs/core';

import type { CompatFont } from './font';
import type { DeepReadonly } from './frozen';
import type { CompatAlignment, CompatBorders, CompatFillLike } from './style';

import { XcellError } from '@xcelljs/core';

import { fromCoreFont, toCoreFont } from './font';
import { deepFreeze } from './frozen';
import { fromCoreAlignment, toCoreAlignment, toCoreProtection } from './style';
import {
  fromCoreBorder,
  fromCoreFill,
  toCoreBorder,
  toCoreFill,
} from './style';

/**
 * A threshold as ExcelJS writes one (`<cfvo>`). ExcelJS types `value` as a
 * number; a `formula` threshold holds a formula, which compat gives and
 * takes as text. `gte` is the file's own and ExcelJS has neither.
 */
export interface CfvoLike {
  /** `autoMin` and `autoMax` are for the ends of a data bar alone. */
  type: ThresholdInput['type'] | 'autoMin' | 'autoMax';
  value?: number | string;
  gte?: boolean;
}

/**
 * The format a rule applies. ExcelJS takes a whole cell style here and
 * writes what Excel's dialog cannot: a font name, an alignment. The core
 * takes what the dialog offers, so the rest is refused by name.
 */
export interface CfStyleLike {
  font?: CompatFont | null | undefined;
  fill?: CompatFillLike | null | undefined;
  border?: CompatBorders | null | undefined;
  /** A format code. ExcelJS reads one back as `{id, formatCode}`. */
  numFmt?: string | { formatCode?: string } | null | undefined;
  alignment?: CompatAlignment | null | undefined;
  protection?: Protection | null | undefined;
}

/** One rule of a conditional formatting (ExcelJS 4.4.0 `ConditionalFormattingRule`). */
export interface CfRuleLike {
  type: string;
  priority?: number | undefined;
  style?: CfStyleLike | null | undefined;
  /** An icon set of its own icons, low to high (ExcelJS's `custom`). */
  icons?: readonly { iconSet: string; iconId: number }[] | null | undefined;
  /**
   * Everything the rule kinds carry beside those, each loose enough for
   * ExcelJS's own declarations to go in as they are: an index signature
   * here would turn every one of its interfaces away at `tsc`, and what
   * a rule cannot carry is named and refused where it is read.
   */
  formulae?: unknown;
  operator?: unknown;
  text?: unknown;
  stopIfTrue?: unknown;
  rank?: unknown;
  percent?: unknown;
  bottom?: unknown;
  aboveAverage?: unknown;
  equal?: unknown;
  stdDev?: unknown;
  cfvo?: unknown;
  color?: unknown;
  iconSet?: unknown;
  showValue?: unknown;
  reverse?: unknown;
  custom?: unknown;
  timePeriod?: unknown;
  gradient?: unknown;
  minLength?: unknown;
  maxLength?: unknown;
  border?: unknown;
  negativeBarColorSameAsPositive?: unknown;
  negativeBarBorderColorSameAsPositive?: unknown;
  axisPosition?: unknown;
  direction?: unknown;
  borderColor?: unknown;
  negativeFillColor?: unknown;
  negativeBorderColor?: unknown;
  axisColor?: unknown;
  /** The name the file gave a rule's Excel 2010 half, as it reads back. */
  x14Id?: string | null | undefined;
}

/** What `ws.addConditionalFormatting` takes. */
export interface ConditionalFormattingLike {
  ref: string;
  rules: readonly CfRuleLike[];
}

/** A rule as `ws.conditionalFormattings` gives it back. */
export interface CfRuleModel {
  readonly type: string;
  readonly priority: number;
  readonly style?: CfStyleLike;
  readonly [key: string]: unknown;
}

/** One `<conditionalFormatting>` of the sheet, as ExcelJS models one. */
export interface ConditionalFormattingModel {
  readonly ref: string;
  readonly rules: readonly CfRuleModel[];
}

/** The keys of a rule that every type carries. */
// `x14Id` names a rule's Excel 2010 half in the file it was read from.
// A rule being added is new, so it is taken and let go: a 2010 rule
// written here is named anew (apps/docs/migration.md).
const COMMON_KEYS = ['type', 'priority', 'style', 'stopIfTrue', 'x14Id'];

/** What each rule type takes beside {@link COMMON_KEYS}. */
const RULE_KEYS: Record<string, readonly string[]> = {
  expression: ['formulae'],
  cellIs: ['formulae', 'operator'],
  top10: ['rank', 'percent', 'bottom'],
  aboveAverage: ['aboveAverage', 'equal', 'stdDev'],
  colorScale: ['cfvo', 'color'],
  iconSet: ['iconSet', 'cfvo', 'showValue', 'reverse', 'custom', 'icons'],
  dataBar: [
    'cfvo',
    'color',
    'showValue',
    'gradient',
    'minLength',
    'maxLength',
    'border',
    'borderColor',
    'negativeBarColorSameAsPositive',
    'negativeFillColor',
    'negativeBarBorderColorSameAsPositive',
    'negativeBorderColor',
    'axisPosition',
    'axisColor',
    'direction',
  ],
  containsText: ['operator', 'text', 'formulae'],
  notContainsText: ['operator', 'text', 'formulae'],
  beginsWith: ['operator', 'text', 'formulae'],
  endsWith: ['operator', 'text', 'formulae'],
  duplicateValues: [],
  uniqueValues: [],
  timePeriod: ['timePeriod', 'formulae'],
};

/**
 * What ExcelJS's `operator` means on a `containsText` rule: the file's own
 * rule type. Its own `containsText` is both a type and an operator, and it
 * writes `type="containsBlanks"` for the others (measured 4.4.0,
 * 2026-11-27) — so the operator is the type.
 */
const TEXT_OPERATORS = [
  'containsText',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
];

/** The core types ExcelJS reads back under a type of their own. */
const OWN_TYPES = [
  'notContainsText',
  'beginsWith',
  'endsWith',
  'duplicateValues',
  'uniqueValues',
];

/** The types that need `text` to say what they look for. */
const NEEDS_TEXT = [
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
];

/**
 * A range of whole columns or rows (`A:C`, `1:3`) as the cells it holds,
 * which is how every other range of a sheet is said; any other as it is.
 */
function cellsOf(range: string): string {
  const columns = /^\$?([a-z]+):\$?([a-z]+)$/i.exec(range);
  if (columns) return `${columns[1]}1:${columns[2]}${MAX_ROW}`;
  const rows = /^\$?(\d+):\$?(\d+)$/.exec(range);
  return rows ? `A${rows[1]}:${LAST_COLUMN}${rows[2]}` : range;
}

/** The last row and column of a sheet. */
const MAX_ROW = 1_048_576;
const LAST_COLUMN = 'XFD';

/** The ranges of a `ref`, which ExcelJS writes as the file does: space-separated. */
export function refRanges(ref: string): string[] {
  if (typeof ref !== 'string')
    throw new XcellError(
      `a conditional formatting needs a ref, not ${JSON.stringify(ref)}`,
    );
  const ranges = ref.split(/\s+/).filter(Boolean).map(cellsOf);
  if (ranges.length === 0)
    throw new XcellError('a conditional formatting needs a ref');
  return ranges;
}

/**
 * The rules of one `addConditionalFormatting`, in the order they are to
 * apply. Nothing is written here: the caller writes once the whole plan is
 * in hand.
 */
export function planConditionalFormatting(cf: ConditionalFormattingLike): {
  ranges: string[];
  rules: ConditionalFormat[];
} {
  if (cf === null || typeof cf !== 'object')
    throw new XcellError('a conditional formatting must be an object');
  const ranges = refRanges(cf.ref);
  const { rules } = cf;
  if (!Array.isArray(rules) || rules.length === 0)
    throw new XcellError('a conditional formatting needs rules');
  // ExcelJS writes the numbers it is given and leaves the order of the
  // array alone; Excel applies the lowest number first. The core numbers
  // the rules itself, counting on from the ones already on the sheet, so
  // the order is what carries here: the rules are sorted by the number
  // they were given (apps/docs/migration.md).
  const ordered = rules
    .map((rule, at) => ({ rule, at, order: priorityOf(rule) }))
    .sort((a, b) => a.order - b.order || a.at - b.at);
  return { ranges, rules: ordered.map(({ rule, at }) => toCoreRule(rule, at)) };
}

/**
 * One `addConditionalFormatting` as the sheet read it: the whole of what
 * was handed over, read **once**, into plain objects. The reading is made
 * by reading the properties, not by `structuredClone`, so an input that is
 * a proxy or a class with getters is read here as
 * {@link planConditionalFormatting} would read it — and the plan is then
 * made from this reading, so a getter that says something different each
 * time cannot part what the sheet says back from what it writes.
 *
 * A shape the plan refuses is handed back as it stands: the refusal is the
 * plan's, and says what it has always said.
 */
export function toldConditionalFormatting(
  cf: ConditionalFormattingLike,
): ConditionalFormattingLike {
  if (cf === null || typeof cf !== 'object') return cf;
  const { ref, rules } = cf;
  return {
    // The ranges as the file spells them, which is how the sheet reads
    // them back: `refRanges` says the same of a ref it cannot read as
    // the plan does.
    ref: typeof ref === 'string' ? refRanges(ref).join(' ') : ref,
    // Every key, the ones no rule carries among them: the plan refuses
    // those by name, and it is given this reading to refuse.
    rules: Array.isArray(rules)
      ? rules.map((rule) => plainCopy(rule) as CfRuleLike)
      : rules,
  };
}

/**
 * What the sheet says back about one `addConditionalFormatting`, from
 * the reading it took: a plain object all the way down, with the keys of
 * a rule it carries and no others — a getter of the caller's that names
 * nothing the sheet writes is not something the sheet says. Nothing of
 * the caller's is read here, so a getter is never asked twice.
 */
export function saidConditionalFormatting(
  told: ConditionalFormattingLike,
): ConditionalFormattingLike {
  return {
    ref: told.ref,
    rules: told.rules.map((rule) => {
      // The plan is made first, so the type is one the sheet knows.
      const carried = [...COMMON_KEYS, ...RULE_KEYS[rule.type]!];
      const copy: CfRuleLike = { type: rule.type };
      const held = rule as unknown as Record<string, unknown>;
      for (const key of carried) {
        const value = held[key];
        if (value !== undefined)
          (copy as unknown as Record<string, unknown>)[key] = saidCopy(value);
      }
      return copy;
    }),
  };
}

/** A copy of what the reading holds, every value of it out in the open. */
function saidCopy(value: unknown): unknown {
  if (Array.isArray(value)) return value.map((one) => saidCopy(one));
  if (typeof value !== 'object' || value === null) return value;
  const copy: Record<string, unknown> = {};
  const held = value as Record<string, unknown>;
  // The reading holds a class's getters out of the way of the plan, and
  // what the sheet says back has no such corners.
  for (const key of Object.getOwnPropertyNames(held))
    copy[key] = saidCopy(held[key]);
  return copy;
}

/**
 * A copy made by reading, so that a proxy or a getter is read through.
 * What a class says through a getter is read and **kept out of the
 * count**: the plan walks the keys an object says it has to refuse the
 * ones no rule carries, and a class's getters were never in that walk.
 */
function plainCopy(
  value: unknown,
  made = new WeakMap<object, unknown>(),
): unknown {
  if (Array.isArray(value)) return value.map((one) => plainCopy(one, made));
  if (typeof value !== 'object' || value === null) return value;
  // A value that holds itself is copied once and pointed at, so that the
  // plan refuses it by name as it always did rather than running out of
  // stack here.
  const seen = made.get(value);
  if (seen !== undefined) return seen;
  const copy: Record<string, unknown> = {};
  made.set(value, copy);
  const held = value as Record<string, unknown>;
  for (const key of Object.keys(value)) copy[key] = plainCopy(held[key], made);
  for (const key of gettersOf(value))
    if (!(key in copy))
      Object.defineProperty(copy, key, {
        value: plainCopy(held[key], made),
        enumerable: false,
        writable: true,
        configurable: true,
      });
  return copy;
}

/**
 * The getters a class puts on the prototypes above an object. The
 * writing reads them by name, so the reading reads them too — the sheet
 * would otherwise say back less than it wrote.
 */
function gettersOf(value: object): string[] {
  const keys = new Set<string>();
  let above: object | null = Object.getPrototypeOf(value) as object | null;
  while (above !== null && above !== Object.prototype) {
    for (const [key, held] of Object.entries(
      Object.getOwnPropertyDescriptors(above),
    ))
      if (held.get !== undefined) keys.add(key);
    above = Object.getPrototypeOf(above) as object | null;
  }
  return [...keys];
}

function priorityOf(rule: CfRuleLike): number {
  const given = rule?.priority;
  if (given === undefined || given === null) return Number.MAX_SAFE_INTEGER;
  if (typeof given !== 'number' || !Number.isFinite(given))
    throw new XcellError(
      `a rule's priority must be a number, not ${JSON.stringify(given)}`,
    );
  return given;
}

function toCoreRule(rule: CfRuleLike, at: number): ConditionalFormat {
  if (rule === null || typeof rule !== 'object')
    throw new XcellError(
      `rule ${at} of a conditional formatting must be an object`,
    );
  const { type } = rule;
  if (typeof type !== 'string' || !Object.hasOwn(RULE_KEYS, type))
    throw new XcellError(
      `@xcelljs/compat does not support \`${String(type)}\` conditional formatting yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  refuse(
    rule as unknown as Record<string, unknown>,
    [...COMMON_KEYS, ...RULE_KEYS[type]!],
    'a conditional format',
  );
  // A rule may paint nothing: Excel writes a `<cfRule>` with no `dxfId`
  // for one, and so does ExcelJS. Its condition still counts, and
  // `stopIfTrue` on it still stops the rules below.
  if (rule.custom === true && (rule.icons === undefined || rule.icons === null))
    throw new XcellError(
      'an icon set with `custom: true` needs the `icons` it draws',
    );
  const style = toCoreStyle(rule.style, type);
  const common = {
    ...(style === undefined ? {} : { style }),
    ...(rule['stopIfTrue'] === true ? { stopIfTrue: true } : {}),
  };
  switch (type) {
    case 'expression':
      return {
        ...common,
        type,
        formula: text(formulae(rule, 1)[0], 'a formula'),
      } as ConditionalFormat;
    case 'timePeriod': {
      // ExcelJS writes the formula the rule was given and works one
      // out from the range when it was given none (4.4.0 measured,
      // 2026-12-01); the core does the same from the range it is put
      // on, so a rule with no formula is handed over without one.
      // Read as every other rule's formulas are read, so a list that
      // is no list, or one formula too many, is named rather than cut.
      const given = formulae(rule, 1)[0];
      return {
        ...common,
        type,
        timePeriod: rule['timePeriod'] as never,
        ...(given === undefined ? {} : { formula: text(given, 'a formula') }),
      } as ConditionalFormat;
    }
    case 'cellIs': {
      const [first, second] = formulae(rule, 2);
      return {
        ...common,
        type,
        operator: (rule['operator'] ?? 'between') as never,
        formula1: value(first),
        ...(second === undefined ? {} : { formula2: value(second) }),
      } as ConditionalFormat;
    }
    case 'top10':
      return {
        ...common,
        type,
        // ExcelJS writes `rank="10"` for a rule that names none
        // (measured 4.4.0, 2026-11-27).
        rank: (rule['rank'] ?? 10) as number,
        ...flag(rule, 'percent'),
        ...flag(rule, 'bottom'),
      } as ConditionalFormat;
    case 'aboveAverage':
      return {
        ...common,
        type,
        // ExcelJS says which side; the core says which side is not it.
        ...(rule['aboveAverage'] === false ? { below: true } : {}),
        ...flag(rule, 'equal'),
        ...(rule['stdDev'] === undefined
          ? {}
          : { stdDev: rule['stdDev'] as number }),
      } as ConditionalFormat;
    case 'colorScale':
      return {
        ...common,
        type,
        colors: ((rule['color'] as { argb?: string }[] | undefined) ?? []).map(
          (color) => fromCompatColor(color),
        ),
        ...thresholds(rule),
      } as ConditionalFormat;
    case 'dataBar':
      return {
        ...common,
        type,
        color: fromCompatColor(rule['color'] as { argb?: string }),
        ...(thresholds(rule, 2) as {
          thresholds?: [ThresholdInput, ThresholdInput];
        }),
        ...flag(rule, 'showValue'),
        ...bar(rule),
      } as ConditionalFormat;
    case 'iconSet':
      return {
        ...common,
        type,
        // ExcelJS's own name for the set it takes by default, which is no
        // name of a file; Excel's is the same lights (4.4.0 README).
        iconSet: (rule['iconSet'] === '3TrafficLights'
          ? '3TrafficLights1'
          : rule['iconSet']) as never,
        ...thresholds(rule),
        ...flag(rule, 'showValue'),
        ...flag(rule, 'reverse'),
        // ExcelJS says `custom: true` beside the icons; the core reads
        // the icons as saying it, so the flag asks for nothing on its
        // own and a set that names none is refused for saying it.
        ...(rule.icons === undefined || rule.icons === null
          ? {}
          : { icons: rule.icons as never }),
      } as ConditionalFormat;
    default:
      return textRule(rule, type, common);
  }
}

/**
 * What only Excel 2010 draws of a data bar. ExcelJS 4.4.0 writes that half
 * for every bar but one saying `gradient: true`, with lengths of 0 and 100
 * where Excel 2007's are 10 and 90 (`databar-ext-xform.js`); a bar saying
 * more beside the gradient has it written here too, rather than lost.
 */
function bar(rule: CfRuleLike): object {
  const held = rule as unknown as Record<string, unknown>;
  const said = (key: string) => held[key] !== undefined && held[key] !== null;
  if (
    rule.gradient === true &&
    !RULE_KEYS['dataBar']!.slice(4).some((key) => said(key))
  )
    return {};
  const color = (key: string) =>
    said(key)
      ? fromCompatColor(held[key] as { argb?: string })
      : { auto: true };
  const given = (key: string) => (said(key) ? { [key]: held[key] } : {});
  // ExcelJS leaves `true` out of the file, which Excel reads as `false`
  // (16.118, 2027-01-02); it is written here. Saying neither is that
  // `false`, in the color Excel picks.
  return {
    gradient: rule.gradient ?? true,
    ...given('minLength'),
    ...given('maxLength'),
    ...(rule.border === true ? { border: color('borderColor') } : {}),
    negativeColor:
      rule.negativeBarColorSameAsPositive === true
        ? 'same'
        : color('negativeFillColor'),
    ...(rule.negativeBarBorderColorSameAsPositive === false
      ? { negativeBorder: color('negativeBorderColor') }
      : {}),
    axisColor: color('axisColor'),
    // ExcelJS's word for it, and the file's.
    ...(rule.axisPosition === 'auto' ? {} : given('axisPosition')),
    ...given('direction'),
  };
}

/** A text rule: ExcelJS's `operator` is the file's own rule type. */
function textRule(
  rule: CfRuleLike,
  type: string,
  common: object,
): ConditionalFormat {
  const operator = rule['operator'];
  let kind = type;
  if (type === 'containsText' && operator !== undefined && operator !== null) {
    if (!TEXT_OPERATORS.includes(operator as string))
      throw new XcellError(
        `@xcelljs/compat does not support \`${String(operator)}\` as a conditional format operator yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
    kind = operator as string;
  } else if (
    OWN_TYPES.includes(type) &&
    operator !== undefined &&
    operator !== null &&
    operator !== type &&
    // ExcelJS reads `notContainsText` back with the file's own operator.
    !(type === 'notContainsText' && operator === 'notContains')
  )
    throw new XcellError(
      `a \`${type}\` conditional format cannot also be \`${String(operator)}\``,
    );
  if (rule['formulae'] !== undefined && rule['formulae'] !== null)
    throw new XcellError(
      `a \`${kind}\` conditional format is written from its \`text\`, not from a formula: ExcelJS hands the formula back instead of the text, whoever wrote the file, and the text cannot be read back out of it. See https://xcelljs.github.io/xcelljs/migration`,
    );
  if (!NEEDS_TEXT.includes(kind))
    return { ...common, type: kind } as ConditionalFormat;
  const given = rule['text'];
  // Empty is as good as missing: ExcelJS writes neither the `text` nor the
  // `operator` attribute, so a file it wrote says the text only inside the
  // formula, and the core reads it back as nothing.
  //
  // Its reader drops the text even where the file has it, so no text rule
  // read through ExcelJS can be written again (measured 4.4.0,
  // 2026-11-27).
  if (typeof given !== 'string' || given === '')
    throw new XcellError(
      `a \`${kind}\` conditional format needs the \`text\` it looks for; ExcelJS leaves it out of the file and writes only the formula, so one read from a file ExcelJS wrote cannot be copied (see https://xcelljs.github.io/xcelljs/migration)`,
    );
  return { ...common, type: kind, text: given } as ConditionalFormat;
}

function formulae(rule: CfRuleLike, takes: number): unknown[] {
  const given = rule['formulae'];
  if (given === undefined || given === null) return [];
  if (!Array.isArray(given))
    throw new XcellError('a rule’s formulae must be an array');
  if (given.length > takes)
    throw new XcellError(
      `a \`${String(rule.type)}\` conditional format reads ${takes === 1 ? '1 formula' : `${takes} formulas`}, and ${given.length} were given`,
    );
  return given;
}

function text(given: unknown, what: string): string {
  if (typeof given !== 'string')
    throw new XcellError(`a conditional format needs ${what}`);
  return given;
}

function value(given: unknown): string | number {
  if (typeof given === 'number') return given;
  return text(given, 'a formula');
}

function flag(rule: CfRuleLike, name: string): Record<string, boolean> {
  const given = (rule as unknown as Record<string, unknown>)[name];
  return typeof given === 'boolean' ? { [name]: given } : {};
}

function thresholds(
  rule: CfRuleLike,
  limit?: number,
): { thresholds?: ThresholdInput[] } {
  const given = rule['cfvo'];
  if (given === undefined || given === null) return {};
  if (!Array.isArray(given))
    throw new XcellError('a rule’s cfvo must be an array');
  if (limit !== undefined && given.length !== limit)
    throw new XcellError(
      `a data bar takes ${limit} thresholds, not ${given.length}`,
    );
  return {
    thresholds: (given as CfvoLike[]).map((cfvo) => ({
      type: cfvo.type,
      ...(cfvo.value === undefined || cfvo.value === null
        ? {}
        : { value: cfvo.value }),
      ...(cfvo.gte === undefined ? {} : { gte: cfvo.gte }),
      // The core takes the two automatic ends for a data bar, and refuses
      // them by name for anything else.
    })) as ThresholdInput[],
  };
}

function fromCompatColor(color: { argb?: string } | undefined): object {
  if (color === null || typeof color !== 'object')
    throw new XcellError('a conditional format needs a color object');
  const { argb, ...rest } = color;
  return argb === undefined ? rest : { ...rest, rgb: argb };
}

/** The rules that draw themselves and take no format of their own. */
const DRAWS_ITSELF = ['colorScale', 'dataBar', 'iconSet'];

/** The font fields Excel's conditional formatting dialog offers. */
const CF_FONT_KEYS = [
  'bold',
  'italic',
  'underline',
  'strike',
  'color',
  'name',
  'size',
];

function toCoreStyle(
  style: CfStyleLike | null | undefined,
  type: string,
): ConditionalStyle | undefined {
  if (style === null || style === undefined) return undefined;
  if (typeof style !== 'object')
    throw new XcellError('a conditional format’s style must be an object');
  refuse(
    style as unknown as Record<string, unknown>,
    ['font', 'fill', 'border', 'numFmt', 'alignment', 'protection'],
    'a conditional format’s style',
  );
  if (DRAWS_ITSELF.includes(type))
    throw new XcellError(
      `a \`${type}\` conditional format draws itself and takes no style`,
    );
  const { font, fill, border, numFmt, alignment, protection } = style;
  if (font)
    refuse(
      font as Record<string, unknown>,
      CF_FONT_KEYS,
      'a conditional format’s font',
    );
  const out: Record<string, unknown> = {};
  if (font) out['font'] = toCoreFont(font);
  if (fill) out['fill'] = toCoreFill(fill);
  if (border) out['border'] = toCoreBorder(border);
  // Excel's conditional formatting dialog offers neither, but the file
  // takes both and Excel keeps them (16.115.2, 2026-12-03). Only
  // nothing at all is nothing asked for: `false` and `0` are asking
  // for something there is no such thing as.
  if (alignment !== undefined && alignment !== null)
    out['alignment'] = toCoreAlignment(alignment);
  if (protection !== undefined && protection !== null)
    out['protection'] = toCoreProtection(protection);
  if (numFmt !== undefined && numFmt !== null)
    out['numberFormat'] =
      typeof numFmt === 'string'
        ? numFmt
        : // ExcelJS reads a format back as `{id, formatCode}` and writes
          // that object straight into the file as `[object Object]`
          // (measured 4.4.0, 2026-11-27); the code is what it means.
          text(numFmt.formatCode, 'a number format');
  return Object.keys(out).length === 0 ? undefined : (out as ConditionalStyle);
}

/**
 * The groups the sheet holds, as ExcelJS models them. `extended` is the
 * cells of the Excel 2010 formats the core cannot show: a list that left
 * them out would say the sheet has no rule there.
 */
export function fromCoreConditionalFormats(
  entries: readonly ConditionalFormatEntry[],
  extended: readonly ExtendedFormat[] = [],
  twins: ReadonlyMap<string, CfExtensionRule> = new Map(),
): DeepReadonly<ConditionalFormattingModel[]> {
  return groupConditionalFormats(entries, extended, twins).groups;
}

/**
 * The groups, and which of them hold a rule that lives in the sheet's
 * `<extLst>` alone: those are written back as they stand, so a caller
 * taking formatting off has to know which groups it cannot take.
 */
/** Where one rule of an Excel 2010 format of its own sits. */
export interface ExtendedRuleAt {
  /** Its format's place in the sheet's `<extLst>` list. */
  readonly format: number;
  /** Its place among that format's own rules. */
  readonly rule: number;
}

export function groupConditionalFormats(
  entries: readonly ConditionalFormatEntry[],
  extended: readonly ExtendedFormat[] = [],
  twins: ReadonlyMap<string, CfExtensionRule> = new Map(),
): {
  groups: DeepReadonly<ConditionalFormattingModel[]>;
  /**
   * Where each Excel 2010 rule of its own landed: the place in `groups`,
   * and which rules went there — the format's place in `extended` and
   * the rule's place within it. A group is in this map exactly when it
   * holds one. A format's rules can land in **different** groups, so a
   * group may hold only part of one.
   */
  extendedAt: ReadonlyMap<number, readonly ExtendedRuleAt[]>;
} {
  const groups: ConditionalFormattingModel[] = [];
  const byElement = new Map<number, CfRuleModel[]>();
  const byRef = new Map<string, number>();
  for (const entry of entries) {
    let rules = byElement.get(entry.element);
    if (!rules) {
      rules = [];
      byElement.set(entry.element, rules);
      const ref = entry.ranges.join(' ');
      // The **last** group over those cells, where two say the same:
      // ExcelJS builds its map with `cfMap[cf.ref] = cf`, so a later
      // one overwrites an earlier one (`mergeConditionalFormattings`,
      // worksheet-xform.js:44; measured 4.4.0, 2026-12-17).
      byRef.set(ref, groups.length);
      groups.push({ ref, rules });
    }
    const id = entry.x14Id;
    rules.push(
      fromCoreRule(entry, id === undefined ? undefined : twins.get(id)),
    );
  }
  // The rules Excel 2007 cannot spell sit in the sheet's `<extLst>`
  // alone. ExcelJS puts each one where `mergeConditionalFormattings`
  // puts it (4.4.0, measured 2026-12-17):
  //  - with no 2007 element on the sheet at all it returns the Excel
  //    2010 list untouched, so each `<x14:conditionalFormatting>` is a
  //    group of its own and two over the same cells stay apart;
  //  - otherwise a rule joins the **last** 2007 group over its cells;
  //  - and a rule whose cells no 2007 group has gets a group of its
  //    own, **one per rule** — the ref map is not grown, so a second
  //    rule over those same cells does not join the first.
  const extendedAt = new Map<number, ExtendedRuleAt[]>();
  const landed = (at: number, one: ExtendedRuleAt): void => {
    const places = extendedAt.get(at);
    if (places) places.push(one);
    else extendedAt.set(at, [one]);
  };
  if (groups.length === 0) {
    for (const [place, format] of extended.entries()) {
      const at = groups.length;
      groups.push({ ref: format.ranges, rules: [] });
      for (const [rule, said] of format.rules.entries()) {
        landed(at, { format: place, rule });
        (groups[at]!.rules as CfRuleModel[]).push(fromExtendedRule(said));
      }
    }
  } else
    for (const [place, format] of extended.entries())
      for (const [rule, said] of format.rules.entries()) {
        let at = byRef.get(format.ranges);
        if (at === undefined) {
          at = groups.length;
          groups.push({ ref: format.ranges, rules: [] });
        }
        landed(at, { format: place, rule });
        (groups[at]!.rules as CfRuleModel[]).push(fromExtendedRule(said));
      }
  return {
    groups: deepFreeze(groups) as DeepReadonly<ConditionalFormattingModel[]>,
    extendedAt,
  };
}

/** One Excel 2010 format of the sheet: its cells and what its rules say. */
export interface ExtendedFormat {
  readonly ranges: string;
  readonly rules: readonly CfExtensionRule[];
}

/**
 * A rule read from the sheet's `<extLst>` alone, as ExcelJS models one.
 * Its `priority` is the one written there; a rule writing none reads as
 * `0`, which is no priority Excel gives out.
 */
function fromExtendedRule(rule: CfExtensionRule): CfRuleModel {
  const common = {
    type: rule.type ?? 'unknown',
    priority: rule.priority ?? 0,
    ...(rule.id === undefined ? {} : { x14Id: rule.id }),
  };
  const cfvo = extendedCfvo(rule);
  if (rule.iconSet)
    return {
      ...common,
      cfvo,
      ...(rule.iconSet.name === undefined
        ? {}
        : { iconSet: rule.iconSet.name }),
      reverse: rule.iconSet.reverse,
      showValue: rule.iconSet.showValue,
      ...(rule.iconSet.custom ? { custom: true } : {}),
      ...(rule.iconSet.icons.length === 0
        ? {}
        : { icons: rule.iconSet.icons.map((icon) => ({ ...icon })) }),
    };
  if (rule.dataBar) return { ...common, cfvo, ...barOf(rule.dataBar) };
  return { ...common, cfvo };
}

/**
 * The thresholds of an Excel 2010 rule. They are written as formulas
 * (`<xm:f>`), so a `formula` threshold keeps its text and the rest read
 * as the numbers they are — the same way the 2007 thresholds come back.
 */
function extendedCfvo(rule: CfExtensionRule): CfvoLike[] {
  return rule.cfvo.map((one) => ({
    type: (one.type ?? 'num') as CfvoLike['type'],
    ...(one.value === undefined ? {} : { value: thresholdValue(one.value) }),
    ...(one.gte === undefined ? {} : { gte: one.gte }),
  }));
}

/**
 * A data bar's Excel 2010 half as ExcelJS hands it back: its attributes,
 * and its colour children under their own names.
 */
function barOf(
  bar: NonNullable<CfExtensionRule['dataBar']>,
): Record<string, unknown> {
  const { colors, ...rest } = bar;
  const out: Record<string, unknown> = { ...rest };
  for (const [name, color] of Object.entries(colors))
    out[name] = fromExtendedColor(color);
  return out;
}

/** An Excel 2010 colour as ExcelJS gives one: `rgb` reads back as `argb`. */
function fromExtendedColor(color: {
  rgb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
  auto?: boolean;
}): object {
  const { rgb, ...rest } = color;
  return rgb === undefined ? { ...rest } : { ...rest, argb: rgb };
}

/**
 * A rule as ExcelJS gives one, with what its Excel 2010 half says where
 * it has one: ExcelJS hands the two back as the one rule.
 */
function fromCoreRule(
  entry: ConditionalFormatEntry,
  twin: CfExtensionRule | undefined,
): CfRuleModel {
  const model = fromCoreRuleAlone(entry);
  if (entry.x14Id === undefined) return model;
  return {
    ...model,
    x14Id: entry.x14Id,
    ...(twin?.dataBar === undefined ? {} : barOf(twin.dataBar)),
    // Where a rule has a 2010 half, its thresholds are that half's: the
    // 2007 ones are there for a reader that knows no better (MS-XLSX
    // `CT_DataBar`).
    ...(twin === undefined || twin.cfvo.length === 0
      ? {}
      : { cfvo: extendedCfvo(twin) }),
  };
}

function fromCoreRuleAlone(entry: ConditionalFormatEntry): CfRuleModel {
  const { type, priority, stopIfTrue, style } = entry;
  const common = {
    priority,
    ...(stopIfTrue ? { stopIfTrue: true } : {}),
    ...(style === undefined ? {} : { style: fromCoreStyle(style) }),
  };
  const held = entry as unknown as Record<string, unknown>;
  switch (type) {
    case 'expression':
      return { type, ...common, formulae: [held['formula']] };
    case 'timePeriod':
      // As ExcelJS reads one: the formula goes in the list, so a rule
      // read off one sheet can be given to another as it stands
      // (4.4.0 measured, 2026-12-01).
      return {
        type,
        ...common,
        timePeriod: held['timePeriod'],
        formulae: [held['formula']],
      };
    case 'cellIs':
      return {
        type,
        operator: held['operator'],
        ...common,
        formulae: [held['formula1'], held['formula2']].filter(
          (one) => one !== undefined,
        ),
      };
    case 'top10':
      return {
        type,
        ...common,
        rank: held['rank'],
        percent: held['percent'],
        bottom: held['bottom'],
      };
    case 'aboveAverage':
      return {
        type,
        ...common,
        aboveAverage: held['below'] !== true,
        // The core reads these out of the file; ExcelJS drops them.
        ...(held['equal'] === true ? { equal: true } : {}),
        ...(held['stdDev'] === undefined ? {} : { stdDev: held['stdDev'] }),
      };
    case 'colorScale':
      return {
        type,
        ...common,
        cfvo: cfvoOf(held['thresholds']),
        color: (held['colors'] as { rgb?: string }[]).map(toCompatColor),
      };
    case 'dataBar':
      return {
        type,
        ...common,
        cfvo: cfvoOf(held['thresholds']),
        color: toCompatColor(held['color'] as { rgb?: string }),
        showValue: held['showValue'],
      };
    case 'iconSet':
      return {
        type,
        ...common,
        iconSet: held['iconSet'],
        cfvo: cfvoOf(held['thresholds']),
        showValue: held['showValue'],
        reverse: held['reverse'],
      };
    case 'containsBlanks':
    case 'notContainsBlanks':
    case 'containsErrors':
    case 'notContainsErrors':
      // ExcelJS reads these as one type with an operator of its own.
      return { type: 'containsText', operator: type, ...common };
    case 'duplicateValues':
    case 'uniqueValues':
      return { type, ...common };
    case 'notContainsText':
      return { type, operator: 'notContains', ...common, text: held['text'] };
    case 'containsText':
    case 'beginsWith':
    case 'endsWith':
      return { type, operator: type, ...common, text: held['text'] };
  }
}

function cfvoOf(thresholds: unknown): CfvoLike[] {
  return (
    (thresholds ?? []) as {
      type: ThresholdInput['type'];
      value?: string;
      gte?: boolean;
    }[]
  ).map((one) => ({
    type: one.type,
    ...(one.value === undefined ? {} : { value: thresholdValue(one.value) }),
    // The file says which way a value equal to the threshold goes, and
    // ExcelJS neither reads nor writes it — a rule read through it comes
    // back with the other icon on that value (measured 4.4.0,
    // 2026-11-27). compat carries it, as it carries `stopIfTrue`.
    ...(one.gte === undefined ? {} : { gte: one.gte }),
  }));
}

/**
 * A threshold as ExcelJS reads one: a number. The file holds text, and a
 * `formula` threshold holds a formula (`$Z$1`), which is no number —
 * ExcelJS hands that back as `NaN` and writes `val="NaN"` into the file
 * from it (measured 4.4.0, 2026-11-27), so compat gives the formula.
 */
function thresholdValue(value: string): number | string {
  const asNumber = Number(value);
  return value.trim() !== '' && Number.isFinite(asNumber) ? asNumber : value;
}

function toCompatColor(color: { rgb?: string } | undefined): object {
  if (color === undefined) return {};
  const { rgb, ...keep } = color;
  return rgb === undefined ? keep : { ...keep, argb: rgb };
}

function fromCoreStyle(style: DifferentialStyle): CfStyleLike {
  const out: CfStyleLike = {};
  // The same shape as a cell's font, which is what ExcelJS gives here too.
  if (style.font) out.font = fromCoreFont(style.font);
  if (style.fill) out.fill = fromCfFill(style.fill);
  const border = style.border && fromCoreBorder(style.border);
  if (border) out.border = border;
  if (style.numberFormat !== undefined) out.numFmt = style.numberFormat;
  if (style.alignment) out.alignment = fromCoreAlignment(style.alignment);
  if (style.protection) out.protection = { ...style.protection };
  return out;
}

/**
 * A conditional format's fill as ExcelJS gives one. Excel writes a solid
 * one into the dxf as `<patternFill><bgColor/></patternFill>` — the
 * opposite slot from a cell's — and the core reads that colour as the
 * pattern's foreground, which is what it paints. ExcelJS says `bgColor`
 * there, so that is what compat says (measured 4.4.0, 2026-11-27).
 */
function fromCfFill(
  fill: NonNullable<DifferentialStyle['fill']>,
): CompatFillLike {
  const out = fromCoreFill(fill);
  if (
    out.type !== 'pattern' ||
    out.pattern !== 'solid' ||
    out.fgColor === undefined ||
    out.bgColor !== undefined
  )
    return out;
  const { fgColor, ...rest } = out;
  return { ...rest, bgColor: fgColor };
}

function refuse(
  given: Record<string, unknown>,
  carried: readonly string[],
  what: string,
): void {
  for (const [key, value] of Object.entries(given)) {
    if (value === undefined || value === null) continue;
    if (carried.includes(key)) continue;
    throw new XcellError(
      `@xcelljs/compat does not support \`${key}\` in ${what} yet; see https://xcelljs.github.io/xcelljs/migration`,
    );
  }
}

/**
 * Which place a number names in an array of that length, as
 * `Array.prototype.splice` reads it — a negative number counts from the
 * end (no further than the start), a fraction is cut toward zero, `NaN`
 * is the start, and anything from the length on names no place.
 */
export function spliceAt(given: number, length: number): number | undefined {
  const whole = Number.isNaN(given) ? 0 : Math.trunc(given);
  const at = whole < 0 ? Math.max(length + whole, 0) : whole;
  return at >= length ? undefined : at;
}

/**
 * Which element of the file each formatting of
 * {@link fromCoreConditionalFormats} is, in the same order: an element
 * whose rules are all written under markup compat does not read holds
 * no rule here, so the places in that list are not the file's own.
 */
export function coreElementsOf(
  entries: readonly ConditionalFormatEntry[],
): number[] {
  return [...new Set(entries.map((entry) => entry.element))];
}
