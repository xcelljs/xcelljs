import type { NewCfExtension } from '../codec/cf-extensions';
import type {
  CfRule,
  ConditionalFormats,
  ExtendedBar,
  Threshold,
} from '../codec/conditional-formats';
import type { StylesPart } from '../codec/styles';
import type { CellRange } from '../model/address';
import type {
  Alignment,
  Border,
  Color,
  DifferentialStyle,
  Fill,
  Protection,
} from '../model/style';

import { MAX_PRIORITY } from '../codec/cf-extensions';
import { CFVO_TYPES, CF_TYPES } from '../codec/conditional-formats';
import { cornerOf } from '../codec/ranges';
import { serializeColor } from '../codec/style-xml';
import { formatAddress } from '../model/address';
import { toDisplayFormula, toStoredFormula } from '../model/formula';
import { hasRelativeReference } from '../model/shift';
import { BORDER_EDGES } from '../model/style';
import { XcellError } from '../util/errors';
import { assertXmlText, escapeText } from '../xml';
import {
  checkColor,
  normalizeColor,
  normalizeFill,
  validateStyleInput,
} from './input';
import { readableRanges } from './validation';

/** What a conditional format changes. Fonts take only what Excel's dialog offers. */
export interface ConditionalStyle {
  readonly font?: {
    readonly bold?: boolean;
    readonly italic?: boolean;
    readonly underline?: 'single' | 'double';
    readonly strike?: boolean;
    readonly color?: Color;
    /**
     * Excel's conditional formatting dialog offers neither a typeface
     * nor a size, but the file takes both and Excel keeps them: a rule
     * written with `Comic Sans MS` at 20 read back as that through
     * Excel's own object model (16.115.2, 2026-12-03).
     */
    readonly name?: string;
    readonly size?: number;
  };
  readonly fill?: Fill;
  readonly border?: Border;
  readonly numberFormat?: string;
  /** As `name` and `size`: not in the dialog, but the file takes it. */
  readonly alignment?: Alignment;
  readonly protection?: Protection;
}

/** A threshold of a color scale, data bar or icon set. `min`/`max` take no value. */
export interface ThresholdInput {
  readonly type: Threshold['type'];
  readonly value?: number | string;
  /** Icon sets: a value equal to the threshold gets the higher icon (default `true`). */
  readonly gte?: boolean;
}

/**
 * An end of a data bar. `autoMin` and `autoMax`, which Excel's dialog
 * calls automatic, take in zero where the values do not reach it.
 */
export type BarThresholdInput =
  ThresholdInput | { readonly type: 'autoMin' | 'autoMax' };

/** How a `cellIs` rule can compare a cell with its formulas. */
export const CELL_OPERATORS = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
] as const;

/**
 * The stretches of time a `timePeriod` rule can look for, as Excel's
 * dialog offers them (MS-XLSX `ST_TimePeriod`).
 */
export const TIME_PERIODS = [
  'yesterday',
  'today',
  'tomorrow',
  'last7Days',
  'lastWeek',
  'thisWeek',
  'nextWeek',
  'lastMonth',
  'thisMonth',
  'nextMonth',
] as const;

/** The icon sets Excel 2007 has. */
export const ICON_SETS = [
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5ArrowsGray',
  '5Rating',
  '5Quarters',
] as const;

/**
 * The icon sets only Excel 2010 can spell. A rule using one — or picking
 * its own icons — is written in the sheet's `<extLst>` alone, with no
 * 2007 rule beside it, as Excel and ExcelJS write one (4.4.0 measured,
 * 2026-12-03).
 */
export const ICON_SETS_2010 = ['3Stars', '3Triangles', '5Boxes'] as const;

/** The icon a set draws where it is to draw none (MS-XLSX `CT_CfIcon`). */
export const NO_ICON = 'NoIcons';

/** Every icon set a rule may name, 2007's and 2010's together. */
export type IconSetName =
  (typeof ICON_SETS)[number] | (typeof ICON_SETS_2010)[number];

/** One icon of a set that picks its own: which set it comes from, and which. */
export interface CustomIcon {
  /** `'NoIcons'` draws none at all, with `iconId` 0. */
  readonly iconSet: IconSetName | typeof NO_ICON;
  /** Its place in that set, counting from 0. */
  readonly iconId: number;
}

/** The rules that look for `text` in a cell. */
export type ConditionalFormatTextType =
  'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith';

/** The rules that need no more than their name. */
export type ConditionalFormatCellType =
  | 'containsBlanks'
  | 'notContainsBlanks'
  | 'containsErrors'
  | 'notContainsErrors'
  | 'duplicateValues'
  | 'uniqueValues';

/** What every rule but a color scale, data bar and icon set takes. */
export interface ConditionalFormatOptions {
  /**
   * What the rule paints. Leaving it out writes a rule that paints
   * nothing, as Excel's own `<cfRule>` without a `dxfId` does: the
   * condition is still counted, and `stopIfTrue` on it still stops the
   * rules below.
   */
  readonly style?: ConditionalStyle;
  /** Rules of lower priority do not apply where this one does. */
  readonly stopIfTrue?: boolean;
}

/**
 * A conditional formatting rule. Formulas are written without `=`, and
 * relative references in them count from the top-left corner of all the
 * ranges together, as Excel reads them: the smallest row and column among
 * the ranges, even when no range holds that cell (`'A1>10'` over `A1:A9`
 * tests each cell of the range; over `['C3:C9', 'A1:A2']` it is `A1` too).
 */
export type ConditionalFormat =
  | (ConditionalFormatOptions & {
      readonly type: 'cellIs';
      readonly operator: (typeof CELL_OPERATORS)[number];
      readonly formula1: string | number;
      /** For `between` and `notBetween`. */
      readonly formula2?: string | number;
    })
  | (ConditionalFormatOptions & {
      readonly type: 'expression';
      readonly formula: string;
    })
  | (ConditionalFormatOptions & {
      readonly type: ConditionalFormatTextType;
      readonly text: string;
    })
  | (ConditionalFormatOptions & { readonly type: ConditionalFormatCellType })
  | (ConditionalFormatOptions & {
      readonly type: 'timePeriod';
      readonly timePeriod: (typeof TIME_PERIODS)[number];
      /**
       * The formula written beside the name, where the default is not
       * wanted. The default is Excel's own formula for that stretch of
       * time, reading the cell xcelljs anchors generated formulas at:
       * the corner of all the ranges, which for a range in one piece
       * is its top-left cell. **Excel paints by the name, not by
       * this**: a `today` rule saying `FALSE()` still paints today's
       * cells (16.115.2 measured, 2026-12-01). Other readers work the
       * rule out from the formula.
       */
      readonly formula?: string;
    })
  | (ConditionalFormatOptions & {
      readonly type: 'top10';
      /** How many (or, with `percent`, what percent of) cells. */
      readonly rank: number;
      readonly percent?: boolean;
      readonly bottom?: boolean;
    })
  | (ConditionalFormatOptions & {
      readonly type: 'aboveAverage';
      readonly below?: boolean;
      /** Include values equal to the average. */
      readonly equal?: boolean;
      /** Standard deviations away from the average (1–3). */
      readonly stdDev?: number;
    })
  | {
      readonly type: 'colorScale';
      /** Two or three colors, low to high. */
      readonly colors: readonly Color[];
      /** One per color (default: min, [50th percentile,] max). */
      readonly thresholds?: readonly ThresholdInput[];
    }
  | {
      readonly type: 'dataBar';
      readonly color: Color;
      /** Low and high ends (default: min and max). */
      readonly thresholds?: readonly [BarThresholdInput, BarThresholdInput];
      readonly showValue?: boolean;
      /**
       * What Excel has drawn since 2010. Saying any of it (or a threshold
       * of `autoMin` or `autoMax`) writes the rule's 2010 half beside it;
       * a bar saying none is drawn as Excel 2007 drew it, from a tenth of
       * the cell to nine tenths and with no axis.
       *
       * Whether the color fades along the bar (default `true`).
       */
      readonly gradient?: boolean;
      /** The shortest bar, as a percentage of the cell (default 0). */
      readonly minLength?: number;
      /** The longest (default 100). Excel draws 0–100 or 10–90 alone. */
      readonly maxLength?: number;
      /** The color of a line around the bar (default: no line). */
      readonly border?: Color;
      /**
       * The color of a bar below zero, or `'same'` for the one the others
       * have (default red, as Excel's dialog has it).
       */
      readonly negativeColor?: Color | 'same';
      /** The line around a bar below zero (default `'same'`). */
      readonly negativeBorder?: Color | 'same';
      /** The color of the line at zero (default: Excel's own). */
      readonly axisColor?: Color;
      /** Where zero stands: by the values, in the middle, or nowhere. */
      readonly axisPosition?: 'automatic' | 'middle' | 'none';
      /** Which way the bars run (default: as the sheet reads). */
      readonly direction?: 'context' | 'leftToRight' | 'rightToLeft';
    }
  | {
      readonly type: 'iconSet';
      readonly iconSet: IconSetName;
      /** One per icon, low to high (default: equal percent steps). */
      readonly thresholds?: readonly ThresholdInput[];
      readonly showValue?: boolean;
      readonly reverse?: boolean;
      /**
       * The icons to draw, low to high, where the set is not to be drawn
       * as it stands: one per threshold, each from any set. Excel 2007
       * cannot spell this, so the rule goes in the sheet's `<extLst>`.
       */
      readonly icons?: readonly CustomIcon[];
    };

/** A rule as read from a sheet: the input shape plus what the file adds. */
export type ConditionalFormatEntry = {
  readonly ranges: readonly string[];
  /**
   * Which `<conditionalFormatting>` of the sheet the rule sits in, counting
   * from 0 in file order. Rules added together share one, and the ranges of
   * a rule are that element's.
   */
  readonly element: number;
  readonly priority: number;
  readonly stopIfTrue: boolean;
  readonly type: CfRule['type'];
  /** The `<x14:id>` of the Excel 2010 half of the rule, where it has one. */
  readonly x14Id?: string;
  /** The differential format the rule applies, if any. */
  readonly style?: DifferentialStyle;
} & Readonly<Record<string, unknown>>;

/**
 * Adds rules over ranges, each taking the next priority. The ones Excel
 * 2007 cannot spell come back as markup for the sheet's `<extLst>`
 * instead of going into the table: the caller writes them there.
 */
export function addConditionalFormats(
  table: ConditionalFormats,
  styles: StylesPart,
  ranges: readonly CellRange[],
  input: ConditionalFormat | readonly ConditionalFormat[],
): NewCfExtension[] {
  const rules = (Array.isArray(input) ? input : [input]) as ConditionalFormat[];
  if (rules.length === 0) throw new XcellError('no conditional format given');
  // Validate every rule before taking priorities or interning formats.
  // A copy: later changes to the caller's objects must not reach the sheet.
  const checked = structuredClone(rules.map((rule) => checkRule(rule, ranges)));
  // Each takes a number of its own, and a rule's `priority` is written
  // as an `xsd:int` (MS-XLSX `CT_CfRule`): a sheet that has given out
  // every number up to that has none left, and the styles are not
  // interned for rules that cannot be added.
  if (table.priorityAhead + checked.length - 1 > MAX_PRIORITY)
    throw new XcellError(
      `the sheet has no rule numbers left for ${checked.length === 1 ? 'a conditional format' : `${checked.length} conditional formats`}: a rule is numbered up to ${MAX_PRIORITY}`,
    );
  // A rule Excel 2007 cannot spell goes to the `<extLst>` alone, as
  // Excel and ExcelJS write one (4.4.0 measured, 2026-12-03).
  const extended: NewCfExtension[] = [];
  const plain: Unprioritized[] = [];
  const twins: (string | undefined)[] = [];
  for (const { rule, style } of checked) {
    const priority = table.takePriority();
    if (needsExtension(rule)) {
      extended.push({
        rule: extendedIconSet(rule.iconSet!, priority, table.takeExtensionId()),
        ranges,
      });
      continue;
    }
    // A bar is written in both: what Excel 2007 reads of it, and the rest
    // in an Excel 2010 rule the first one names.
    const bar = rule.dataBar?.extended;
    const twin = bar && table.takeExtensionId();
    if (bar)
      extended.push({
        rule: extendedBar(bar, rule.dataBar!.showValue, twin!),
        ranges,
      });
    twins.push(twin);
    plain.push({
      ...rule,
      priority,
      ...(style ? { dxfId: styles.internDifferentialStyle(style) } : {}),
    } as Unprioritized);
  }
  if (plain.length > 0) table.add(ranges, plain as CfRule[], twins);
  return extended;
}

/** The `<x14:cfRule>` a data bar names as its Excel 2010 half. */
function extendedBar(
  bar: ExtendedBar,
  showValue: boolean | undefined,
  id: string,
): string {
  const { border, negativeColor, negativeBorder, axisPosition } = bar;
  const color = (name: string, value: Color) =>
    serializeColor(`x14:${name}`, value);
  const given: [string, string | false | undefined][] = [
    ['minLength', String(bar.minLength)],
    ['maxLength', String(bar.maxLength)],
    ['showValue', showValue === false && '0'],
    ['border', border !== undefined && '1'],
    ['gradient', !bar.gradient && '0'],
    ['direction', bar.direction !== 'context' && bar.direction],
    ['negativeBarColorSameAsPositive', negativeColor === 'same' && '1'],
    [
      'negativeBarBorderColorSameAsPositive',
      border !== undefined && negativeBorder !== 'same' && '0',
    ],
    ['axisPosition', axisPosition !== 'automatic' && axisPosition],
  ];
  // Every color is said, automatic or not: Excel reads the one it finds
  // where the color below zero stands as that color, whatever its name
  // (16.118, 2027-01-02: an axis color alone painted the bars).
  return (
    `<x14:cfRule type="dataBar" id="${id}"><x14:dataBar` +
    given
      .map(([name, value]) => (value ? ` ${name}="${value}"` : ''))
      .join('') +
    `>${bar.thresholds.map(extendedThreshold).join('')}` +
    (border === undefined ? '' : color('borderColor', border)) +
    (negativeColor === 'same'
      ? ''
      : color('negativeFillColor', negativeColor)) +
    (border === undefined || negativeBorder === 'same'
      ? ''
      : color('negativeBorderColor', negativeBorder)) +
    (axisPosition === 'none' ? '' : color('axisColor', bar.axisColor)) +
    '</x14:dataBar></x14:cfRule>'
  );
}

/** A threshold as Excel 2010 writes one: its value is an element. */
function extendedThreshold(
  threshold: ExtendedBar['thresholds'][number] & { readonly gte?: boolean },
): string {
  const tag = `<x14:cfvo type="${threshold.type}"${threshold.gte === false ? ' gte="0"' : ''}`;
  return threshold.value === undefined
    ? `${tag}/>`
    : `${tag}><xm:f>${escapeText(threshold.value)}</xm:f></x14:cfvo>`;
}

/** Whether only Excel 2010's markup can say what this rule says. */
function needsExtension(rule: Unprioritized): boolean {
  const icons = rule.iconSet;
  if (!icons) return false;
  const names: readonly string[] = ICON_SETS_2010;
  return icons.icons !== undefined || names.includes(String(icons.iconSet));
}

/** An `<x14:cfRule>` for an icon set Excel 2007 cannot spell. */
function extendedIconSet(
  set: NonNullable<CfRule['iconSet']>,
  priority: number,
  id: string,
): string {
  const flag = (name: string, value: boolean | undefined, dflt: boolean) =>
    value === undefined || value === dflt ? '' : ` ${name}="${value ? 1 : 0}"`;
  const body =
    set.thresholds.map(extendedThreshold).join('') +
    (set.icons ?? [])
      .map(
        (icon) =>
          `<x14:cfIcon iconSet="${icon.iconSet}" iconId="${icon.iconId}"/>`,
      )
      .join('');
  return (
    `<x14:cfRule type="iconSet" priority="${priority}" id="${id}">` +
    `<x14:iconSet iconSet="${set.iconSet}"` +
    flag('reverse', set.reverse, false) +
    flag('showValue', set.showValue, true) +
    (set.icons ? ' custom="1"' : '') +
    `>${body}</x14:iconSet></x14:cfRule>`
  );
}

/** The API form of the stored rules of one element. */
export function readConditionalFormats(
  table: ConditionalFormats,
  styles: StylesPart,
): ConditionalFormatEntry[] {
  return table.list().flatMap(({ ranges, rules, twins }, element) =>
    rules.map((rule, at) => {
      const style =
        rule.dxfId === undefined
          ? undefined
          : styles.differentialStyle(rule.dxfId);
      // A copy, so that changing it does not change the sheet.
      return structuredClone({
        ranges: readableRanges(ranges),
        element,
        priority: rule.priority,
        stopIfTrue: rule.stopIfTrue ?? false,
        ...details(rule),
        ...(twins[at] === undefined ? {} : { x14Id: twins[at] }),
        ...(style ? { style } : {}),
      }) as ConditionalFormatEntry;
    }),
  );
}

function details(
  rule: CfRule,
): { type: CfRule['type'] } & Record<string, unknown> {
  const { type } = rule;
  switch (type) {
    case 'cellIs':
      return {
        type,
        operator: rule.operator ?? 'between',
        ...(rule.formulas[0] === undefined
          ? {}
          : { formula1: toDisplayFormula(rule.formulas[0]) }),
        ...(rule.formulas[1] === undefined
          ? {}
          : { formula2: toDisplayFormula(rule.formulas[1]) }),
      };
    case 'expression':
      return { type, formula: toDisplayFormula(rule.formulas[0] ?? '') };
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
      return { type, text: rule.text ?? '' };
    case 'top10':
      return {
        type,
        rank: rule.rank ?? 10,
        percent: rule.percent ?? false,
        bottom: rule.bottom ?? false,
      };
    case 'aboveAverage':
      return {
        type,
        below: rule.aboveAverage === false,
        equal: rule.equalAverage ?? false,
        ...(rule.stdDev === undefined ? {} : { stdDev: rule.stdDev }),
      };
    case 'colorScale':
      return {
        type,
        colors: rule.colorScale?.colors ?? [],
        thresholds: rule.colorScale?.thresholds ?? [],
      };
    case 'dataBar':
      return {
        type,
        ...(rule.dataBar?.color ? { color: rule.dataBar.color } : {}),
        thresholds: rule.dataBar?.thresholds ?? [],
        showValue: rule.dataBar?.showValue ?? true,
      };
    case 'iconSet':
      return {
        type,
        iconSet: rule.iconSet?.iconSet,
        thresholds: rule.iconSet?.thresholds ?? [],
        showValue: rule.iconSet?.showValue ?? true,
        reverse: rule.iconSet?.reverse ?? false,
      };
    case 'timePeriod':
      return {
        type,
        timePeriod: rule.timePeriod,
        formula: toDisplayFormula(rule.formulas[0] ?? ''),
      };
    default:
      return { type };
  }
}

type Unprioritized = Omit<CfRule, 'priority'>;

function checkRule(
  input: ConditionalFormat,
  ranges: readonly CellRange[],
): { rule: Unprioritized; style?: DifferentialStyle | undefined } {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('a conditional format must be an object');
  const { type } = input;
  if (!INPUT_TYPES.has(type))
    throw new XcellError(`unknown conditional format type: ${String(type)}`);
  switch (type) {
    case 'colorScale': {
      const colors = input.colors;
      if (!Array.isArray(colors) || colors.length < 2 || colors.length > 3)
        throw new XcellError('a color scale takes two or three colors');
      const thresholds = checkThresholds(
        input.thresholds ??
          (colors.length === 2
            ? [{ type: 'min' }, { type: 'max' }]
            : [
                { type: 'min' },
                { type: 'percentile', value: 50 },
                { type: 'max' },
              ]),
        colors.length,
        'a color scale',
      );
      return {
        rule: {
          type,
          formulas: [],
          colorScale: {
            thresholds,
            colors: colors.map((c, i) => colorOf(`colors[${i}]`, c)),
          },
        },
      };
    }
    case 'dataBar': {
      if (typeof input.color !== 'object' || input.color === null)
        throw new TypeError('a data bar needs a color');
      checkFlag('showValue', input.showValue);
      const extended = checkExtendedBar(input);
      return {
        rule: {
          type,
          formulas: [],
          dataBar: {
            thresholds: checkThresholds(
              (input.thresholds ?? DEFAULT_ENDS).map(plainEnd),
              2,
              'a data bar',
            ),
            color: colorOf('color', input.color),
            ...(input.showValue === undefined
              ? {}
              : { showValue: input.showValue }),
            ...(extended === undefined ? {} : { extended }),
          },
        },
      };
    }
    case 'iconSet': {
      const names: readonly string[] = [...ICON_SETS, ...ICON_SETS_2010];
      if (!names.includes(input.iconSet))
        throw new XcellError(`iconSet must be one of ${names.join(', ')}`);
      const size = Number(input.iconSet[0]);
      checkFlag('showValue', input.showValue);
      checkFlag('reverse', input.reverse);
      const icons = checkIcons(input.icons, size, names);
      const steps = Array.from({ length: size }, (_, i) => ({
        type: 'percent' as const,
        value: Math.round((100 * i) / size),
      }));
      return {
        rule: {
          type,
          formulas: [],
          iconSet: {
            iconSet: input.iconSet,
            thresholds: checkThresholds(
              input.thresholds ?? steps,
              size,
              `a ${input.iconSet} icon set`,
              true,
            ),
            ...(input.showValue === undefined
              ? {}
              : { showValue: input.showValue }),
            ...(input.reverse ? { reverse: true } : {}),
            ...(icons === undefined ? {} : { icons }),
          },
        },
      };
    }
    default:
      break;
  }
  checkFlag('stopIfTrue', input.stopIfTrue);
  const style = checkStyle(input.style);
  const base = {
    ...(input.stopIfTrue ? { stopIfTrue: true } : {}),
  };
  switch (type) {
    case 'cellIs': {
      if (!CELL_OPERATORS.includes(input.operator))
        throw new XcellError(
          `operator must be one of ${CELL_OPERATORS.join(', ')}`,
        );
      const two =
        input.operator === 'between' || input.operator === 'notBetween';
      if (two !== (input.formula2 !== undefined))
        throw new XcellError(
          two
            ? `a ${input.operator} rule needs formula2`
            : 'formula2 is only for between and notBetween',
        );
      const formulas = [formulaOf(input.formula1, 'formula1')];
      if (two) formulas.push(formulaOf(input.formula2!, 'formula2'));
      return {
        rule: { ...base, type, operator: input.operator, formulas },
        style,
      };
    }
    case 'expression':
      return {
        rule: {
          ...base,
          type,
          formulas: [formulaOf(input.formula, 'formula')],
        },
        style,
      };
    case 'timePeriod': {
      if (!TIME_PERIODS.includes(input.timePeriod))
        throw new XcellError(
          `timePeriod must be one of ${TIME_PERIODS.join(', ')}`,
        );
      // A rule carries a formula beside the name of the stretch of
      // time. Ours reads the corner of the ranges, as every other
      // generated formula does — what Excel itself writes for ranges
      // far apart was not measured. Excel paints by the **name**
      // (16.115.2 measured: a `today` rule saying `FALSE()` painted
      // today's cells all the same), so the formula is written for
      // the file and for other readers.
      const formula =
        input.formula === undefined
          ? timePeriodFormula(input.timePeriod, anchorOf(ranges))
          : formulaOf(input.formula, 'formula');
      return {
        rule: {
          ...base,
          type,
          timePeriod: input.timePeriod,
          formulas: [formula],
        },
        style,
      };
    }
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith': {
      const { text } = input;
      if (typeof text !== 'string' || text === '')
        throw new TypeError('text must be a non-empty string');
      assertXmlText(text);
      const cell = anchorOf(ranges);
      const literal = `"${text.replace(/"/g, '""')}"`;
      const formula = {
        containsText: `NOT(ISERROR(SEARCH(${literal},${cell})))`,
        notContainsText: `ISERROR(SEARCH(${literal},${cell}))`,
        beginsWith: `LEFT(${cell},${text.length})=${literal}`,
        endsWith: `RIGHT(${cell},${text.length})=${literal}`,
      }[type];
      const operator = type === 'notContainsText' ? 'notContains' : type;
      return {
        rule: { ...base, type, operator, text, formulas: [formula] },
        style,
      };
    }
    case 'containsBlanks':
    case 'notContainsBlanks':
    case 'containsErrors':
    case 'notContainsErrors': {
      const cell = anchorOf(ranges);
      const formula = {
        containsBlanks: `LEN(TRIM(${cell}))=0`,
        notContainsBlanks: `LEN(TRIM(${cell}))>0`,
        containsErrors: `ISERROR(${cell})`,
        notContainsErrors: `NOT(ISERROR(${cell}))`,
      }[type];
      return { rule: { ...base, type, formulas: [formula] }, style };
    }
    case 'duplicateValues':
    case 'uniqueValues':
      return { rule: { ...base, type, formulas: [] }, style };
    case 'top10': {
      checkFlag('percent', input.percent);
      checkFlag('bottom', input.bottom);
      const max = input.percent ? 100 : 1000;
      if (!Number.isInteger(input.rank) || input.rank < 1 || input.rank > max)
        throw new XcellError(`rank must be an integer from 1 to ${max}`);
      return {
        rule: {
          ...base,
          type,
          rank: input.rank,
          ...(input.percent ? { percent: true } : {}),
          ...(input.bottom ? { bottom: true } : {}),
          formulas: [],
        },
        style,
      };
    }
    default: {
      // aboveAverage, the one type left
      checkFlag('below', input.below);
      checkFlag('equal', input.equal);
      if (
        input.stdDev !== undefined &&
        (!Number.isInteger(input.stdDev) ||
          input.stdDev < 1 ||
          input.stdDev > 3)
      )
        throw new XcellError('stdDev must be 1, 2 or 3');
      return {
        rule: {
          ...base,
          type,
          ...(input.below ? { aboveAverage: false } : {}),
          ...(input.equal ? { equalAverage: true } : {}),
          ...(input.stdDev === undefined ? {} : { stdDev: input.stdDev }),
          formulas: [],
        },
        style,
      };
    }
  }
}

/** Rule types that can be added. */
const INPUT_TYPES = new Set<string>(CF_TYPES);

/**
 * The formula written beside each `timePeriod`, reading the cell at
 * `tl`. These are the strings Excel shows for a rule over one range
 * in a piece (16.115.2 read `=FLOOR(A1,1)=TODAY()-1` back), and
 * ExcelJS 4.4.0 writes the same ones (measured, 2026-12-01).
 *
 * `tl` is the corner of all the ranges here, as it is for every other
 * generated formula; ExcelJS reads the first range's top-left. What
 * Excel writes for ranges far apart was not measured — only that it
 * paints the same cells either way, since it goes by the name.
 */
function timePeriodFormula(
  period: (typeof TIME_PERIODS)[number],
  tl: string,
): string {
  switch (period) {
    case 'yesterday':
      return `FLOOR(${tl},1)=TODAY()-1`;
    case 'today':
      return `FLOOR(${tl},1)=TODAY()`;
    case 'tomorrow':
      return `FLOOR(${tl},1)=TODAY()+1`;
    case 'last7Days':
      return `AND(TODAY()-FLOOR(${tl},1)<=6,FLOOR(${tl},1)<=TODAY())`;
    case 'lastWeek':
      return `AND(TODAY()-ROUNDDOWN(${tl},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${tl},0)<(WEEKDAY(TODAY())+7))`;
    case 'thisWeek':
      return `AND(TODAY()-ROUNDDOWN(${tl},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${tl},0)-TODAY()<=7-WEEKDAY(TODAY()))`;
    case 'nextWeek':
      return `AND(ROUNDDOWN(${tl},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${tl},0)-TODAY()<(15-WEEKDAY(TODAY())))`;
    case 'lastMonth':
      return `AND(MONTH(${tl})=MONTH(EDATE(TODAY(),0-1)),YEAR(${tl})=YEAR(EDATE(TODAY(),0-1)))`;
    case 'thisMonth':
      return `AND(MONTH(${tl})=MONTH(TODAY()),YEAR(${tl})=YEAR(TODAY()))`;
    case 'nextMonth':
      return `AND(MONTH(${tl})=MONTH(EDATE(TODAY(),0+1)),YEAR(${tl})=YEAR(EDATE(TODAY(),0+1)))`;
  }
}

/**
 * The cell generated formulas refer to: the corner they count their
 * relative references from (the smallest row and column among the
 * ranges).
 */
function anchorOf(ranges: readonly CellRange[]): string {
  return formatAddress(cornerOf(ranges));
}

/** A validated, normalized color. */
function colorOf(field: string, color: Color): Color {
  checkColor(field, color);
  return normalizeColor(color);
}

function formulaOf(value: string | number, name: string): string {
  if (typeof value === 'number') {
    if (!Number.isFinite(value))
      throw new XcellError(`${name} must be a finite number`);
    return String(value);
  }
  if (typeof value !== 'string')
    throw new TypeError(`${name} must be a formula or a number`);
  const formula = value.startsWith('=') ? value.slice(1) : value;
  if (formula === '') throw new XcellError(`${name} is empty`);
  assertXmlText(formula);
  // As Excel stores it, like a cell's formula.
  return toStoredFormula(formula).formula;
}

function checkFlag(name: string, value: unknown): void {
  if (value !== undefined && typeof value !== 'boolean')
    throw new TypeError(`${name} must be true or false`);
}

function checkThresholds(
  input: readonly ThresholdInput[],
  count: number,
  what: string,
  /** An icon set's thresholds, which the file holds to more than the rest. */
  iconSet = false,
): Threshold[] {
  if (!Array.isArray(input) || input.length !== count)
    throw new XcellError(`${what} takes ${count} thresholds`);
  const out: Threshold[] = [];
  // Counted, not mapped: `map` steps over the holes of `[a, , c]` and
  // would leave the rule a threshold short of what it was given.
  for (let at = 0; at < input.length; at++) {
    const t = input[at];
    if (typeof t !== 'object' || t === null || !CFVO_TYPES.includes(t.type))
      throw new XcellError(
        `a threshold's type must be one of ${CFVO_TYPES.join(', ')}`,
      );
    checkFlag('gte', t.gte);
    const bound = t.type === 'min' || t.type === 'max';
    // "If this CT_Cfvo element is a child of a CT_IconSet record, this
    // value MUST NOT be max or min" (MS-XLSX, CT_Cfvo). Excel opens
    // such a file all the same (16.115.2 measured, 2026-12-03), but
    // the file would not be the file it says it is.
    if (bound && iconSet)
      throw new XcellError(
        `${what} takes no ${t.type} threshold: an icon set says where each icon starts`,
      );
    if (bound !== (t.value === undefined))
      throw new XcellError(
        bound
          ? `a ${t.type} threshold takes no value`
          : `a ${t.type} threshold needs a value`,
      );
    const value =
      t.value === undefined ? undefined : formulaOf(t.value, 'threshold');
    // The same record holds its formula to the absolute production
    // rules: a reference that would move says something else wherever
    // the rule is read from.
    if (iconSet && value !== undefined && hasRelativeReference(value))
      throw new XcellError(
        `${what} takes no threshold reading a cell by a reference that moves (${value}): write it as $B$1`,
      );
    out.push({
      type: t.type,
      ...(value === undefined ? {} : { value }),
      ...(t.gte === false ? { gte: false } : {}),
    });
  }
  return out;
}

const DEFAULT_ENDS = [{ type: 'min' }, { type: 'max' }] as const;

/** An end of a bar in the words Excel 2007 has. */
function plainEnd(end: BarThresholdInput): ThresholdInput {
  return end?.type === 'autoMin'
    ? { type: 'min' }
    : end?.type === 'autoMax'
      ? { type: 'max' }
      : (end as ThresholdInput);
}

/** What only Excel 2010 can say of a data bar, checked, if it says any. */
function checkExtendedBar(
  input: Extract<ConditionalFormat, { type: 'dataBar' }>,
): ExtendedBar | undefined {
  const ends = input.thresholds ?? DEFAULT_ENDS;
  const automatic = (end: BarThresholdInput) =>
    end?.type === 'autoMin' || end?.type === 'autoMax';
  const said = [
    input.gradient,
    input.minLength,
    input.maxLength,
    input.border,
    input.negativeColor,
    input.negativeBorder,
    input.axisColor,
    input.axisPosition,
    input.direction,
  ].some((value) => value !== undefined);
  if (!said && !ends.some(automatic)) return undefined;
  checkFlag('gradient', input.gradient);
  const { minLength = 0, maxLength = 100 } = input;
  for (const [name, length] of Object.entries({ minLength, maxLength }))
    if (!Number.isInteger(length) || length < 0 || length > 100)
      throw new XcellError(
        `a data bar's ${name} must be a whole number from 0 to 100, not ${length}`,
      );
  if (minLength > maxLength)
    throw new XcellError(
      `a data bar's minLength (${minLength}) is over its maxLength (${maxLength})`,
    );
  const oneOf = <T extends string>(
    name: string,
    value: T | undefined,
    names: readonly T[],
  ): T => {
    if (value === undefined) return names[0]!;
    if (!names.includes(value))
      throw new XcellError(
        `a data bar's ${name} must be one of ${names.join(', ')}`,
      );
    return value;
  };
  const color = (name: string, value: Color | 'same') =>
    value === 'same' ? value : colorOf(name, value);
  return {
    thresholds: ends.map((end, at) =>
      automatic(end)
        ? { type: end.type as 'autoMin' | 'autoMax' }
        : checkThresholds([ends[at] as ThresholdInput], 1, 'a data bar')[0]!,
    ),
    gradient: input.gradient ?? true,
    minLength,
    maxLength,
    direction: oneOf('direction', input.direction, [
      'context',
      'leftToRight',
      'rightToLeft',
    ]),
    axisPosition: oneOf('axisPosition', input.axisPosition, [
      'automatic',
      'middle',
      'none',
    ]),
    border:
      input.border === undefined ? undefined : colorOf('border', input.border),
    negativeColor: color(
      'negativeColor',
      input.negativeColor ?? { rgb: 'FFFF0000' },
    ),
    negativeBorder: color('negativeBorder', input.negativeBorder ?? 'same'),
    axisColor: colorOf('axisColor', input.axisColor ?? { auto: true }),
  };
}

/** The icons a set draws where it does not draw its own, checked. */
function checkIcons(
  given: readonly CustomIcon[] | undefined,
  size: number,
  names: readonly string[],
): readonly CustomIcon[] | undefined {
  if (given === undefined) return undefined;
  if (!Array.isArray(given) || given.length !== size)
    throw new XcellError(`an icon set of ${size} icons needs ${size} icons`);
  const out: CustomIcon[] = [];
  // Counted, not mapped: `map` steps over the holes of `[a, , c]` and
  // would leave an icon short of the thresholds.
  for (let at = 0; at < given.length; at++) {
    const icon = given[at];
    if (typeof icon !== 'object' || icon === null)
      throw new XcellError(`icons[${at}] must be an object`);
    if (!names.includes(icon.iconSet) && icon.iconSet !== NO_ICON)
      throw new XcellError(
        `icons[${at}].iconSet must be one of ${[...names, NO_ICON].join(', ')}`,
      );
    // `NoIcons` draws nothing, so it has only the one place.
    const last = icon.iconSet === NO_ICON ? 0 : Number(icon.iconSet[0]) - 1;
    const id = icon.iconId;
    if (!Number.isInteger(id) || id < 0 || id > last)
      throw new XcellError(
        `icons[${at}].iconId must be a whole number from 0 to ${last}, not ${String(id)}`,
      );
    out.push({ iconSet: icon.iconSet, iconId: id });
  }
  return out;
}

const FONT_KEYS = new Set([
  'bold',
  'italic',
  'underline',
  'strike',
  'color',
  'name',
  'size',
]);

function checkStyle(
  style: ConditionalStyle | undefined,
): DifferentialStyle | undefined {
  // A rule may paint nothing: Excel writes one without a `dxfId`.
  if (style === undefined) return undefined;
  if (typeof style !== 'object' || style === null)
    throw new TypeError('this conditional format needs a style');
  const { font, fill, border, numberFormat, alignment, protection } = style;
  if (font !== undefined) {
    for (const key of Object.keys(font))
      if (!FONT_KEYS.has(key))
        throw new XcellError(
          `a conditional format's font takes only ${[...FONT_KEYS].join(', ')}`,
        );
    if (
      font.underline !== undefined &&
      font.underline !== 'single' &&
      font.underline !== 'double'
    )
      throw new XcellError('underline must be single or double');
  }

  // The same checks as cell styles: values Excel would repair are refused.
  validateStyleInput({
    ...(font ? { font } : {}),
    ...(fill ? { fill } : {}),
    ...(border ? { border } : {}),
    ...(numberFormat === undefined ? {} : { numberFormat }),
    ...(alignment ? { alignment } : {}),
    ...(protection ? { protection } : {}),
  });
  const out: {
    -readonly [K in keyof DifferentialStyle]: DifferentialStyle[K];
  } = {};
  if (font)
    out.font = {
      ...font,
      ...(font.color ? { color: normalizeColor(font.color) } : {}),
    };
  // The same as a cell's fill: Excel's conditional formatting dialog
  // offers no gradient, but the file takes one and Excel paints it
  // (16.115.2, 2026-12-03).
  if (fill) out.fill = normalizeFill(fill);
  if (border) {
    const edges: Record<string, unknown> = { ...border };
    for (const edge of BORDER_EDGES) {
      const value = border[edge];
      if (value?.color)
        edges[edge] = { ...value, color: normalizeColor(value.color) };
    }
    out.border = edges as Border;
  }
  if (numberFormat !== undefined) out.numberFormat = numberFormat;
  if (alignment) out.alignment = alignment;
  if (protection) out.protection = protection;
  if (Object.keys(out).length === 0)
    throw new XcellError(
      'a conditional format style needs a font, fill, border, number format, alignment or protection',
    );
  return out;
}
