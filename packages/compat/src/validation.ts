import type {
  DataValidation,
  DataValidationEntry,
  DateSystem,
  ValidationOperator,
  ValidationType,
  ValidationValue,
} from '@xcelljs/core';

import { XcellError, fromJsDate, serialToDate, toJsDate } from '@xcelljs/core';

/** A bound of a rule, as ExcelJS takes one. */
export type CompatValidationValue = string | number | Date;

/**
 * A data validation rule, with the names ExcelJS uses: the two bounds sit
 * in one `formulae` array, and a list's items are one quoted string
 * (`'"One,Two"'`) rather than an array.
 */
export interface CompatDataValidation {
  type?: ValidationType;
  operator?: ValidationOperator;
  formulae?: readonly CompatValidationValue[];
  allowBlank?: boolean;
  /** Whether a list shows its in-cell dropdown. */
  showDropDown?: boolean;
  showInputMessage?: boolean;
  promptTitle?: string;
  prompt?: string;
  showErrorMessage?: boolean;
  /**
   * `stop`, `warning` or `information`. ExcelJS says `string`, and writes
   * `'error'` too, which the file has no room for.
   */
  errorStyle?: string;
  errorTitle?: string;
  error?: string;
}

/** The types whose bounds ExcelJS reads back as numbers. */
const NUMERIC = new Set<ValidationType>(['whole', 'textLength', 'decimal']);

/** A list's items as one quoted string: `["a", 'b"c']` → `'"a,b""c"'`. */
function listLiteral(values: readonly string[]): string {
  return `"${values.map((value) => value.replace(/"/g, '""')).join(',')}"`;
}

/** The items of `'"a,b"'`, or `undefined` when the text is a formula. */
function listItems(formula: string): string[] | undefined {
  if (!/^"(?:[^"]|"")*"$/.test(formula)) return undefined;
  return formula.slice(1, -1).replace(/""/g, '"').split(',');
}

/**
 * The rule as the core takes one. ExcelJS leaves a flag out to mean false
 * while the core's own default is true, so every flag is spelled out.
 */
/**
 * Whether two rules say the same thing. Both are put through the same
 * conversion first, so the order the fields were written in does not
 * matter.
 */
export function sameValidation(
  a: CompatDataValidation,
  b: CompatDataValidation,
): boolean {
  return (
    JSON.stringify(toCoreValidation(a)) === JSON.stringify(toCoreValidation(b))
  );
}

export function toCoreValidation(rule: CompatDataValidation): DataValidation {
  if (typeof rule !== 'object' || rule === null)
    throw new TypeError('a data validation must be an object');
  // A rule with no type validates nothing, which the file calls `none`
  // and both ExcelJS and the core call `any`.
  const type = rule.type ?? 'any';
  const bounds = rule.formulae ?? [];
  // A rule compares against one bound, or two for `between`. ExcelJS
  // writes the first two and drops the rest without a word.
  if (bounds.length > 2)
    throw new XcellError(
      `a data validation takes one bound, or two for between, not ${bounds.length}`,
    );
  const [first, second] = bounds;
  const items = typeof first === 'string' ? listItems(first) : undefined;
  return {
    type,
    ...(rule.operator === undefined ? {} : { operator: rule.operator }),
    ...(type === 'list' && items !== undefined
      ? { values: items }
      : first === undefined
        ? {}
        : { formula1: bound(first) }),
    ...(second === undefined ? {} : { formula2: bound(second) }),
    allowBlank: rule.allowBlank ?? false,
    ...(rule.showDropDown === undefined ? {} : { dropdown: rule.showDropDown }),
    showInputMessage: rule.showInputMessage ?? false,
    showErrorMessage: rule.showErrorMessage ?? false,
    // The file knows `stop`, `warning` and `information`; ExcelJS writes
    // `error`, which no reader understands, so it is read as the `stop`
    // it means (apps/docs/migration.md).
    ...(rule.errorStyle === undefined
      ? {}
      : {
          // The core refuses what is none of them.
          errorStyle: (rule.errorStyle === 'error'
            ? 'stop'
            : rule.errorStyle) as 'stop',
        }),
    ...(rule.promptTitle === undefined
      ? {}
      : { promptTitle: rule.promptTitle }),
    ...(rule.prompt === undefined ? {} : { prompt: rule.prompt }),
    ...(rule.errorTitle === undefined ? {} : { errorTitle: rule.errorTitle }),
    ...(rule.error === undefined ? {} : { error: rule.error }),
  };
}

/**
 * A bound as the core takes it. A `Date` becomes the calendar parts Excel
 * shows, read in UTC as compat reads a cell's date; the core turns those
 * into a serial with the workbook's date system.
 */
function bound(value: CompatValidationValue): ValidationValue {
  if (value instanceof Date) return fromJsDate(value, 'utc');
  if (typeof value === 'number' || typeof value === 'string') return value;
  throw new XcellError(
    `a data validation bound must be a number, a formula or a date, not ${typeof value}`,
  );
}

/**
 * The rule as ExcelJS hands one back: only the flags that are set, the
 * operator only where the type has one, and each bound in the shape
 * ExcelJS reads it in (`data-validations-xform.js`) — a number for whole,
 * textLength and decimal, a `Date` for date, the text as written for the
 * rest.
 */
export function fromCoreValidation(
  entry: Omit<DataValidationEntry, 'ranges'>,
  system: DateSystem,
): CompatDataValidation {
  const formulae: CompatValidationValue[] = [];
  // A rule that validates nothing compares nothing either. A file ExcelJS
  // wrote can hold a bound under no type, where no reader looks at it;
  // leaving it out is what makes the rule writable again.
  if (entry.type !== 'any') {
    if (entry.values !== undefined) formulae.push(listLiteral(entry.values));
    else if (entry.formula1 !== undefined)
      formulae.push(read(entry.formula1, entry.type, system));
    if (entry.formula2 !== undefined)
      formulae.push(read(entry.formula2, entry.type, system));
  }
  return {
    type: entry.type,
    ...(entry.operator === undefined ? {} : { operator: entry.operator }),
    ...(formulae.length === 0 ? {} : { formulae }),
    ...(entry.allowBlank ? { allowBlank: true } : {}),
    ...(entry.dropdown === false ? { showDropDown: false } : {}),
    ...(entry.showInputMessage ? { showInputMessage: true } : {}),
    ...(entry.promptTitle === undefined
      ? {}
      : { promptTitle: entry.promptTitle }),
    ...(entry.prompt === undefined ? {} : { prompt: entry.prompt }),
    ...(entry.showErrorMessage ? { showErrorMessage: true } : {}),
    ...(entry.errorStyle === 'stop' || entry.errorStyle === undefined
      ? {}
      : { errorStyle: entry.errorStyle }),
    ...(entry.errorTitle === undefined ? {} : { errorTitle: entry.errorTitle }),
    ...(entry.error === undefined ? {} : { error: entry.error }),
  };
}

function read(
  formula: string,
  type: ValidationType,
  system: DateSystem,
): CompatValidationValue {
  if (type === 'date') {
    // A date rule may still compare against a formula (`TODAY()`), which
    // is no serial; ExcelJS reads that as `NaN`, and the text is truer.
    if (!isNumber(formula)) return formula;
    // A serial outside Excel's own range is no date either.
    const excel = serialToDate(Number(formula), system);
    if (excel === undefined) return formula;
    const date = toJsDate(excel, 'utc');
    // Excel's 1900 system has a day JS has not — 1900-02-29, serial 60 —
    // so a `Date` there comes back one day late. Where the two cannot
    // agree, the serial is left as the text it is.
    return sameDate(excel, fromJsDate(date, 'utc')) ? date : formula;
  }
  // The whole text has to be the number, and the number it gives has to
  // be the one written. ExcelJS runs `parseInt` over a whole or
  // textLength bound and `parseFloat` over a decimal one, so `'1+A1'`
  // reads back as `1` there, `'1E2'` as `1` and `'.5'` as `NaN` — each of
  // them loses the rule the moment it is written anywhere else.
  if (!NUMERIC.has(type) || !isNumber(formula)) return formula;
  return Number(formula);
}

function sameDate(
  a: ReturnType<typeof fromJsDate>,
  b: ReturnType<typeof fromJsDate>,
): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}

function isNumber(text: string): boolean {
  return text.trim() !== '' && Number.isFinite(Number(text));
}
