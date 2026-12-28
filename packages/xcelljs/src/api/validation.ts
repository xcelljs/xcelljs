import type { Hyperlink } from '../codec/hyperlinks';
import type {
  ValidationOperator,
  ValidationRule,
  ValidationType,
} from '../codec/validations';
import type { WorksheetPart } from '../codec/worksheet';
import type { CellRange } from '../model/address';
import type { DateSystem, ExcelDate } from '../model/date';

import {
  ERROR_STYLES,
  VALIDATION_OPERATORS,
  VALIDATION_TYPES,
} from '../codec/validations';
import { parseRange } from '../model/address';
import { dateToSerial } from '../model/date';
import { toDisplayFormula, toStoredFormula } from '../model/formula';
import { XcellError } from '../util/errors';
import { assertXmlText } from '../xml';
import { rangeOf } from './input';

/** A bound of a rule: a formula (`'$B$1'`, `'TODAY()'`), a number, or a date. */
export type ValidationValue = string | number | ExcelDate;

/**
 * A data validation rule. Formulas are written without `=`. A list takes
 * either `values` (literal items) or `formula1` (a range such as
 * `'$H$1:$H$9'`); other kinds compare with `formula1` (and `formula2` for
 * `between`/`notBetween`). Dates count in the workbook's date system; a time
 * rule takes the time of day of a date, or a fraction of a day.
 */
export interface DataValidation {
  readonly type: ValidationType;
  /** For whole, decimal, date, time and textLength rules (default `between`). */
  readonly operator?: ValidationOperator;
  readonly formula1?: ValidationValue;
  readonly formula2?: ValidationValue;
  /** A list's literal items; none may contain a comma. */
  readonly values?: readonly string[];
  /** Blank cells pass (default `true`). */
  readonly allowBlank?: boolean;
  /** A list shows its in-cell dropdown (default `true`). */
  readonly dropdown?: boolean;
  /** Show the input message when the cell is selected (default `true`). */
  readonly showInputMessage?: boolean;
  readonly promptTitle?: string;
  readonly prompt?: string;
  /** Refuse or warn about invalid input (default `true`; `false` accepts anything). */
  readonly showErrorMessage?: boolean;
  /** `stop` refuses invalid input; `warning` and `information` let it through (default `stop`). */
  readonly errorStyle?: 'stop' | 'warning' | 'information';
  readonly errorTitle?: string;
  readonly error?: string;
}

/** A rule as read from a sheet, with the ranges it applies to. */
export interface DataValidationEntry extends DataValidation {
  readonly ranges: readonly string[];
  readonly formula1?: string;
  readonly formula2?: string;
}

/** Excel's limits for the messages of a rule. */
export const MAX_TITLE_LENGTH = 32;
export const MAX_MESSAGE_LENGTH = 255;
/**
 * Excel's limit for the values of a list with the commas between them. One of
 * 255 was there when a file was opened and one of 256 was not, however the
 * quotes in it are written (16.118, macOS, 2026-12-28).
 */
export const MAX_LIST_LENGTH = 255;
export { MAX_VALIDATIONS } from '../codec/validations';

const COMPARING = new Set<ValidationType>([
  'whole',
  'decimal',
  'date',
  'time',
  'textLength',
]);

export function toRanges(ranges: string | readonly string[]): CellRange[] {
  const list = typeof ranges === 'string' ? ranges.split(/\s+/) : ranges;
  const parsed = list.filter((r) => r !== '').map((r) => rangeOf(r));
  if (parsed.length === 0)
    throw new XcellError('a data validation needs at least one range');
  return parsed;
}

/** Validates an API rule and converts it to the stored form. */
export function toRule(
  input: DataValidation,
  system: DateSystem,
): ValidationRule {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('a data validation must be an object');
  const { type } = input;
  if (!VALIDATION_TYPES.includes(type))
    throw new XcellError(
      `data validation type must be one of ${VALIDATION_TYPES.join(', ')}`,
    );
  const operator = input.operator ?? 'between';
  if (!VALIDATION_OPERATORS.includes(operator))
    throw new XcellError(
      `data validation operator must be one of ${VALIDATION_OPERATORS.join(', ')}`,
    );
  if (input.operator !== undefined && !COMPARING.has(type))
    throw new XcellError(`a ${type} rule takes no operator`);
  const errorStyle = input.errorStyle ?? 'stop';
  if (!ERROR_STYLES.includes(errorStyle))
    throw new XcellError(
      `errorStyle must be one of ${ERROR_STYLES.join(', ')}`,
    );
  for (const name of [
    'allowBlank',
    'dropdown',
    'showInputMessage',
    'showErrorMessage',
  ] as const)
    if (input[name] !== undefined && typeof input[name] !== 'boolean')
      throw new TypeError(`${name} must be true or false`);
  for (const [name, max] of [
    ['promptTitle', MAX_TITLE_LENGTH],
    ['errorTitle', MAX_TITLE_LENGTH],
    ['prompt', MAX_MESSAGE_LENGTH],
    ['error', MAX_MESSAGE_LENGTH],
  ] as const) {
    const value = input[name];
    if (value === undefined) continue;
    if (typeof value !== 'string')
      throw new TypeError(`${name} must be a string`);
    assertXmlText(value); // refused now, not when the file is written
    if (value.length > max)
      throw new XcellError(`${name} allows ${max} characters`);
  }

  let formula1 =
    input.formula1 === undefined
      ? undefined
      : formulaOf(input.formula1, type, system, 'formula1');
  const formula2 =
    input.formula2 === undefined
      ? undefined
      : formulaOf(input.formula2, type, system, 'formula2');
  if (input.values !== undefined) {
    if (type !== 'list') throw new XcellError('only a list rule takes values');
    if (formula1 !== undefined)
      throw new XcellError('a list takes values or formula1, not both');
    formula1 = listFormula(input.values);
  }
  if (type === 'any') {
    if (formula1 !== undefined || formula2 !== undefined)
      throw new XcellError('an any rule takes no formulas');
  } else if (formula1 === undefined) {
    throw new XcellError(
      `a ${type} rule needs formula1${type === 'list' ? ' or values' : ''}`,
    );
  }
  const needsSecond =
    COMPARING.has(type) &&
    (operator === 'between' || operator === 'notBetween');
  if (needsSecond && formula2 === undefined)
    throw new XcellError(`a ${operator} rule needs formula2`);
  if (!needsSecond && formula2 !== undefined)
    throw new XcellError(`formula2 is only for between and notBetween`);
  if (input.dropdown !== undefined && type !== 'list')
    throw new XcellError('only a list rule has a dropdown');
  return {
    type,
    operator,
    ...(formula1 === undefined ? {} : { formula1 }),
    ...(formula2 === undefined ? {} : { formula2 }),
    allowBlank: input.allowBlank ?? true,
    showDropDown: input.dropdown === false,
    showInputMessage: input.showInputMessage ?? true,
    showErrorMessage: input.showErrorMessage ?? true,
    errorStyle,
    ...messages(input),
  };
}

/** The API form of a stored rule. */
export function fromRule(
  rule: ValidationRule,
): Omit<DataValidationEntry, 'ranges'> {
  const values =
    rule.type === 'list' && rule.formula1 !== undefined
      ? listValues(rule.formula1)
      : undefined;
  return {
    type: rule.type,
    ...(COMPARING.has(rule.type) ? { operator: rule.operator } : {}),
    ...(values
      ? { values }
      : rule.formula1 === undefined
        ? {}
        : { formula1: toDisplayFormula(rule.formula1) }),
    ...(rule.formula2 === undefined
      ? {}
      : { formula2: toDisplayFormula(rule.formula2) }),
    allowBlank: rule.allowBlank,
    ...(rule.type === 'list' ? { dropdown: !rule.showDropDown } : {}),
    showInputMessage: rule.showInputMessage,
    showErrorMessage: rule.showErrorMessage,
    errorStyle: rule.errorStyle,
    ...messages(rule),
  };
}

function messages(source: {
  readonly promptTitle?: string | undefined;
  readonly prompt?: string | undefined;
  readonly errorTitle?: string | undefined;
  readonly error?: string | undefined;
}): Partial<Record<'promptTitle' | 'prompt' | 'errorTitle' | 'error', string>> {
  const out: Partial<
    Record<'promptTitle' | 'prompt' | 'errorTitle' | 'error', string>
  > = {};
  for (const name of [
    'promptTitle',
    'prompt',
    'errorTitle',
    'error',
  ] as const) {
    const value = source[name];
    if (value !== undefined) out[name] = value;
  }
  return out;
}

function formulaOf(
  value: ValidationValue,
  type: ValidationType,
  system: DateSystem,
  name: string,
): string {
  if (typeof value === 'string') {
    const formula = value.startsWith('=') ? value.slice(1) : value;
    if (formula === '') throw new XcellError(`${name} is empty`);
    assertXmlText(formula);
    // As Excel stores it, like a cell's formula.
    return toStoredFormula(formula).formula;
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value))
      throw new XcellError(`${name} must be a finite number`);
    return String(value);
  }
  if (typeof value === 'object' && value !== null) {
    if (type !== 'date' && type !== 'time')
      throw new XcellError(`${name}: only date and time rules take dates`);
    const serial = dateToSerial(value, system);
    // A time rule compares the time of day only.
    return String(type === 'time' ? serial - Math.floor(serial) : serial);
  }
  throw new TypeError(`${name} must be a formula, a number or a date`);
}

/** `"a,b,c"` for literal items, with quotes doubled. */
function listFormula(values: readonly string[]): string {
  if (!Array.isArray(values) || values.length === 0)
    throw new XcellError('a list needs at least one value');
  for (const value of values) {
    if (typeof value !== 'string')
      throw new TypeError('list values must be strings');
    assertXmlText(value);
    if (value.includes(','))
      throw new XcellError(`list value "${value}" contains a comma`);
  }
  const said = values.join(',');
  if (said.length > MAX_LIST_LENGTH)
    throw new XcellError(
      `a list's values take ${said.length} characters; Excel allows ${MAX_LIST_LENGTH}`,
    );
  return `"${said.replace(/"/g, '""')}"`;
}

/** The items of a literal list formula, or `undefined` for a reference. */
function listValues(formula: string): string[] | undefined {
  if (!/^"([^"]|"")*"$/.test(formula)) return undefined;
  return formula.slice(1, -1).replace(/""/g, '"').split(',');
}

/**
 * The references that name a range. A file may write anything for one; the
 * codec keeps it and is careful around it, and it is handed to nobody as a
 * range they could read.
 */
export function readableRanges(refs: readonly string[]): string[] {
  return refs.filter((ref) => parseRange(ref) !== undefined);
}

/** A sheet's links, each on a cell or a range. */
export function readHyperlinks(
  part: WorksheetPart,
): (Hyperlink & { readonly ref: string })[] {
  return part.hyperlinks
    .list()
    .filter(({ ref }) => parseRange(ref) !== undefined);
}

/** A sheet's validation rules, each with the ranges it can be read over. */
export function readValidations(part: WorksheetPart): DataValidationEntry[] {
  return part.validations.list().map(({ ranges, rule }) => ({
    ranges: readableRanges(ranges),
    ...fromRule(rule),
  }));
}
