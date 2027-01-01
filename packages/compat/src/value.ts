import type { CellValue, ErrorCode, FormulaValue } from '@xcelljs/core';

import { XcellError, fromJsDate, toJsDate } from '@xcelljs/core';

import { type CompatFont, fromCoreFont, toCoreFont } from './font';

export interface CompatErrorValue {
  error: ErrorCode;
}

export interface CompatRichText {
  text: string;
  font?: CompatFont;
}

export interface CompatRichTextValue {
  richText: CompatRichText[];
}

export interface CompatHyperlinkValue {
  text: string;
  hyperlink: string;
  tooltip?: string;
}

export interface CompatSharedFormulaValue {
  /** The address of the cell whose formula this one shares (`A1`). */
  sharedFormula: string;
  result?: CompatResult;
}

export interface CompatFormulaValue {
  formula: string;
  /**
   * `'array'` for a formula that fills a range of its own, with {@link ref}
   * saying which. ExcelJS also writes `'shared'` for the cell a fill-down
   * group takes its text from; compat cannot write that one back.
   */
  shareType?: 'array' | 'shared';
  /** The range an array formula fills (`A1:A2`); nothing without {@link shareType}. */
  ref?: string;
  /**
   * ExcelJS allows a number, string, boolean, date or error here. Rich text
   * is in the list too because the core can read a formula whose cached
   * result the file holds as rich text, and compat hands back what it read.
   */
  result?: CompatResult;
}

/** What may be cached as a formula's result. */
export type CompatResult =
  number | string | boolean | Date | CompatErrorValue | CompatRichTextValue;

/** A cell value as ExcelJS 4.4.0 reads and writes one. */
export type CompatCellValue =
  | null
  | undefined
  | number
  | string
  | boolean
  | Date
  | CompatErrorValue
  | CompatRichTextValue
  | CompatHyperlinkValue
  | CompatFormulaValue
  | CompatSharedFormulaValue;

export function isHyperlinkValue(
  value: CompatCellValue,
): value is CompatHyperlinkValue {
  return (
    typeof value === 'object' &&
    value !== null &&
    !(value instanceof Date) &&
    'hyperlink' in value
  );
}

/**
 * The core value an ExcelJS value stands for. The date system matters: the
 * core keeps a date as the calendar parts Excel shows, so the JS `Date` is
 * read in UTC, which is how ExcelJS converts one as well.
 *
 * A `{text, hyperlink}` value is not a value of its own here — the core
 * keeps the link beside the cell — so {@link toCoreValue} takes its text and
 * the caller sets the link.
 *
 * Any other object is written as its JSON.
 */
export function toCoreValue(value: CompatCellValue): CellValue {
  if (value === null || value === undefined) return { kind: 'empty' };
  if (value instanceof Date)
    return { kind: 'date', value: fromJsDate(value, 'utc') };
  switch (typeof value) {
    case 'number':
      return { kind: 'number', value };
    case 'string':
      return { kind: 'string', value };
    case 'boolean':
      return { kind: 'boolean', value };
  }
  if (typeof value !== 'object')
    return { kind: 'string', value: jsonOf(value) };
  // ExcelJS's own test for a string, which one in a box passes too.
  if ((value as unknown) instanceof String)
    return { kind: 'string', value: String(value) };
  // An object that says it has no error is not an error value.
  if ('error' in value && (value.error as unknown) !== null)
    return { kind: 'error', code: value.error };
  if ('richText' in value)
    return {
      kind: 'richText',
      runs: value.richText.map((run) => ({
        text: run.text,
        ...(run.font === undefined ? {} : { font: toCoreFont(run.font) }),
      })),
    };
  if ('hyperlink' in value) return partOf(value.text);
  if ('formula' in value) {
    if (value.formula === '')
      throw new XcellError('a formula cannot be empty text');
    const array = toArray(value);
    const result = toCoreResult(value.result);
    return {
      kind: 'formula',
      // ExcelJS writes the formula text into `<f>` as it is given; so does
      // the core's `CellValue`, which is the stored form (apps/docs/migration.md).
      formula: value.formula,
      ...(array === undefined ? {} : { array }),
      ...(result === undefined ? {} : { result }),
    };
  }
  // Two more that ExcelJS has a meaning for, which reach here only where
  // they cannot be written.
  if ('sharedFormula' in value || 'sharedString' in value)
    throw unwritten(value);
  return { kind: 'string', value: jsonOf(value) };
}

/**
 * The text of an object that is no value of ExcelJS's: its JSON, which is
 * what ExcelJS puts in the file (4.4.0 measured, 2027-01-02).
 */
function jsonOf(value: unknown): string {
  let text: string | undefined;
  try {
    text = JSON.stringify(value);
  } catch {
    // A `bigint`, or an object that holds itself.
  }
  if (text === undefined)
    throw new XcellError(
      `@xcelljs/compat does not write a value with no JSON of its own (${typeof value})`,
    );
  return text;
}

/**
 * A value inside another one: a formula's result, or the text of a link.
 * ExcelJS cannot write any other object there, so it is refused.
 */
export function partOf(value: CompatCellValue): CellValue {
  if (isPlainObject(value)) throw unwritten(value);
  return toCoreValue(value);
}

/** What a formula's cell caches, or `undefined` for no result. */
export function toCoreResult(
  value: CompatResult | undefined,
): Exclude<CellValue, FormulaValue> | undefined {
  const result = partOf(value);
  if (result.kind === 'formula')
    throw new XcellError('a formula result cannot be another formula');
  return result.kind === 'empty' ? undefined : result;
}

/** Whether ExcelJS would write this as JSON text. */
function isPlainObject(value: CompatCellValue): boolean {
  return (
    typeof value === 'object' &&
    value !== null &&
    !(value instanceof Date) &&
    !VALUE_KEYS.some((key) => key in value)
  );
}

/** The keys that make an object a value of ExcelJS's. */
const VALUE_KEYS = ['error', 'richText', 'hyperlink', 'formula'];

export function unwritten(value: unknown): XcellError {
  return new XcellError(
    `@xcelljs/compat does not write this value: ${JSON.stringify(value)}`,
  );
}

/**
 * Whether this is the value that makes a cell read another cell's
 * formula (`{sharedFormula: 'B1'}`). It is written by joining that
 * cell's group, which the sheet does, so it never reaches
 * {@link toCoreValue}.
 */
/**
 * Whether this is the value that writes a formula and says which cells
 * read it (`{formula, shareType: 'shared', ref}`). The group is the
 * sheet's to write, so it never reaches {@link toCoreValue}.
 */
export function isSharedMasterValue(
  value: CompatCellValue,
): value is CompatFormulaValue & { ref: string } {
  return (
    typeof value === 'object' &&
    value !== null &&
    'formula' in value &&
    value.shareType === 'shared' &&
    value.ref !== undefined
  );
}

export function isSharedFormulaValue(
  value: CompatCellValue,
): value is CompatSharedFormulaValue {
  return (
    typeof value === 'object' &&
    value !== null &&
    'sharedFormula' in value &&
    !('formula' in value)
  );
}

/**
 * The range an ExcelJS formula value fills, for the one kind compat can
 * write. A `'shared'` group needs the `si` number the core keys it by,
 * which ExcelJS does not carry, so writing one is refused rather than
 * quietly written as a formula of its own.
 */
function toArray(
  value: CompatFormulaValue,
): { readonly ref: string } | undefined {
  // A `ref` alone says nothing: ExcelJS writes a formula of its own, and
  // the cells of the range stay as they were (4.4.0 measured, 2027-01-02).
  if (value.shareType === undefined) return undefined;
  if (value.shareType !== 'array')
    throw new XcellError(
      `a formula's \`shareType\` is 'array' or 'shared', not ${JSON.stringify(value.shareType)}`,
    );
  if (value.ref === undefined)
    throw new XcellError('an array formula needs the `ref` it fills');
  return { ref: value.ref };
}

/**
 * The ExcelJS value a core value stands for; the inverse of
 * {@link toCoreValue}. A cell that only shares another cell's formula has
 * no formula text of its own in the file, so it needs the address of the
 * cell it shares with — `anchor` — to read as ExcelJS reads it,
 * `{sharedFormula}`.
 */
export function fromCoreValue(
  value: CellValue,
  anchor?: (index: number) => string | undefined,
): CompatCellValue {
  if (value.kind !== 'formula') return fromCoreResult(value);
  const result = value.result && fromCoreResult(value.result);
  const tail = result === null || result === undefined ? {} : { result };
  const shared =
    value.formula === '' && value.shared !== undefined
      ? anchor?.(value.shared.index)
      : undefined;
  if (shared !== undefined) return { sharedFormula: shared, ...tail };
  return {
    formula: value.formula,
    ...tail,
    ...(value.array === undefined
      ? {}
      : { ref: value.array.ref, shareType: 'array' as const }),
  };
}

/**
 * The ExcelJS value a core value that is not a formula stands for — which
 * is also everything that may be cached as a formula's result.
 */
function fromCoreResult(
  value: Exclude<CellValue, FormulaValue>,
): CompatResult | null {
  switch (value.kind) {
    case 'empty':
      return null;
    case 'number':
    case 'string':
    case 'boolean':
      return value.value;
    case 'date':
      return toJsDate(value.value, 'utc');
    case 'error':
      return { error: value.code };
    case 'richText':
      return {
        richText: value.runs.map((run) => ({
          text: run.text,
          ...(run.font === undefined ? {} : { font: fromCoreFont(run.font) }),
        })),
      };
  }
}
