import type { ExcelDate } from './date';
import type { Font } from './style';

import { deepFreeze } from '../util/freeze';
import { formatDate } from './date';

export const ERROR_CODES = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#CONNECT!',
  '#BUSY!',
  '#UNKNOWN!',
  '#PYTHON!',
] as const;

/**
 * Error values. The list follows what Excel writes today; an unrecognised code
 * read from a file is kept as-is rather than rejected.
 */
export type ErrorCode = (typeof ERROR_CODES)[number] | (string & {});

export interface RichTextRun {
  readonly text: string;
  /** Run properties. Absent means the cell's own font. */
  readonly font?: Font;
}

/** How a formula cell shares its definition with others (ECMA-376 18.3.1.40). */
export interface SharedFormula {
  /** The `si` group index. */
  readonly index: number;
  /** Set on the group's anchor cell: the range the group covers. */
  readonly ref?: string;
}

export type CellValue =
  | { readonly kind: 'empty' }
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly value: string }
  | { readonly kind: 'richText'; readonly runs: readonly RichTextRun[] }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error'; readonly code: ErrorCode }
  | { readonly kind: 'date'; readonly value: ExcelDate }
  | FormulaValue;

export interface FormulaValue {
  readonly kind: 'formula';
  /** Formula text without the leading `=`, as stored in the file. Empty for shared-formula members. */
  readonly formula: string;
  /** The cached result Excel computed last time, if the file has one. */
  readonly result?: Exclude<CellValue, FormulaValue>;
  readonly shared?: SharedFormula;
  /** Set on an array formula's anchor cell: the range it fills. */
  readonly array?: { readonly ref: string };
  /**
   * A dynamic array formula (Excel 365): it spills into the cells it needs.
   * Written as an array formula over its own cell when no `array` is given.
   */
  readonly dynamic?: boolean;
}

export type CellValueKind = CellValue['kind'];

export const EMPTY: CellValue = Object.freeze({ kind: 'empty' });

/**
 * The value, frozen all the way down. A reader hands out one for every cell
 * of a file, and most hold nothing but text or a number: those are frozen as
 * they are, without looking for objects inside.
 */
export function frozenValue(value: CellValue): CellValue {
  switch (value.kind) {
    case 'string':
    case 'number':
    case 'boolean':
      return Object.freeze(value);
    case 'date':
      Object.freeze(value.value);
      return Object.freeze(value);
    default:
      return deepFreeze(value);
  }
}

/** Plain text of a value, the way it is stored (not formatted for display). */
export function valueToText(value: CellValue): string {
  switch (value.kind) {
    case 'empty':
      return '';
    case 'string':
      return value.value;
    case 'richText':
      return value.runs.map((r) => r.text).join('');
    case 'number':
      return String(value.value);
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE';
    case 'error':
      return value.code;
    case 'date':
      return formatDate(value.value);
    case 'formula':
      return value.result ? valueToText(value.result) : '';
  }
}
