import type { CellValue, FormulaValue } from '../model/value';
import type { XmlAttribute } from '../xml';
import type { Spelling } from './namespace';
import type { CellRecord, RowRecord, SheetContext } from './worksheet';

import { columnName } from '../model/address';
import { dateToSerial, hasTime } from '../model/date';
import { BUILTIN_NUMBER_FORMATS, DATE_FORMAT_ID } from '../model/number-format';
import { WriteError } from '../util/errors';
import { escapeAttribute, escapeText } from '../xml';
import { serializeStringItem, xmlSpace } from './shared-strings';
import { encodeXstring } from './xstring';

export const MAX_STRING_LENGTH = 32_767;

export function formatAttributes(attributes: readonly XmlAttribute[]): string {
  if (attributes.length === 0) return '';
  return attributes
    .map((a) => ` ${a.name}="${escapeAttribute(a.value)}"`)
    .join('');
}

/**
 * Encodes rows and cells to SpreadsheetML. Shared by the in-memory writer and
 * the streaming writer, so both produce the same markup for the same model (P4).
 */
export class CellEncoder {
  /** Qualified tag names, spelled once: every cell needs them. */
  private readonly tag: Readonly<
    Record<'row' | 'c' | 'v' | 'f' | 'is' | 't', string>
  >;
  /** Column letters by column number, built as columns are first used. */
  private readonly columnNames: string[] = [];
  /** Style with a date (or date-time) format added, by base style. */
  private readonly dateStyles = new Map<number, number>();
  /** The `cm` value for dynamic array formulas, asked for once. */
  private dynamicIndex: number | undefined;

  constructor(
    private readonly ns: Spelling,
    private readonly context: SheetContext,
  ) {
    const q = (local: string) => ns.qualify(local);
    this.tag = {
      row: q('row'),
      c: q('c'),
      v: q('v'),
      f: q('f'),
      is: q('is'),
      t: q('t'),
    };
  }

  private dynamicArray(): number {
    return (this.dynamicIndex ??= (this.context.dynamicArray ?? noMetadata)());
  }

  /** `<row>` markup with its cells, in column order. */
  row(index: number, row: RowRecord): string {
    const tag = this.tag.row;
    const attributes = formatAttributes(row.attributes);
    if (row.cells.size === 0 && !row.extra)
      return row.attributes.length > 0
        ? `<${tag} r="${index}"${attributes}/>`
        : '';
    // Cells are almost always added left to right; sort only when they were not.
    let cols: Iterable<number> = row.cells.keys();
    let last = 0;
    for (const c of row.cells.keys()) {
      if (c < last) {
        cols = [...row.cells.keys()].sort((a, b) => a - b);
        break;
      }
      last = c;
    }
    let xml = `<${tag} r="${index}"${attributes}>`;
    for (const c of cols) xml += this.cell(index, c, row.cells.get(c)!);
    return `${xml}${row.extra ?? ''}</${tag}>`;
  }

  /**
   * `<c>` markup. A date in a cell without a date format gets one (the
   * record's style is updated to it), as Excel does when you type a date.
   */
  cell(row: number, col: number, record: CellRecord): string {
    const { v, f, c } = this.tag;
    const ref = `${(this.columnNames[col] ??= columnName(col))}${row}`;
    let style = record.style;
    let type: string | undefined;
    let children = '';

    const value = record.value;
    let scalar: Exclude<CellValue, FormulaValue> =
      value.kind === 'formula' ? (value.result ?? { kind: 'empty' }) : value;
    if (value.kind === 'formula') {
      const attrs: XmlAttribute[] = [];
      if (value.shared) {
        attrs.push({ name: 't', value: 'shared' });
        if (value.shared.ref !== undefined)
          attrs.push({ name: 'ref', value: value.shared.ref });
        attrs.push({ name: 'si', value: String(value.shared.index) });
      } else if (value.array || value.dynamic) {
        // A dynamic array formula is an array formula over its own cell
        // until Excel spills it.
        attrs.push(
          { name: 't', value: 'array' },
          { name: 'ref', value: value.array?.ref ?? ref },
        );
      }
      if (record.formulaAttributes) attrs.push(...record.formulaAttributes);
      const open = `${f}${formatAttributes(attrs)}`;
      const kept = record.formulaXml;
      const { before = '', after = '' } = record.formulaComments ?? {};
      // The markup read is written back only while it is still this formula's.
      const body =
        kept?.formula === value.formula
          ? kept.raw
          : `${before}${escapeText(encodeXstring(value.formula))}${after}`;
      children += body ? `<${open}>${body}</${f}>` : `<${open}/>`;
      if (scalar.kind === 'string' || scalar.kind === 'richText') {
        // A formula's string result is stored inline as t="str".
        type = 'str';
        const text =
          scalar.kind === 'string'
            ? scalar.value
            : scalar.runs.map((r) => r.text).join('');
        children += `<${v}>${escapeText(encodeXstring(text))}</${v}>`;
        scalar = { kind: 'empty' };
      }
    }

    switch (scalar.kind) {
      case 'empty':
        break;
      case 'number':
        children += `<${v}>${formatNumber(scalar.value, ref)}</${v}>`;
        break;
      case 'boolean':
        type = 'b';
        children += `<${v}>${scalar.value ? 1 : 0}</${v}>`;
        break;
      case 'error':
        type = 'e';
        children += `<${v}>${escapeText(scalar.code)}</${v}>`;
        break;
      case 'date': {
        const serial = dateToSerial(scalar.value, this.context.dateSystem);
        if (!this.context.styles.isDateFormat(style)) {
          const time = hasTime(scalar.value);
          // Styles are append-only, so a base style always gains the same index.
          const key = style * 2 + (time ? 1 : 0);
          let dated = this.dateStyles.get(key);
          if (dated === undefined) {
            const id = time
              ? this.context.styles.dateTimeFormat
              : DATE_FORMAT_ID;
            dated = this.context.styles.intern(
              {
                ...this.context.styles.resolve(style),
                numberFormat: BUILTIN_NUMBER_FORMATS.get(id)!,
              },
              style,
            );
            this.dateStyles.set(key, dated);
          }
          style = dated;
          record.style = style; // the cell now carries the date format it needs
        }
        children += `<${v}>${formatNumber(serial, ref)}</${v}>`;
        break;
      }
      case 'string':
      case 'richText': {
        const length =
          scalar.kind === 'string'
            ? scalar.value.length
            : scalar.runs.reduce((n, r) => n + r.text.length, 0);
        if (length > MAX_STRING_LENGTH)
          throw new WriteError(
            `${ref}: text is ${length} characters; Excel allows ${MAX_STRING_LENGTH}`,
          );
        const sst = this.context.sharedStrings;
        if (record.inlineXml) {
          // Unchanged inline string: keep its original markup and form.
          type = 'inlineStr';
          children += record.inlineXml;
        } else if (sst) {
          type = 's';
          children += `<${v}>${sst.indexOf(scalar)}</${v}>`;
        } else if (scalar.kind === 'string') {
          // serializeStringItem's markup, built directly: most cells are plain text.
          type = 'inlineStr';
          const { is, t } = this.tag;
          const text = scalar.value;
          children += `<${is}><${t}${xmlSpace(text)}>${escapeText(encodeXstring(text))}</${t}></${is}>`;
        } else {
          type = 'inlineStr';
          children += serializeStringItem(scalar, this.ns, 'is');
        }
        break;
      }
    }

    children += record.extra ?? '';
    // A dynamic array formula points at its cell metadata (one read from
    // the file keeps the `cm` it has).
    const metadata =
      value.kind === 'formula' &&
      value.dynamic &&
      !record.attributes?.some((a) => a.name === 'cm')
        ? ` cm="${this.dynamicArray()}"`
        : '';
    const attrs =
      ` r="${ref}"` +
      (style !== 0 ? ` s="${style}"` : '') +
      (type ? ` t="${type}"` : '') +
      metadata +
      (record.attributes ? formatAttributes(record.attributes) : '');
    return children ? `<${c}${attrs}>${children}</${c}>` : `<${c}${attrs}/>`;
  }
}

function noMetadata(): number {
  throw new WriteError('this workbook cannot take dynamic array formulas');
}

function formatNumber(value: number, ref: string): string {
  if (!Number.isFinite(value))
    throw new WriteError(`${ref}: ${value} cannot be stored in a cell`);
  return String(value);
}
