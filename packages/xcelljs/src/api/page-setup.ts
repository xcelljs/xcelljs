import type { HeaderFooterText } from '../codec/print';
import type { BuiltInName } from '../codec/workbook';
import type { WorksheetPart } from '../codec/worksheet';

import { isTrue, unsignedIntOf } from '../codec/attributes';
import {
  HEADER_FOOTER_TEXTS,
  readAttributes,
  readHeaderFooterTexts,
  writeAttributes,
  writeHeaderFooter,
} from '../codec/print';
import { readSheetPrChild, writeSheetPrChild } from '../codec/sheet-settings';
import { absoluteRange, quoteSheetName } from '../codec/workbook';
import {
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  columnName,
} from '../model/address';
import { XcellError } from '../util/errors';
import { rangeOf } from './input';

/** Page margins in inches. */
export interface PageMargins {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
  readonly header: number;
  readonly footer: number;
}

/** Rows and columns printed on every page (`'1:2'`, `'A:B'`). */
export interface PrintTitles {
  readonly rows?: string;
  readonly columns?: string;
}

/** How a sheet prints. Absent settings are Excel's defaults. */
export interface PageSetup {
  readonly orientation?: 'portrait' | 'landscape';
  /** Excel's paper size code (1 Letter, 9 A4, …). */
  readonly paperSize?: number;
  /** Print scale in percent (10–400); ignored while `fitToPage` is on. */
  readonly scale?: number;
  /** Scale to fit `fitToWidth` × `fitToHeight` pages instead of `scale`. */
  readonly fitToPage?: boolean;
  /** Pages across when fitting (0: as many as needed; Excel's default is 1). */
  readonly fitToWidth?: number;
  /** Pages down when fitting (0: as many as needed; Excel's default is 1). */
  readonly fitToHeight?: number;
  readonly pageOrder?: 'downThenOver' | 'overThenDown';
  readonly blackAndWhite?: boolean;
  readonly draft?: boolean;
  /** Number of the first page (instead of automatic numbering). */
  readonly firstPageNumber?: number;
  /** How many copies the printer is asked for (1–32767). */
  readonly copies?: number;
  /** Print resolution across, in dots per inch; Excel's default is 600. */
  readonly horizontalDpi?: number;
  /** Print resolution down, in dots per inch; Excel's default is 600. */
  readonly verticalDpi?: number;
  /**
   * Print with the printer's own settings rather than the ones here.
   * **This one is on unless the file turns it off**, so it reads as
   * `false` only where the file says so and is absent otherwise, as a
   * setting at Excel's default is everywhere in this interface.
   */
  readonly usePrinterDefaults?: boolean;
  readonly cellComments?: 'none' | 'asDisplayed' | 'atEnd';
  readonly errors?: 'displayed' | 'blank' | 'dash' | 'NA';
  readonly horizontalCentered?: boolean;
  readonly verticalCentered?: boolean;
  /** Print row and column headings. */
  readonly headings?: boolean;
  readonly gridLines?: boolean;
  readonly margins?: PageMargins;
  /** The printed range (`'A1:F40'`), or several separated by commas (`'A1:B9,D1:E9'`). */
  readonly printArea?: string;
  readonly printTitles?: PrintTitles;
}

/**
 * Changes to a sheet's page setup: a key set to a value changes it, a key
 * set to `undefined` returns it to Excel's default, an absent key stays.
 * `margins` may give only some sides; the others keep their values.
 */
export type PageSetupInput = {
  readonly [K in keyof PageSetup]?: K extends 'margins'
    ? Partial<PageMargins> | undefined
    : PageSetup[K] | undefined;
};

/** Headers and footers. Texts use Excel's codes (`&L`, `&C`, `&R`, `&P`, `&N`, `&&`). */
export interface HeaderFooter {
  readonly oddHeader?: string;
  readonly oddFooter?: string;
  readonly evenHeader?: string;
  readonly evenFooter?: string;
  readonly firstHeader?: string;
  readonly firstFooter?: string;
  /** Even pages use `evenHeader`/`evenFooter` (default `false`). */
  readonly differentOddEven?: boolean;
  /** The first page uses `firstHeader`/`firstFooter` (default `false`). */
  readonly differentFirst?: boolean;
  /** Scale with the page (default `true`). */
  readonly scaleWithDoc?: boolean;
  /** Align with the page margins (default `true`). */
  readonly alignWithMargins?: boolean;
}

/**
 * Changes to headers and footers, as for {@link PageSetupInput}. Setting an
 * even or first-page text also turns on `differentOddEven` or
 * `differentFirst` unless the change says otherwise.
 */
export type HeaderFooterInput = {
  readonly [K in keyof HeaderFooter]?: HeaderFooter[K] | undefined;
};

/** Where a sheet's built-in names in the workbook are set. */
export interface SheetNameWriter {
  readonly sheetName: string;
  set(name: BuiltInName, value: string | undefined): void;
}

/** Where a sheet's built-in names in the workbook are read. */
export interface SheetNameReader {
  get(name: BuiltInName): string | undefined;
}

/** A sheet's built-in names in the workbook. */
export interface SheetNames extends SheetNameReader, SheetNameWriter {}

/** Excel's Normal margins, filled in when a sheet first gets `<pageMargins>`. */
export const DEFAULT_MARGINS: PageMargins = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
};

/** Excel's limit for each header or footer text. */
export const MAX_HEADER_FOOTER_LENGTH = 255;

const MARGIN_SIDES = [
  'left',
  'right',
  'top',
  'bottom',
  'header',
  'footer',
] as const;
const PRINT_OPTIONS = [
  'horizontalCentered',
  'verticalCentered',
  'headings',
  'gridLines',
] as const;
const PAGE_SETUP_FLAGS = ['blackAndWhite', 'draft'] as const;
const ENUMS = {
  orientation: ['portrait', 'landscape'],
  pageOrder: ['downThenOver', 'overThenDown'],
  cellComments: ['none', 'asDisplayed', 'atEnd'],
  errors: ['displayed', 'blank', 'dash', 'NA'],
} as const;
/**
 * What each number setting may be, as one or more bands of whole
 * numbers. Excel's own limits, from MS-OI29500 §2.1.638: 1 to 32767
 * copies, a resolution of at least one dot per inch (the top is the last
 * number `xsd:unsignedInt` holds, which is what ExcelJS writes for "no
 * resolution given"), and a first page in **two** bands — the file
 * counts a negative first page as the unsigned number that many below
 * 2^32, so -1 is `4294967295` and -32767 is `4294934531`.
 */
const INTEGERS = {
  paperSize: [[1, 255]],
  scale: [[10, 400]],
  fitToWidth: [[0, 32767]],
  fitToHeight: [[0, 32767]],
  firstPageNumber: [
    [1, 32767],
    [4294934531, 4294967295],
  ],
  copies: [[1, 32767]],
  horizontalDpi: [[1, 4294967295]],
  verticalDpi: [[1, 4294967295]],
} as const;

/**
 * Settings whose attribute is read as a number the schema spells
 * (`xsd:unsignedInt`). One written another way is one the file does not
 * say: the sheet reads as having nothing set there.
 */
const COUNTS = [
  'paperSize',
  'scale',
  'fitToWidth',
  'fitToHeight',
  'copies',
  'horizontalDpi',
  'verticalDpi',
] as const;

export function readPageSetup(
  part: WorksheetPart,
  names: SheetNameReader,
): PageSetup {
  const setup = readAttributes(part.section('pageSetup'));
  const options = readAttributes(part.section('printOptions'));
  const margins = readAttributes(part.section('pageMargins'));
  const fit = readSheetPrChild(part.section('sheetPr'), part.ns, 'pageSetUpPr');
  const result: Record<string, unknown> = {};
  for (const name of ['orientation', 'pageOrder', 'cellComments', 'errors']) {
    const value = setup.get(name);
    // `default` orientation is the printer's: no setting.
    if (value !== undefined && value !== 'default') result[name] = value;
  }
  for (const name of COUNTS) {
    const value = unsignedIntOf(setup.get(name));
    if (value !== undefined) result[name] = value;
  }
  // `usePrinterDefaults` is the one setting Excel has on by default, so
  // it is said only when the file turns it off.
  const printer = setup.get('usePrinterDefaults');
  if (printer !== undefined && !isTrue(printer))
    result.usePrinterDefaults = false;
  if (isTrue(fit.get('fitToPage'))) result.fitToPage = true;
  for (const name of PAGE_SETUP_FLAGS)
    if (isTrue(setup.get(name))) result[name] = true;
  if (isTrue(setup.get('useFirstPageNumber')))
    result.firstPageNumber = unsignedIntOf(setup.get('firstPageNumber')) ?? 1;
  for (const name of PRINT_OPTIONS)
    if (isTrue(options.get(name))) result[name] = true;
  // A sheet without `<pageMargins>` prints with Excel's Normal margins,
  // so those are what it has; the element is written only when a margin
  // is set, as the rest of the page setup is.
  const values: Record<string, number> = {};
  for (const side of MARGIN_SIDES)
    values[side] = Number(margins.get(side) ?? DEFAULT_MARGINS[side]);
  result.margins = values;
  const area = names.get('Print_Area');
  if (area !== undefined) result.printArea = localReferences(area).join(',');
  const titles = names.get('Print_Titles');
  if (titles !== undefined) {
    const value: { rows?: string; columns?: string } = {};
    for (const ref of localReferences(titles)) {
      // A deleted title (`#REF!`) is neither rows nor columns.
      if (ref.startsWith('#')) continue;
      if (/^\d/.test(ref)) value.rows = ref;
      else value.columns = ref;
    }
    result.printTitles = value;
  }
  return result as PageSetup;
}

export function writePageSetup(
  part: WorksheetPart,
  names: SheetNameWriter,
  input: PageSetupInput,
): void {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('page setup must be an object');
  const has = (name: keyof PageSetupInput) => Object.hasOwn(input, name);
  // Validate everything before changing anything.
  const setup = new Map<string, string | undefined>();
  for (const [name, values] of Object.entries(ENUMS) as [
    keyof typeof ENUMS,
    readonly string[],
  ][]) {
    if (!has(name)) continue;
    const value = input[name];
    if (value !== undefined && !values.includes(value))
      throw new XcellError(`${name} must be one of ${values.join(', ')}`);
    setup.set(name, value);
  }
  for (const [name, bands] of Object.entries(INTEGERS) as [
    keyof typeof INTEGERS,
    readonly (readonly [number, number])[],
  ][]) {
    if (!has(name)) continue;
    const value = input[name];
    if (
      value !== undefined &&
      (!Number.isInteger(value) ||
        !bands.some(([min, max]) => value >= min && value <= max))
    )
      throw new XcellError(
        `${name} must be an integer from ` +
          bands.map(([min, max]) => `${min} to ${max}`).join(', or from '),
      );
    if (name === 'firstPageNumber') {
      setup.set('firstPageNumber', value?.toString());
      setup.set('useFirstPageNumber', value === undefined ? undefined : '1');
    } else {
      setup.set(name, value?.toString());
    }
  }
  for (const name of PAGE_SETUP_FLAGS)
    if (has(name)) setup.set(name, flag(name, input[name]));
  // The one flag Excel has on: only `false` is something the file has to
  // say, and `true` is Excel's default, which is written by taking the
  // attribute off — as every other setting at its default is.
  if (has('usePrinterDefaults')) {
    const value = input.usePrinterDefaults;
    if (value !== undefined && typeof value !== 'boolean')
      throw new TypeError('usePrinterDefaults must be true or false');
    setup.set('usePrinterDefaults', value === false ? '0' : undefined);
  }
  const options = new Map<string, string | undefined>();
  for (const name of PRINT_OPTIONS)
    if (has(name)) options.set(name, flag(name, input[name]));
  const fitToPage = has('fitToPage')
    ? flag('fitToPage', input.fitToPage)
    : undefined;
  const margins = has('margins')
    ? input.margins && checkMargins(part, input.margins)
    : undefined;
  const area = has('printArea')
    ? input.printArea === undefined
      ? undefined
      : printAreaFormula(names.sheetName, input.printArea)
    : undefined;
  const titles = has('printTitles')
    ? printTitlesFormula(names.sheetName, input.printTitles)
    : undefined;

  if (has('fitToPage'))
    // `<sheetPr>` comes before the rows: a streamed sheet refuses it later.
    part.replaceSection(
      'sheetPr',
      writeSheetPrChild(
        part.section('sheetPr'),
        part.ns,
        'pageSetUpPr',
        new Map([['fitToPage', fitToPage]]),
      ),
    );
  if (setup.size > 0)
    part.replaceSection(
      'pageSetup',
      writeAttributes(part.section('pageSetup'), part.ns, 'pageSetup', setup),
    );
  if (options.size > 0)
    part.replaceSection(
      'printOptions',
      writeAttributes(
        part.section('printOptions'),
        part.ns,
        'printOptions',
        options,
      ),
    );
  if (has('margins'))
    part.replaceSection(
      'pageMargins',
      margins
        ? writeAttributes(
            part.section('pageMargins'),
            part.ns,
            'pageMargins',
            margins,
          )
        : '',
    );
  if (has('printArea')) names.set('Print_Area', area);
  if (has('printTitles')) names.set('Print_Titles', titles);
}

export function readHeaderFooter(part: WorksheetPart): HeaderFooter {
  const markup = part.section('headerFooter');
  const attributes = readAttributes(markup);
  const result: Record<string, unknown> = {};
  for (const [name, text] of readHeaderFooterTexts(markup, part.ns))
    result[name] = text;
  result.differentOddEven = isTrue(attributes.get('differentOddEven'));
  result.differentFirst = isTrue(attributes.get('differentFirst'));
  for (const name of ['scaleWithDoc', 'alignWithMargins']) {
    const value = attributes.get(name);
    result[name] = value === undefined || isTrue(value);
  }
  return result as HeaderFooter;
}

export function writeHeaderFooterInput(
  part: WorksheetPart,
  input: HeaderFooterInput,
): void {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('headers and footers must be an object');
  const has = (name: keyof HeaderFooterInput) => Object.hasOwn(input, name);
  const texts = new Map<HeaderFooterText, string | undefined>();
  for (const name of HEADER_FOOTER_TEXTS) {
    if (!has(name)) continue;
    const text = input[name];
    if (text !== undefined) {
      if (typeof text !== 'string')
        throw new TypeError(`${name} must be a string`);
      if (text.length > MAX_HEADER_FOOTER_LENGTH)
        throw new XcellError(
          `${name} allows ${MAX_HEADER_FOOTER_LENGTH} characters`,
        );
    }
    texts.set(name, text === '' ? undefined : text);
  }
  const attributes = new Map<string, string | undefined>();
  // Schema defaults: false for the first two, true for the others.
  for (const [name, byDefault] of [
    ['differentOddEven', false],
    ['differentFirst', false],
    ['scaleWithDoc', true],
    ['alignWithMargins', true],
  ] as const) {
    if (!has(name)) continue;
    const value = input[name];
    if (value !== undefined && typeof value !== 'boolean')
      throw new TypeError(`${name} must be true or false`);
    attributes.set(
      name,
      value === undefined || value === byDefault
        ? undefined
        : value
          ? '1'
          : '0',
    );
  }
  const turnOn = (
    name: 'differentOddEven' | 'differentFirst',
    kind: string,
  ) => {
    if (has(name)) return;
    if ([...texts].some(([text, value]) => text.startsWith(kind) && value))
      attributes.set(name, '1');
  };
  turnOn('differentOddEven', 'even');
  turnOn('differentFirst', 'first');
  part.replaceSection(
    'headerFooter',
    writeHeaderFooter(part.section('headerFooter'), part.ns, attributes, texts),
  );
}

function flag(name: string, value: unknown): string | undefined {
  if (value !== undefined && typeof value !== 'boolean')
    throw new TypeError(`${name} must be true or false`);
  return value ? '1' : undefined;
}

function checkMargins(
  part: WorksheetPart,
  input: Partial<PageMargins>,
): Map<string, string> {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('margins must be an object');
  const current = readAttributes(part.section('pageMargins'));
  const values = new Map<string, string>();
  for (const side of MARGIN_SIDES) {
    const value = input[side];
    if (value !== undefined) {
      if (
        typeof value !== 'number' ||
        !Number.isFinite(value) ||
        value < 0 ||
        value >= 49
      )
        throw new XcellError(
          `${side} margin must be from 0 to under 49 inches`,
        );
      values.set(side, String(value));
    } else {
      // Every side is required: keep the current value or Excel's default.
      values.set(side, current.get(side) ?? String(DEFAULT_MARGINS[side]));
    }
  }
  return values;
}

/** `Sheet!$A$1:$B$2`, or several areas joined by commas (`'A1:B2,D1:E2'`). */
function printAreaFormula(sheetName: string, area: string): string {
  if (typeof area !== 'string')
    throw new TypeError('the print area must be a string');
  const sheet = quoteSheetName(sheetName);
  return area
    .split(',')
    .map((part) => `${sheet}!${absoluteRange(rangeOf(part.trim()))}`)
    .join(',');
}

/** `Sheet!$A:$B,Sheet!$1:$2`, or `undefined` for no titles. */
function printTitlesFormula(
  sheetName: string,
  titles: PrintTitles | undefined,
): string | undefined {
  if (titles === undefined) return undefined;
  if (typeof titles !== 'object' || titles === null)
    throw new TypeError('print titles must be an object');
  const sheet = quoteSheetName(sheetName);
  const parts: string[] = [];
  if (titles.columns !== undefined) {
    const [first, last] = span(titles.columns, 'columns', (text) => {
      const col = columnIndex(text);
      return col !== undefined && col <= MAX_COLUMNS ? col : undefined;
    });
    parts.push(`${sheet}!$${columnName(first)}:$${columnName(last)}`);
  }
  if (titles.rows !== undefined) {
    const [first, last] = span(titles.rows, 'rows', (text) => {
      const row = /^[1-9]\d*$/.test(text) ? Number(text) : undefined;
      return row !== undefined && row <= MAX_ROWS ? row : undefined;
    });
    parts.push(`${sheet}!$${first}:$${last}`);
  }
  return parts.length > 0 ? parts.join(',') : undefined;
}

/** `'2:3'` or `'2'` as an ordered pair, parsed with `parse`. */
function span(
  text: string,
  what: string,
  parse: (part: string) => number | undefined,
): [number, number] {
  const parts = typeof text === 'string' ? text.split(':') : [];
  const values = parts.map((p) => parse(p.replace(/^\$/, '')));
  if (
    parts.length < 1 ||
    parts.length > 2 ||
    values.some((v) => v === undefined)
  )
    throw new XcellError(`invalid print title ${what}: ${String(text)}`);
  const [first, last = first] = values as number[];
  return first! <= last! ? [first!, last!] : [last!, first!];
}

/**
 * The references of a built-in name's formula without sheet names or `$`:
 * `'My Sheet'!$A$1:$B$2,'My Sheet'!$1:$1` → `['A1:B2', '1:1']`.
 */
export function localReferences(formula: string): string[] {
  const refs: string[] = [];
  let current = '';
  let quoted = false;
  for (const ch of formula) {
    if (ch === "'") quoted = !quoted;
    if (ch === ',' && !quoted) {
      refs.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  refs.push(current);
  // The sheet prefix ends at the first `!` after any quoted name (`#REF!`
  // has one of its own).
  return refs.map((ref) => {
    const quotedEnd = ref.startsWith("'") ? ref.lastIndexOf("'!") + 1 : -1;
    const bang = ref.indexOf('!', Math.max(quotedEnd, 0));
    return ref.slice(bang + 1).replace(/\$/g, '');
  });
}
