import type {
  Worksheet as CoreWorksheet,
  PageMargins,
  PageSetup,
  PageSetupInput,
  PrintTitles,
} from '@xcelljs/core';

import { XcellError } from '@xcelljs/core';

import { definePending } from './pending';

/** How ExcelJS spells "no comments printed" in its own model. */
const NO_COMMENTS = 'None';

/**
 * What ExcelJS puts in `horizontalDpi`/`verticalDpi` for "no resolution
 * given": the last number `xsd:unsignedInt` holds, which is -1 read
 * unsigned. It writes it into every sheet it saves.
 */
const NO_DPI = 4_294_967_295;

/** Excel's own margins, which a whole-setup assignment goes back to. */
const DEFAULT_MARGINS: PageMargins = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
};

const SIDES = [
  'left',
  'right',
  'top',
  'bottom',
  'header',
  'footer',
] as const satisfies readonly (keyof PageMargins)[];

interface Accessors {
  get(): unknown;
  set(value: never): void;
}

/**
 * Puts the fields on the handle itself rather than on its prototype, so
 * that `{...ws.pageSetup}` and `Object.keys` see them — ExcelJS hands over
 * a plain object, and code reads it like one.
 */
function expose(target: object, fields: Record<string, Accessors>): void {
  for (const [name, accessors] of Object.entries(fields))
    Object.defineProperty(target, name, {
      ...accessors,
      enumerable: true,
      configurable: true,
    });
}

/** The margins, as ExcelJS has them: inches, and writable one by one. */
export class Margins {
  declare left: number;
  declare right: number;
  declare top: number;
  declare bottom: number;
  declare header: number;
  declare footer: number;

  /** @internal */
  constructor(core: CoreWorksheet, settled: () => void) {
    const fields: Record<string, Accessors> = {};
    for (const side of SIDES)
      fields[side] = {
        // The core always says what the sheet prints with, whether or
        // not the file holds `<pageMargins>`.
        get: () => core.pageSetup.margins![side],
        set: (value: number) => {
          settled();
          core.setPageSetup({ margins: { [side]: value } });
        },
      };
    expose(this, fields);
  }
}

/**
 * How a sheet prints, with the names ExcelJS uses. It holds nothing of its
 * own: every read and write goes to the sheet, so
 * `ws.pageSetup.margins.left = 0.5` reaches the file as it does in ExcelJS.
 */
export class CompatPageSetup {
  /** Kept off the handle's own fields, so a spread of it is ExcelJS's. */
  declare private readonly core: CoreWorksheet;

  /** Reads as the live margins; see {@link PageSetupHandle}. */
  declare margins: Margins;
  declare orientation: 'portrait' | 'landscape' | undefined;
  declare paperSize: number | undefined;
  declare scale: number | undefined;
  declare fitToPage: boolean | undefined;
  declare fitToWidth: number | undefined;
  declare fitToHeight: number | undefined;
  declare pageOrder: 'downThenOver' | 'overThenDown' | undefined;
  declare blackAndWhite: boolean | undefined;
  declare draft: boolean | undefined;
  declare firstPageNumber: number | undefined;
  declare useFirstPageNumber: boolean | undefined;
  declare copies: number | undefined;
  declare horizontalDpi: number | undefined;
  declare verticalDpi: number | undefined;
  declare usePrinterDefaults: boolean | undefined;
  declare cellComments: 'None' | 'asDisplayed' | 'atEnd' | undefined;
  declare errors: 'displayed' | 'blank' | 'dash' | 'NA' | undefined;
  declare horizontalCentered: boolean | undefined;
  declare verticalCentered: boolean | undefined;
  declare showRowColHeaders: boolean | undefined;
  declare showGridLines: boolean | undefined;
  declare printArea: string | undefined;
  declare printTitlesRow: string | undefined;
  declare printTitlesColumn: string | undefined;

  /**
   * @internal Refuses what a sheet already written would not carry; a
   * streamed sheet writes its page setup when it is committed.
   */
  declare private readonly settled: () => void;

  /** @internal */
  constructor(core: CoreWorksheet, settled: () => void) {
    Object.defineProperty(this, 'core', { value: core });
    Object.defineProperty(this, 'settled', { value: settled });
    const margins = new Margins(core, settled);
    const read = (): PageSetup => core.pageSetup;
    const write = (changes: PageSetupInput): void => {
      settled();
      core.setPageSetup(changes);
    };
    const plain = <K extends keyof PageSetup>(
      name: K,
      fallback?: PageSetup[K],
    ): Accessors => ({
      get: () => read()[name] ?? fallback,
      set: (value: never) => write({ [name]: value }),
    });
    expose(this, {
      margins: {
        get: () => margins,
        set: (given: Partial<PageMargins>) => write({ margins: sides(given) }),
      },
      orientation: plain('orientation', 'portrait'),
      paperSize: plain('paperSize'),
      scale: plain('scale', 100),
      fitToPage: plain('fitToPage', false),
      fitToWidth: plain('fitToWidth', 1),
      fitToHeight: plain('fitToHeight', 1),
      pageOrder: plain('pageOrder', 'downThenOver'),
      blackAndWhite: plain('blackAndWhite', false),
      draft: plain('draft', false),
      firstPageNumber: plain('firstPageNumber'),
      copies: plain('copies', 1),
      // ExcelJS writes the last `unsignedInt` for "no resolution given",
      // and so says that where the file gives none.
      horizontalDpi: plain('horizontalDpi', NO_DPI),
      verticalDpi: plain('verticalDpi', NO_DPI),
      // The core says this one only where the file turns it off; left
      // off, the file means Excel's own default, which is on.
      usePrinterDefaults: {
        get: () => read().usePrinterDefaults ?? true,
        set: (value: boolean | undefined) =>
          write({ usePrinterDefaults: value }),
      },
      // The file holds a flag and a number; the core folds them into the
      // number alone, so the flag is what having one says.
      useFirstPageNumber: {
        get: () => read().firstPageNumber !== undefined,
        set: (value: boolean | undefined) =>
          write({
            firstPageNumber: told('useFirstPageNumber', value)
              ? (read().firstPageNumber ?? FIRST_PAGE)
              : undefined,
          }),
      },
      errors: plain('errors', 'displayed'),
      horizontalCentered: plain('horizontalCentered', false),
      verticalCentered: plain('verticalCentered', false),
      // ExcelJS calls the printed row numbers and column letters these.
      showRowColHeaders: plain('headings', false),
      showGridLines: plain('gridLines', false),
      // ExcelJS spells "none" with a capital N in its own model.
      cellComments: {
        get: () => {
          const comments = read().cellComments;
          return comments === undefined || comments === 'none'
            ? NO_COMMENTS
            : comments;
        },
        set: (value: 'None' | 'asDisplayed' | 'atEnd' | undefined) =>
          write({
            cellComments:
              value === undefined ? undefined : toCoreComments(value),
          }),
      },
      // ExcelJS joins several printed areas with `&&`; the file uses commas.
      printArea: {
        get: () => {
          const area = read().printArea;
          return area === undefined ? undefined : area.split(',').join('&&');
        },
        set: (value: string | undefined) =>
          write({
            printArea: value === undefined ? undefined : toCoreArea(value),
          }),
      },
      printTitlesRow: {
        get: () => read().printTitles?.rows,
        set: (value: string | undefined) =>
          write({ printTitles: this.titles('rows', value) }),
      },
      printTitlesColumn: {
        get: () => read().printTitles?.columns,
        set: (value: string | undefined) =>
          write({ printTitles: this.titles('columns', value) }),
      },
    });
  }

  /** The titles with one side changed; both gone is no titles at all. */
  private titles(
    side: 'rows' | 'columns',
    value: string | undefined,
  ): PrintTitles | undefined {
    const other = side === 'rows' ? 'columns' : 'rows';
    const kept = this.core.pageSetup.printTitles?.[other];
    if (value === undefined && kept === undefined) return undefined;
    return {
      ...(value === undefined ? {} : { [side]: value }),
      ...(kept === undefined ? {} : { [other]: kept }),
    };
  }

  /** @internal Replaces the whole of it; what is left out goes to default. */
  replace(setup: PageSetupLike | null | undefined): void {
    const given = plain(setup, PAGE_SETUP_KEYS, 'a page setup');
    // Said and checked, but never passed on: see `usePrinterDefaults`
    // below. A value that is no flag is refused here as it is for the
    // field of its own.
    told('usePrinterDefaults', given.usePrinterDefaults);
    this.settled();
    this.core.setPageSetup({
      orientation: given.orientation,
      paperSize: given.paperSize,
      scale: given.scale,
      fitToPage: given.fitToPage,
      fitToWidth: given.fitToWidth,
      fitToHeight: given.fitToHeight,
      pageOrder: given.pageOrder,
      blackAndWhite: given.blackAndWhite,
      draft: given.draft,
      // The flag decides, as it does in the file: off takes the number
      // away, and on with no number starts at the first page.
      firstPageNumber: whichPage(
        told('useFirstPageNumber', given.useFirstPageNumber),
        given.firstPageNumber,
      ),
      copies: given.copies,
      horizontalDpi: given.horizontalDpi,
      verticalDpi: given.verticalDpi,
      // `false` here is what ExcelJS puts in the object it hands over
      // for a file that leaves the attribute out — it writes the
      // attribute only where `true` was set —
      // and it never means it: writing `usePrinterDefaults="0"` from a
      // copied setup would turn off something the source file never did.
      // Only the field of its own (`ws.pageSetup.usePrinterDefaults`)
      // can turn it off.
      // `usePrinterDefaults` is not here on purpose. ExcelJS reads a
      // file that leaves the attribute out as `false` and never means
      // it (it writes the attribute only where `true` was set), so
      // taking that from the object it hands over would turn off what
      // the source file never did; and
      // putting it back to Excel's default would throw away an
      // `usePrinterDefaults="0"` the sheet already holds. A whole
      // assignment leaves it exactly as it was — only the field of its
      // own (`ws.pageSetup.usePrinterDefaults`) moves it.
      cellComments:
        given.cellComments === undefined
          ? undefined
          : toCoreComments(given.cellComments),
      errors: given.errors,
      horizontalCentered: given.horizontalCentered,
      verticalCentered: given.verticalCentered,
      headings: given.showRowColHeaders,
      gridLines: given.showGridLines,
      margins: { ...DEFAULT_MARGINS, ...sides(given.margins) },
      printArea:
        given.printArea === undefined ? undefined : toCoreArea(given.printArea),
      printTitles:
        given.printTitlesRow === undefined &&
        given.printTitlesColumn === undefined
          ? undefined
          : {
              ...(given.printTitlesRow === undefined
                ? {}
                : { rows: given.printTitlesRow }),
              ...(given.printTitlesColumn === undefined
                ? {}
                : { columns: given.printTitlesColumn }),
            },
    });
  }
}

/**
 * `ws.pageSetup` as code sees it. The class is the same object; this says
 * what assigning each field takes, which is not always what reading it
 * gives — `margins` reads as all six sides and takes any of them, as the
 * ExcelJS README writes it.
 */
export interface PageSetupHandle {
  get margins(): Margins;
  set margins(sides: Partial<PageMargins>);
  orientation: 'portrait' | 'landscape' | undefined;
  paperSize: number | undefined;
  scale: number | undefined;
  fitToPage: boolean | undefined;
  fitToWidth: number | undefined;
  fitToHeight: number | undefined;
  pageOrder: 'downThenOver' | 'overThenDown' | undefined;
  blackAndWhite: boolean | undefined;
  draft: boolean | undefined;
  firstPageNumber: number | undefined;
  useFirstPageNumber: boolean | undefined;
  copies: number | undefined;
  horizontalDpi: number | undefined;
  verticalDpi: number | undefined;
  usePrinterDefaults: boolean | undefined;
  cellComments: 'None' | 'asDisplayed' | 'atEnd' | undefined;
  errors: 'displayed' | 'blank' | 'dash' | 'NA' | undefined;
  horizontalCentered: boolean | undefined;
  verticalCentered: boolean | undefined;
  showRowColHeaders: boolean | undefined;
  showGridLines: boolean | undefined;
  printArea: string | undefined;
  printTitlesRow: string | undefined;
  printTitlesColumn: string | undefined;
}

/** What a page setup looks like when it is given, rather than read. */
export interface PageSetupLike {
  margins?: Partial<PageMargins> | null | undefined;
  orientation?: 'portrait' | 'landscape' | null | undefined;
  paperSize?: number | null | undefined;
  scale?: number | null | undefined;
  fitToPage?: boolean | null | undefined;
  fitToWidth?: number | null | undefined;
  fitToHeight?: number | null | undefined;
  pageOrder?: 'downThenOver' | 'overThenDown' | null | undefined;
  blackAndWhite?: boolean | null | undefined;
  draft?: boolean | null | undefined;
  firstPageNumber?: number | null | undefined;
  useFirstPageNumber?: boolean | null | undefined;
  copies?: number | null | undefined;
  horizontalDpi?: number | null | undefined;
  verticalDpi?: number | null | undefined;
  usePrinterDefaults?: boolean | null | undefined;
  cellComments?: 'None' | 'asDisplayed' | 'atEnd' | null | undefined;
  errors?: 'displayed' | 'blank' | 'dash' | 'NA' | null | undefined;
  horizontalCentered?: boolean | null | undefined;
  verticalCentered?: boolean | null | undefined;
  showRowColHeaders?: boolean | null | undefined;
  showGridLines?: boolean | null | undefined;
  printArea?: string | null | undefined;
  printTitlesRow?: string | null | undefined;
  printTitlesColumn?: string | null | undefined;
}

/** The same for headers and footers: what a read gives can be written. */
export interface HeaderFooterLike {
  oddHeader?: string | null | undefined;
  oddFooter?: string | null | undefined;
  evenHeader?: string | null | undefined;
  evenFooter?: string | null | undefined;
  firstHeader?: string | null | undefined;
  firstFooter?: string | null | undefined;
  differentOddEven?: boolean | null | undefined;
  differentFirst?: boolean | null | undefined;
}

/** What a whole-set assignment may hold, and what each key means. */
const PAGE_SETUP_KEYS = [
  'margins',
  'orientation',
  'paperSize',
  'scale',
  'fitToPage',
  'fitToWidth',
  'fitToHeight',
  'pageOrder',
  'blackAndWhite',
  'draft',
  'firstPageNumber',
  'useFirstPageNumber',
  'copies',
  'horizontalDpi',
  'verticalDpi',
  'usePrinterDefaults',
  'cellComments',
  'errors',
  'horizontalCentered',
  'verticalCentered',
  'showRowColHeaders',
  'showGridLines',
  'printArea',
  'printTitlesRow',
  'printTitlesColumn',
];

const HEADER_FOOTER_KEYS = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
  'differentOddEven',
  'differentFirst',
];

/**
 * What ExcelJS puts in its own object for the settings compat does not
 * carry. Handing that object straight to another sheet is how printing
 * gets copied, so those values are let through: they say nothing. Any
 * other value is refused rather than dropped.
 */
const UNSET: Record<string, unknown> = {
  rowBreaks: null,
  colBreaks: null,
  scaleWithDoc: true,
  alignWithMargins: true,
};

/** The page a sheet numbers from when it says to but not which. */
const FIRST_PAGE = 1;

/** A flag as it was given, refusing anything that is not one. */
function told(name: string, value: unknown): boolean | undefined {
  if (value !== undefined && typeof value !== 'boolean')
    throw new TypeError(`${name} must be true or false`);
  return value;
}

/** The page a whole setup numbers from, given its flag and its number. */
function whichPage(
  on: boolean | undefined,
  number: number | undefined,
): number | undefined {
  if (on === undefined) return number;
  return on ? (number ?? FIRST_PAGE) : undefined;
}

/** Every side a margin may be given for; a name that is none is refused. */
function sides(
  margins: Partial<PageMargins> | undefined,
): Partial<PageMargins> {
  for (const key of Object.keys(margins ?? {}))
    if (!(SIDES as readonly string[]).includes(key))
      throw new XcellError(
        `a page margin is one of ${SIDES.join(', ')}, not \`${key}\``,
      );
  return margins ?? {};
}

/**
 * The settings as plain fields: `null` means "not given", as it does in
 * the object ExcelJS hands over, and a key neither side carries is
 * refused rather than dropped unless it holds what ExcelJS puts there for
 * "nothing set".
 */
type Given<T> = { [K in keyof T]?: Exclude<T[K], null> };

function plain<T extends object>(
  given: T | null | undefined,
  keys: readonly string[],
  what: string,
): Given<T> {
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(given ?? {})) {
    if (value === null || value === undefined) continue;
    if (!keys.includes(key)) {
      if (key in UNSET && UNSET[key] === value) continue;
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in ${what} yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
    }
    out[key] = value;
  }
  return out as Given<T>;
}

function toCoreComments(
  value: 'None' | 'asDisplayed' | 'atEnd',
): 'none' | 'asDisplayed' | 'atEnd' {
  return value === NO_COMMENTS ? 'none' : value;
}

/** ExcelJS separates several print areas with `&&`; the file uses commas. */
function toCoreArea(area: string): string {
  return area.split('&&').join(',');
}

const TEXTS = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
] as const;

const FLAGS = ['differentOddEven', 'differentFirst'] as const;

/** The headers and footers, as ExcelJS has them: writable one by one. */
export class CompatHeaderFooter {
  declare private readonly core: CoreWorksheet;

  declare oddHeader: string | null | undefined;
  declare oddFooter: string | null | undefined;
  declare evenHeader: string | null | undefined;
  declare evenFooter: string | null | undefined;
  declare firstHeader: string | null | undefined;
  declare firstFooter: string | null | undefined;
  declare differentOddEven: boolean | undefined;
  declare differentFirst: boolean | undefined;

  /** @internal */
  constructor(core: CoreWorksheet) {
    Object.defineProperty(this, 'core', { value: core });
    const fields: Record<string, Accessors> = {};
    for (const name of TEXTS)
      fields[name] = {
        // ExcelJS reads a text it was never given as `null`.
        get: () => core.headerFooter[name] ?? null,
        set: (value: string | null | undefined) =>
          core.setHeaderFooter({ [name]: value ?? undefined }),
      };
    for (const name of FLAGS)
      fields[name] = {
        // The core always says whether the flag is on.
        get: () => core.headerFooter[name]!,
        set: (value: boolean | undefined) =>
          core.setHeaderFooter({ [name]: value }),
      };
    expose(this, fields);
  }

  /** @internal Replaces the whole of it; what is left out goes to default. */
  replace(given: HeaderFooterLike | null | undefined): void {
    const headerFooter = plain(given, HEADER_FOOTER_KEYS, 'a header or footer');
    // Every text is named, so the ones left out go back to nothing. A
    // flag is named only when it was given, or when no text asks for it:
    // naming it as nothing tells the core to leave it off, and a
    // first-page header nobody ever sees is what ExcelJS writes.
    const first = headerFooter.firstHeader ?? headerFooter.firstFooter;
    const even = headerFooter.evenHeader ?? headerFooter.evenFooter;
    this.core.setHeaderFooter({
      oddHeader: headerFooter.oddHeader,
      oddFooter: headerFooter.oddFooter,
      evenHeader: headerFooter.evenHeader,
      evenFooter: headerFooter.evenFooter,
      firstHeader: headerFooter.firstHeader,
      firstFooter: headerFooter.firstFooter,
      ...(headerFooter.differentOddEven !== undefined
        ? { differentOddEven: headerFooter.differentOddEven }
        : even === undefined
          ? { differentOddEven: undefined }
          : {}),
      ...(headerFooter.differentFirst !== undefined
        ? { differentFirst: headerFooter.differentFirst }
        : first === undefined
          ? { differentFirst: undefined }
          : {}),
    });
  }
}

/**
 * ExcelJS members of a page setup that compat does not carry. These two
 * are ExcelJS's own model and nothing else: it never writes a `<brk>` from
 * them and never fills them when it loads a file (4.4.0, measured
 * 2026-12-06), so taking a value here would be dropping it. The breaks a
 * sheet really has are `ws.rowBreaks`.
 */
export const PENDING_PAGE_SETUP = ['rowBreaks', 'colBreaks'] as const;

definePending(CompatPageSetup.prototype, PENDING_PAGE_SETUP);
