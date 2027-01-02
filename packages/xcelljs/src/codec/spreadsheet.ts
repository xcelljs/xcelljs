import type { CellRange } from '../model/address';
import type { Relationship } from '../opc';
import type { WriteOptions } from '../validate/rules';
import type { SheetEntry, SheetState } from './workbook';
import type { SheetContext } from './worksheet';

import { MAX_COLUMNS, MAX_ROWS, columnName } from '../model/address';
import {
  type AxisEdit,
  type BlockMove,
  type ShiftScope,
  axisNoun,
  moveBlockFormula,
  shiftFormula,
} from '../model/shift';
import {
  OpcPackage,
  REL,
  isRelationshipsPart,
  isType,
  partKey,
  relationshipsPartFor,
  relativeTarget,
  resolveTarget,
  sourceOfRelationshipsPart,
} from '../opc';
import { pushAll } from '../util/arrays';
import { utf8Encode } from '../util/bytes';
import { SpreadsheetError, WriteError } from '../util/errors';
import { repair } from '../validate/repair';
import { findingsIn, lookOver } from '../validate/validate';
import {
  CHART_CONTENT_TYPE,
  CHART_RELATIONSHIP,
  copiedChartText,
  drawsPivotOf,
  shiftChartText,
} from './chart';
import { COMMENTS_RELATIONSHIP } from './comments';
import {
  CTRLPROP_CONTENT_TYPE,
  CTRLPROP_RELATIONSHIP,
  type ControlSource,
  controlPropertiesRefusal,
  controlPropertiesWith,
} from './controls';
import {
  type ChartSource,
  DRAWING_CONTENT_TYPE,
  DRAWING_RELATIONSHIP,
  type DrawingContext,
  type DrawingCopy,
  type DrawingSource,
  IMAGE_RELATIONSHIP,
} from './drawing';
import { HYPERLINK_RELATIONSHIP } from './hyperlinks';
import { METADATA_CONTENT_TYPE, MetadataPart } from './metadata';
import { type Mentions, readMentions, withoutNumber } from './names';
import {
  type NoteContext,
  type NoteCopy,
  type NoteSources,
  type PartSource,
  THREADED_COMMENT_RELATIONSHIP,
} from './notes';
import {
  PIVOT_CACHE_CONTENT_TYPE,
  PIVOT_CACHE_RELATIONSHIP,
  PIVOT_TABLE_CONTENT_TYPE,
  PIVOT_TABLE_RELATIONSHIP,
  copiedPivotTableText,
  pivotOn,
  shiftPivotCacheText,
  shiftPivotTableText,
} from './pivot';
import {
  CORE_PROPERTIES_CONTENT_TYPE,
  CORE_PROPERTIES_RELATIONSHIP,
  CORE_PROPERTY_NAMES,
  CorePropertiesPart,
  type DocumentProperties,
  EXTENDED_PROPERTIES_CONTENT_TYPE,
  EXTENDED_PROPERTIES_RELATIONSHIP,
  EXTENDED_PROPERTY_NAMES,
  ExtendedPropertiesPart,
  type PropertiesPatch,
  toldProperties,
} from './properties';
import { SharedStringsPart } from './shared-strings';
import {
  copiedSheetText,
  copyName,
  copyRefusal,
  dropSheetReferences,
  mentionsSheet,
  renameSheetReferences,
  sheetSpans,
} from './sheet-copy';
import { unpickedViews } from './sheet-views';
import { StylesPart } from './styles';
import {
  MAX_TABLE_NAME_LENGTH,
  TABLE_CONTENT_TYPE,
  TABLE_RELATIONSHIP,
  type TableModel,
  type TableSource,
  dropColumnReferences,
  mentionsTable,
  renameColumnReferences,
  renameTableReferences,
  whyColumnNamesAreWrong,
  whyExcelNameIsWrong,
} from './tables';
import { VML_CONTENT_TYPE, VML_RELATIONSHIP, vmlBlocks } from './vml';
import {
  type NamePlan,
  WorkbookPart,
  checkSheetState,
  quoteSheetName,
} from './workbook';
import { WorksheetPart } from './worksheet';

export const CONTENT_TYPE = {
  workbook:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  worksheet:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  styles:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sharedStrings:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
};

/** The workbook-level parts of a package, read without decoding any sheet. */
export interface WorkbookParts {
  readonly workbookName: string;
  readonly workbook: WorkbookPart;
  readonly relationships: readonly Relationship[];
  readonly styles: StylesPart;
  readonly stylesName: string | undefined;
  readonly sharedStrings: SharedStringsPart | undefined;
  readonly sharedStringsName: string | undefined;
  /** The cell metadata part (dynamic array formulas), if the workbook has one. */
  readonly metadata: MetadataPart | undefined;
  readonly metadataName: string | undefined;
  /** What sheet cells refer to: shared strings, styles, date system, dynamic arrays. */
  readonly context: SheetContext;
  readonly sheets: readonly {
    readonly entry: SheetEntry;
    readonly partName: string;
    /** False for chartsheets and dialog sheets, which have no cells. */
    readonly isWorksheet: boolean;
  }[];
}

/**
 * Finds and reads the workbook, styles and shared strings, and locates every
 * sheet without decoding it. The in-memory document decodes the sheets next;
 * the streaming reader decodes one at a time as its rows are read.
 */
export async function openWorkbookParts(
  pkg: OpcPackage,
  /** For a reader that never writes: tables keep less (see SharedStringsPart.parse). */
  options: { readonly readOnly?: boolean } = {},
): Promise<WorkbookParts> {
  const root = (await pkg.relationships('/')).find((r) =>
    isType(r, 'officeDocument'),
  );
  const workbookName = root && pkg.targetOf('/', root);
  if (!workbookName || !pkg.has(workbookName))
    throw new SpreadsheetError(
      'package has no workbook (officeDocument relationship)',
    );
  const workbook = WorkbookPart.parse(await pkg.readText(workbookName));
  const relationships = await pkg.relationships(workbookName);
  const target = (name: string) => {
    const relationship = relationships.find((r) => isType(r, name));
    const part = relationship && pkg.targetOf(workbookName, relationship);
    return part && pkg.has(part) ? part : undefined;
  };

  const stylesName = target('styles');
  const styles = stylesName
    ? StylesPart.parse(await pkg.readText(stylesName))
    : StylesPart.create();
  const sharedStringsName = target('sharedStrings');
  const sharedStrings = sharedStringsName
    ? SharedStringsPart.parse(await pkg.readText(sharedStringsName), options)
    : undefined;

  const metadataName = target('sheetMetadata');
  const metadata = metadataName
    ? MetadataPart.parse(await pkg.readText(metadataName))
    : undefined;

  const sheets = workbook.sheets.map((entry) => {
    const relationship = relationships.find(
      (r) => r.id === entry.relationshipId,
    );
    const partName = relationship && pkg.targetOf(workbookName, relationship);
    if (!relationship || !partName || !pkg.has(partName)) {
      throw new SpreadsheetError(
        `sheet "${entry.name}" points to a missing part`,
      );
    }
    return { entry, partName, isWorksheet: isType(relationship, 'worksheet') };
  });
  return {
    workbookName,
    workbook,
    relationships,
    styles,
    stylesName,
    sharedStrings,
    sharedStringsName,
    metadata,
    metadataName,
    context: {
      sharedStrings,
      styles,
      dateSystem: workbook.dateSystem,
      ...(metadata ? { dynamicArrays: metadata.dynamicCells() } : {}),
    },
    sheets,
  };
}

export interface SheetHandle {
  readonly entry: SheetEntry;
  /** Part name of the sheet, e.g. `/xl/worksheets/sheet1.xml`. */
  readonly partName: string;
  /** Undefined for chartsheets and dialog sheets, which are preserved but not decoded. */
  readonly worksheet: WorksheetPart | undefined;
}

/**
 * How many cells a workbook read whole may hold: a full sheet sixteen
 * columns wide. A cell takes 110 to 220 bytes (Node 24, 2026-12-23), so
 * this many is about 2 GB of numbers or 3.5 GB of formulas, which is
 * near all that Node gives a process unasked.
 */
export const DEFAULT_MAX_CELLS = 16 * MAX_ROWS;

/** How much of a workbook's sheets is held, at most (see `ReadLimits`). */
export interface SheetLimits {
  readonly maxCells: number;
  readonly maxRows: number;
  readonly maxRowCells: number;
}

/**
 * The spreadsheet layer over an OPC package: finds the workbook, styles,
 * shared strings and worksheets, decodes them, and writes back only what
 * changed. Everything else in the package stays a raw copy.
 */
export class SpreadsheetDocument {
  private constructor(
    readonly pkg: OpcPackage,
    readonly workbookName: string,
    readonly workbook: WorkbookPart,
    readonly styles: StylesPart,
    private stylesName: string | undefined,
    readonly sharedStrings: SharedStringsPart | undefined,
    private sharedStringsName: string | undefined,
    readonly sheets: SheetHandle[],
    /** The workbook part's relationships, edited in memory and written on commit. */
    private readonly workbookRelationships: Relationship[],
    /** Set for a new document: package relationships still to be written. */
    private pendingRootRelationships: Relationship[] | undefined,
  ) {
    this.sheetsRead = sheets
      .filter((sheet) => sheet.worksheet !== undefined)
      .map((sheet) => sheet.entry.name);
  }

  /**
   * The worksheets the file came with, by the names it gave them: what
   * `docProps/app.xml` would have listed, which says which group of its
   * list is the sheets' (see `ExtendedPropertiesPart.setSheetTitles`).
   */
  private readonly sheetsRead: readonly string[];

  private relationshipsChanged = false;
  /** The cell metadata part and its name, read or created for a dynamic array formula. */
  private metadata: MetadataPart | undefined;
  private metadataName: string | undefined;
  /** The document properties part (`docProps/core.xml`), read or made. */
  private coreProperties: CorePropertiesPart | undefined;
  private corePropertiesName: string | undefined;
  /** The extended properties part (`docProps/app.xml`), read or made. */
  private extendedProperties: ExtendedPropertiesPart | undefined;
  private extendedPropertiesName: string | undefined;
  /**
   * Text of pivot and other parts reading cells, lower-cased, to find
   * references to a sheet, which they cannot follow (charts can, and are
   * held in {@link charts} instead).
   */
  private structureParts: Mentions[] = [];
  /**
   * Every chart part of the package by part key (a part name is read
   * however it is written, so a relationship may name one in another
   * case), with its text as it reads now: the one place a chart's text is taken from, so that an edit moving
   * its references and a copy of its sheet see the same thing. `mentions`
   * is what it says, to look at only the charts an edit can reach, and
   * `changed` is set once a structure edit has moved its references, which
   * writes the part on commit.
   */
  private readonly charts = new Map<
    string,
    { partName: string; text: string; mentions: Mentions; changed: boolean }
  >();
  /**
   * Every pivot cache definition of the package by part key, with its text
   * as it reads now: the range it takes its data from follows an edit of
   * the cells it reads (see {@link shiftPivotCacheText}).
   */
  private readonly pivotCaches = new Map<
    string,
    { partName: string; text: string; mentions: Mentions; changed: boolean }
  >();
  /**
   * Every pivot table part by part key, with the part name of the sheet it
   * is on: where it sits there follows an edit of that sheet (see
   * {@link shiftPivotTableText}).
   */
  private readonly pivotTables = new Map<
    string,
    {
      partName: string;
      text: string;
      sheet: string;
      /** Its own relationships (the cache it reads), for a copy of its sheet. */
      relationships: readonly Relationship[];
      changed: boolean;
    }
  >();
  /** Parts a sheet copy takes byte for byte (new name to source), written on commit. */
  private readonly copiedParts = new Map<string, string>();
  /** Parts a sheet copy takes with references of its own, written on commit. */
  private readonly copiedTexts: {
    partName: string;
    text: string;
    contentType: string;
    relationships: Relationship[];
  }[] = [];
  /** The form control parts of each sheet, by sheet part name. */
  private readonly controlSources = new Map<string, ControlSource[]>();
  /** Form control parts whose formulas an edit moved, to write on commit. */
  private readonly changedControls = new Map<string, string>();
  /** The next number to try in each series of new part names (see {@link freePartName}). */
  private readonly partSeries = new Map<string, number>();
  /** Shape-id blocks the package's VML drawings use (see {@link vmlBlocks}). */
  private readonly shapeBlocks = new Set<number>();

  static async open(
    pkg: OpcPackage,
    limits: Partial<SheetLimits> = {},
  ): Promise<SpreadsheetDocument> {
    const maxCells = limits.maxCells ?? DEFAULT_MAX_CELLS;
    const { maxRows = MAX_ROWS, maxRowCells = MAX_COLUMNS } = limits;
    const parts = await openWorkbookParts(pkg);
    let cells = 0;
    const context = {
      ...parts.context,
      keeping: (more: number, inRow: number, rows: number) => {
        cells += more;
        // Said this way round so that a limit that is no number stops it.
        if (!(rows <= maxRows))
          throw new SpreadsheetError(
            `a sheet holds more than ${maxRows} rows; ` +
              'read it with WorkbookReader, or raise limits.maxRows',
          );
        if (!(inRow <= maxRowCells))
          throw new SpreadsheetError(
            `a row holds more than ${maxRowCells} cells; ` +
              'read it with WorkbookReader, or raise limits.maxRowCells',
          );
        if (!(cells <= maxCells))
          throw new SpreadsheetError(
            `the workbook holds more than ${maxCells} cells; ` +
              'read it with WorkbookReader, or raise limits.maxCells',
          );
      },
    };
    const sheets: SheetHandle[] = [];
    const controls = new Map<string, ControlSource[]>();
    /** The sheet each pivot table part is on and its own relationships, by part key. */
    const pivotHosts = new Map<
      string,
      { sheet: string; relationships: readonly Relationship[] }
    >();
    for (const sheet of parts.sheets) {
      const relationships = sheet.isWorksheet
        ? await pkg.relationships(sheet.partName)
        : [];
      const worksheet = sheet.isWorksheet
        ? WorksheetPart.parse(
            await pkg.readText(sheet.partName),
            context,
            relationships,
            await readTableSources(pkg, sheet.partName, relationships),
            await readNoteSources(pkg, sheet.partName, relationships),
            await readDrawingSources(pkg, sheet.partName, relationships),
          )
        : undefined;
      sheets.push({ entry: sheet.entry, partName: sheet.partName, worksheet });
      controls.set(
        sheet.partName,
        await readControlSources(pkg, sheet.partName, relationships),
      );
      for (const relationship of relationships) {
        if (relationship.type !== PIVOT_TABLE_RELATIONSHIP) continue;
        const target = pkg.targetOf(sheet.partName, relationship);
        if (target)
          pivotHosts.set(partKey(target), {
            sheet: sheet.partName,
            relationships: await pkg.relationships(target),
          });
      }
    }
    const document = new SpreadsheetDocument(
      pkg,
      parts.workbookName,
      parts.workbook,
      parts.styles,
      parts.stylesName,
      parts.sharedStrings,
      parts.sharedStringsName,
      sheets,
      [...parts.relationships],
      undefined,
    );
    for (const [partName, sources] of controls)
      document.controlSources.set(partName, sources);
    for (const partName of pkg.partNames) {
      // Every part of a package has a content type.
      const type = pkg.contentTypeOf(partName)!;
      // A chart's references follow an edit of the cells they read; the
      // other parts reading cells (pivot caches, the chart kinds xcelljs
      // does not read: chartex) refuse one.
      if (type === CHART_CONTENT_TYPE) {
        const text = await pkg.readText(partName);
        document.charts.set(partKey(partName), {
          partName,
          text,
          mentions: readMentions(text),
          changed: false,
        });
        continue;
      }
      // A pivot cache's source range and a pivot table's place on its sheet
      // follow an edit; a pivot table whose sheet is not known does not.
      if (type === PIVOT_CACHE_CONTENT_TYPE) {
        const text = await pkg.readText(partName);
        document.pivotCaches.set(partKey(partName), {
          partName,
          text,
          mentions: readMentions(text),
          changed: false,
        });
        continue;
      }
      const host = pivotHosts.get(partKey(partName));
      if (type === PIVOT_TABLE_CONTENT_TYPE && host !== undefined) {
        document.pivotTables.set(partKey(partName), {
          partName,
          text: await pkg.readText(partName),
          sheet: host.sheet,
          relationships: host.relationships,
          changed: false,
        });
        continue;
      }
      if (
        /drawingml\.chart|chartsheet|chartex|pivotCacheDefinition|pivotTable/i.test(
          type,
        )
      )
        document.structureParts.push(
          readMentions(await pkg.readText(partName)),
        );
    }
    document.metadata = parts.metadata;
    document.metadataName = parts.metadataName;
    // Small, and read with the rest so that what a workbook says about
    // itself can be asked for without waiting.
    const properties = await pkg.findTarget('/', CORE_PROPERTIES_RELATIONSHIP);
    if (properties !== undefined && pkg.has(properties)) {
      document.corePropertiesName = properties;
      // A part whose bytes are not UTF-8 (the standard allows UTF-16) is
      // no reason to refuse the workbook: what it says is not read, it is
      // not written, and the file keeps it (P2).
      document.coreProperties = await pkg
        .readText(properties)
        .then((text) => CorePropertiesPart.parse(text))
        .catch(() => CorePropertiesPart.unreadable());
    }
    const extended = await pkg.findTarget(
      '/',
      EXTENDED_PROPERTIES_RELATIONSHIP,
    );
    if (extended !== undefined && pkg.has(extended)) {
      document.extendedPropertiesName = extended;
      document.extendedProperties = await pkg
        .readText(extended)
        .then((text) => ExtendedPropertiesPart.parse(text))
        .catch(() => ExtendedPropertiesPart.unreadable());
    }
    // Shape ids must be unique across the workbook's drawings.
    for (const partName of pkg.partNames)
      if (
        partName.toLowerCase().endsWith('.vml') ||
        pkg.contentTypeOf(partName) === VML_CONTENT_TYPE
      )
        for (const block of vmlBlocks(await pkg.readText(partName)))
          document.shapeBlocks.add(block);
    return document;
  }

  /** A new workbook with no sheets. Add at least one before writing. */
  static create(): SpreadsheetDocument {
    return new SpreadsheetDocument(
      OpcPackage.create(),
      '/xl/workbook.xml',
      WorkbookPart.create(),
      StylesPart.create(),
      undefined,
      SharedStringsPart.create(),
      undefined,
      [],
      [],
      [{ id: 'rId1', type: `${REL}officeDocument`, target: 'xl/workbook.xml' }],
    );
  }

  get isModified(): boolean {
    return (
      this.workbook.isModified ||
      this.styles.isModified ||
      (this.coreProperties?.isModified ?? false) ||
      (this.extendedProperties?.isModified ?? false) ||
      this.sheets.some((s) => s.worksheet?.isModified) ||
      (this.sharedStrings?.isModified ?? false) ||
      [...this.charts.values()].some((c) => c.changed) ||
      this.relationshipsChanged ||
      this.pendingRootRelationships !== undefined
    );
  }

  /**
   * A chart part's text as it reads now: what a structure edit has left it
   * saying (see {@link charts}), or what the file held, for one given a
   * content type charts are not written with, which such an edit leaves
   * alone as it leaves the other parts it does not know.
   */
  private chartText(chart: ChartSource): string {
    return this.charts.get(partKey(chart.partName))?.text ?? chart.text;
  }

  sheet(name: string): SheetHandle | undefined {
    const key = name.toLowerCase();
    return this.sheets.find((s) => s.entry.name.toLowerCase() === key);
  }

  addSheet(name: string, worksheet = WorksheetPart.create()): SheetHandle {
    validateSheetName(name);
    if (this.sheet(name))
      throw new WriteError(`a sheet named "${name}" already exists`);
    if (this.workbook.ns.strict)
      throw new WriteError('editing Strict OOXML workbooks is not supported');
    const partName = this.nextSheetPartName();
    const relationshipId = this.addRelationship('worksheet', partName);
    const entry = this.workbook.addSheet(name, relationshipId);
    const handle: SheetHandle = { entry, partName, worksheet };
    this.sheets.push(handle);
    // Written on save; mark modified so the empty sheet is emitted.
    worksheet.markModified();
    return handle;
  }

  /**
   * A free name beside `source` (`style1.xml` gives `style2.xml`) for a
   * copy of it, taken byte for byte on commit.
   */
  private copyPart(source: string): string {
    const dot = source.lastIndexOf('.');
    const stem = dot === -1 ? source : source.slice(0, dot);
    const base = withoutNumber(stem);
    const extension = dot === -1 ? '' : source.slice(dot);
    const partName = this.freePartName(base, (n) => `${base}${n}${extension}`);
    this.copiedParts.set(partName, this.copiedParts.get(source) ?? source);
    return partName;
  }

  /**
   * The part name {@link addSheet} gives the next sheet (the same until one
   * is added), so a copy can target parts of its own before it is there.
   */
  private nextSheetPartName(): string {
    const taken = (part: string) =>
      this.pkg.has(part) ||
      this.sheets.some((s) => s.partName.toLowerCase() === part.toLowerCase());
    let n = this.sheets.length + 1;
    while (taken(`/xl/worksheets/sheet${n}.xml`)) n++;
    return `/xl/worksheets/sheet${n}.xml`;
  }

  /**
   * Copies a worksheet as Excel does, as the last sheet: named `name`, or
   * as Excel names a copy (`Data (2)`); its formulas name the copy where
   * they named the sheet; and it gets the names Excel gives a copied sheet
   * (see {@link WorkbookPart.copyNames}). Refused for a sheet relating to
   * other parts (see {@link copyRefusal}), changing nothing.
   */
  /**
   * The id the next sheet added here takes. Every sheet the file names
   * holds one, a chart sheet included, so this is not the count of
   * worksheets.
   */
  get nextSheetId(): number {
    return this.workbook.nextSheetId;
  }

  /**
   * What the workbook says about itself, from both parts that hold it
   * (`docProps/core.xml` and `docProps/app.xml`).
   */
  get properties(): DocumentProperties {
    return {
      ...this.coreProperties?.read(),
      ...this.extendedProperties?.read(),
    };
  }

  /**
   * Sets the fields named, making a part where the file has none. A patch
   * reaching both parts is read whole before either is written, so one
   * field neither part can take leaves the workbook as it was.
   */
  setProperties(patch: PropertiesPatch): void {
    // Read once, and both parts decided from that reading.
    const told = toldProperties(patch);
    const touches = (names: readonly (keyof DocumentProperties)[]) =>
      names.some((name) => told[name] !== undefined);
    const core = touches(CORE_PROPERTY_NAMES)
      ? (this.coreProperties ?? CorePropertiesPart.create())
      : undefined;
    const extended = touches(EXTENDED_PROPERTY_NAMES)
      ? (this.extendedProperties ?? ExtendedPropertiesPart.create())
      : undefined;
    const taken = core?.check(told);
    const extendedTaken = extended?.check(told);
    if (core && taken) {
      core.apply(taken);
      this.coreProperties = core;
    }
    if (extended && extendedTaken) {
      extended.apply(extendedTaken);
      this.extendedProperties = extended;
    }
  }

  copySheet(source: SheetHandle, name?: string): SheetHandle {
    const from = source.entry.name;
    /** Shape-id blocks claimed for the copy, given back if it is refused. */
    const claimed: number[] = [];
    const refuse = (why: string): never => {
      for (const block of claimed) this.shapeBlocks.delete(block);
      throw new WriteError(`cannot copy sheet "${from}": ${why}`);
    };
    if (this.workbook.ns.strict)
      refuse('editing Strict OOXML workbooks is not supported');
    const part = source.worksheet;
    if (!part) return refuse('only worksheets can be copied');
    // Hyperlinks' targets come along (same ids), and tables and notes are
    // copied; other parts cannot be yet.
    const relationships = part.currentRelationships();
    const copyPart = this.nextSheetPartName();
    const carried: Relationship[] = [];
    /** Printer settings parts to copy once the sheet is there: new name, source. */
    const settings: [string, string][] = [];
    /** The form control parts the copy gets of its own: new name, source. */
    const controls: { partName: string; source: ControlSource }[] = [];
    /** The copy's own form control parts, for a copy of the copy. */
    const copiedControls: ControlSource[] = [];
    /** The pivot table parts the copy gets of its own: new name, text, source. */
    const pivots: {
      partName: string;
      text: string;
      source: { partName: string; relationships: readonly Relationship[] };
    }[] = [];
    const sources = this.controlSources.get(source.partName) ?? [];
    for (const relationship of relationships) {
      if (relationship.type === HYPERLINK_RELATIONSHIP) {
        carried.push(relationship);
        continue;
      }
      if (relationship.type === IMAGE_RELATIONSHIP) {
        // The picture behind the cells, which the sheet relates to
        // itself: the copy shows the same part, as Excel's copy does.
        // The target is written again from where the copy sits, which
        // is not always the folder the original is in.
        const target = this.pkg.targetOf(source.partName, relationship);
        carried.push(
          target
            ? { ...relationship, target: relativeTarget(copyPart, target) }
            : relationship,
        );
        continue;
      }
      if (relationship.type === CTRLPROP_RELATIONSHIP) {
        // A copy gets form control properties of its own, as Excel's copy
        // does; one whose part is missing stays as it is.
        const from = sources.find((s) => s.relationshipId === relationship.id);
        if (!from) {
          carried.push(relationship);
          continue;
        }
        if (this.pkg.has(relationshipsPartFor(from.partName)))
          refuse(
            'a form control part of it relates to other parts, which copying cannot carry yet',
          );
        const reason = controlPropertiesRefusal(from.text);
        if (reason) refuse(reason);
        const partName = this.freePartName(
          'ctrlProps',
          (n) => `/xl/ctrlProps/ctrlProp${n}.xml`,
        );
        controls.push({ partName, source: from });
        copiedControls.push({
          relationshipId: relationship.id,
          partName,
          text: '',
        });
        carried.push({
          ...relationship,
          target: relativeTarget(copyPart, partName),
        });
        continue;
      }
      if (relationship.type === PIVOT_TABLE_RELATIONSHIP) {
        // A copy gets a pivot table part of its own reading the same
        // cache, as Excel's copy does; one whose part is not read stays as
        // it is.
        const target = this.pkg.targetOf(source.partName, relationship);
        const from = target && this.pivotTables.get(partKey(target));
        if (!from) {
          carried.push(relationship);
          continue;
        }
        if (from.relationships.some((r) => r.type !== PIVOT_CACHE_RELATIONSHIP))
          refuse(
            'a pivot table of it relates to other parts (slicers, …), which copying cannot carry yet',
          );
        const partName = this.freePartName(
          'pivotTables',
          (n) => `/xl/pivotTables/pivotTable${n}.xml`,
        );
        // Read here, before the copy is added: one that cannot be read
        // refuses the copy rather than leaving it short of a part.
        let text;
        try {
          text = copiedPivotTableText(from.text);
        } catch {
          return refuse('a pivot table of it cannot be read');
        }
        pivots.push({ partName, text, source: from });
        carried.push({
          ...relationship,
          target: relativeTarget(copyPart, partName),
        });
        continue;
      }
      if (!isType(relationship, 'printerSettings')) continue;
      // A copy gets printer settings of its own, as Excel's copy does; one
      // whose part is missing stays as it is (missing for the copy too).
      const target = this.pkg.targetOf(source.partName, relationship);
      // Copying a copy that is not written yet takes what it is waiting for.
      const from = target && (this.copiedParts.get(target) ?? target);
      if (!from || !this.pkg.has(from)) {
        carried.push(relationship);
        continue;
      }
      const partName = this.freePartName(
        'printerSettings',
        (n) => `/xl/printerSettings/printerSettings${n}.bin`,
      );
      settings.push([partName, from]);
      carried.push({
        ...relationship,
        target: relativeTarget(copyPart, partName),
      });
    }
    if (
      relationships.some(
        (r) =>
          !COPIED_RELATIONSHIPS.has(r.type) && !isType(r, 'printerSettings'),
      )
    )
      refuse(
        'it relates to other parts (embedded objects, ActiveX controls, …), which copying cannot carry yet',
      );
    const drawingReason = part.drawing.checkSheetCopy();
    if (drawingReason)
      refuse(`its pictures cannot be copied: ${drawingReason}`);
    // Parts of the notes relating to others (pictures in note boxes) are
    // refused: the copies would not have those relationships.
    const noteReason =
      part.notes.checkSheetCopy() ??
      (part.notes
        .partNames()
        .some((name) => this.pkg.has(relationshipsPartFor(name)))
        ? 'its notes relate to other parts (pictures in note boxes), which copying cannot carry yet'
        : undefined);
    if (noteReason) refuse(`its notes cannot be copied: ${noteReason}`);
    const tables = part.tables;
    if (tables.hasUnread) refuse('a table part of it cannot be read');
    for (const table of tables.list()) {
      const reason = tables.checkCopy(table.name);
      if (reason) refuse(reason);
    }
    const copies = this.tableCopies(tables.list());
    if (typeof copies === 'string') refuse(copies);
    const renamed = copies as {
      name: string;
      copy: { name: string; id: number };
    }[];
    const to =
      name ??
      copyName(from, (candidate) => this.sheet(candidate) !== undefined);
    validateSheetName(to);
    if (this.sheet(to)) refuse(`a sheet named "${to}" already exists`);
    const context = this.sheetContext();
    // Everything that may be refused is worked out before anything changes.
    // Formulas name the copy where they named the sheet, and the copies of
    // its tables where they named those; one naming such a table has only
    // those names changed, its sheet references left (as Excel does).
    const rename = (formula: string) => {
      let out = formula;
      for (const { name: table, copy } of renamed)
        out = renameTableReferences(out, table, copy.name);
      return out !== formula ? out : renameSheetReferences(formula, from, to);
    };
    let copied = '';
    let names: NamePlan | undefined;
    let parts: string[] = [];
    /** The text of each chart's copy, by the relationship leading to it. */
    let chartTexts = new Map<string, string>();
    /** The copy's notes and form control shapes, numbered afresh. */
    let noteCopy: NoteCopy | undefined;
    let drawingCopy: DrawingCopy | undefined;
    /** The text of each form control's copy, by its new part name. */
    let controlTexts = new Map<string, string>();
    try {
      noteCopy = part.notes.copiedParts(() => {
        const block = this.allocateShapeBlock();
        claimed.push(block);
        return block;
      }, rename);
      const shapeIds = noteCopy?.shapeIds ?? new Map<number, number>();
      copied = copiedSheetText(part.render(context), rename, shapeIds);
      drawingCopy = part.drawing.copiedPart(shapeIds);
      controlTexts = new Map(
        controls.map(({ partName, source: from }) => [
          partName,
          controlPropertiesWith(from.text, rename),
        ]),
      );
      names = this.workbook.planNames(this.sheets.indexOf(source), (formula) =>
        renameSheetReferences(formula, from, to),
      );
      parts = renamed.map(({ name: table, copy }) =>
        tables.copiedText(table, copy, 0, 0, rename),
      );
      chartTexts = new Map(
        part.drawing
          .chartCopies()
          .map((chart) => [
            chart.relationshipId,
            copiedChartText(this.chartText(chart), rename),
          ]),
      );
      // A pivot chart of the sheet names the pivot it draws, which the
      // copy's chart would keep naming on the sheet it was copied from.
      for (const text of chartTexts.values())
        if (drawsPivotOf(text, from))
          throw new WriteError(
            'a chart of it draws a pivot table of it, which copying cannot bind to the copy yet',
          );
    } catch (error) {
      refuse((error as Error).message);
    }
    const reason = copyRefusal(copied, from);
    if (reason) refuse(reason);
    const copy = WorksheetPart.parse(copied, context, carried);
    // A copy holds the same cells, so its plain values keep their metadata;
    // a formula may give another result on another sheet, though (SHEET(),
    // say), and the metadata cached for the original's result would be it.
    const stale = copy.resultMetadata(() => true);
    if (stale) refuse(stale);
    copy.carryRelationships();
    const handle = this.addSheet(to, copy);
    for (const [partName, from] of settings)
      this.copiedParts.set(partName, from);
    for (const { partName } of controls)
      this.copiedTexts.push({
        partName,
        text: controlTexts.get(partName)!,
        contentType: CTRLPROP_CONTENT_TYPE,
        relationships: [],
      });
    for (const { partName, text, source: from } of pivots) {
      // The cache it reads is shared with the original, as Excel shares it,
      // read from where the copy is: a copy of the copy relates from there.
      const relationships = from.relationships.map((r) => {
        const target = this.pkg.targetOf(from.partName, r);
        return target ? { ...r, target: relativeTarget(partName, target) } : r;
      });
      this.copiedTexts.push({
        partName,
        text,
        contentType: PIVOT_TABLE_CONTENT_TYPE,
        relationships,
      });
      // The copy follows edits of the sheet it is now on.
      this.pivotTables.set(partKey(partName), {
        partName,
        text,
        sheet: handle.partName,
        relationships,
        changed: false,
      });
    }
    this.controlSources.set(
      handle.partName,
      copiedControls.map((control) => ({
        ...control,
        text: controlTexts.get(control.partName)!,
      })),
    );
    const noteContext = this.noteContext(handle);
    if (noteCopy) copy.notes.addCopy(noteCopy, noteContext);
    const drawing = drawingCopy;
    if (drawing) {
      const charts = new Map(
        part.drawing.chartCopies().map((c) => [c.relationshipId, c]),
      );
      const copies: ChartSource[] = [];
      const relationships = drawing.relationships.map((item) => {
        const chart = charts.get(item.relationship.id);
        if (!chart) return item;
        const partName = this.freePartName(
          'charts',
          (n) => `/xl/charts/chart${n}.xml`,
        );
        const own = chart.relationships.map(({ relationship, part: from }) => {
          const part = this.copyPart(from!);
          return {
            relationship: {
              ...relationship,
              target: relativeTarget(partName, part),
            },
            part,
          };
        });
        const text = chartTexts.get(item.relationship.id)!;
        this.copiedTexts.push({
          partName,
          text,
          contentType: CHART_CONTENT_TYPE,
          relationships: own.map((o) => o.relationship),
        });
        // Like a chart read from the file, its references move with an
        // edit of the cells they read (see {@link charts}).
        this.charts.set(partKey(partName), {
          partName,
          text,
          mentions: readMentions(text),
          changed: false,
        });
        // The copy's own chart, for a copy of the copy.
        copies.push({
          relationshipId: item.relationship.id,
          partName,
          text,
          relationships: own,
        });
        return { relationship: item.relationship, part: partName };
      });
      copy.drawing.addCopy(
        { ...drawing, relationships, charts: copies },
        this.drawingContext(handle),
      );
    }
    for (const text of parts) {
      const partName = this.newTablePartName();
      copy.tables.addCopy(
        text,
        partName,
        relativeTarget(handle.partName, partName),
      );
    }
    this.workbook.copyNames(names!, this.sheets.length - 1);
    return handle;
  }

  /** What writing a sheet needs from the workbook. */
  private sheetContext(): SheetContext {
    return {
      sharedStrings: this.sharedStrings,
      styles: this.styles,
      dateSystem: this.workbook.dateSystem,
      dynamicArray: () =>
        (this.metadata ??= MetadataPart.create()).dynamicIndex(),
    };
  }

  /**
   * Takes the tab of each sheet hidden here out of the ones picked. Excel
   * keeps it in the group otherwise (16.118.1 measured, 2027-01-02), and
   * what is typed into the sheet shown goes into the hidden one as well.
   */
  private unpickHiddenSheets(): void {
    for (const { entry, worksheet } of this.sheets) {
      if (!worksheet || entry.state === 'visible') continue;
      if (!this.workbook.isRestated(entry)) continue;
      const views = unpickedViews(
        worksheet.section('sheetViews'),
        worksheet.ns,
      );
      if (views !== undefined) worksheet.replaceSection('sheetViews', views);
    }
  }

  /**
   * Writes changed parts into the package. Unchanged parts are not touched, so
   * an unmodified document produces the original bytes.
   */
  async commit(): Promise<void> {
    if (this.sheets.length === 0)
      throw new WriteError('a workbook needs at least one sheet');
    if (!this.isModified) return;
    this.workbook.checkShown();
    this.checkSharedSheets();
    this.unpickHiddenSheets();
    // Parts a sheet copy took as its own, byte for byte, and its charts.
    for (const [partName, source] of this.copiedParts)
      this.pkg.setPart(
        partName,
        await this.pkg.read(source),
        this.pkg.contentTypeOf(source),
      );
    this.copiedParts.clear();
    for (const { partName, text, contentType, relationships } of this
      .copiedTexts) {
      // A copy's chart may have moved its references since (see {@link charts}).
      this.put(
        partName,
        this.charts.get(partKey(partName))?.text ?? text,
        contentType,
      );
      if (relationships.length > 0)
        await this.pkg.setRelationships(partName, relationships);
    }
    this.copiedTexts.length = 0;
    // Charts of the package whose references a structure edit has moved.
    for (const chart of this.charts.values()) {
      if (!chart.changed) continue;
      this.put(chart.partName, chart.text, CHART_CONTENT_TYPE);
      chart.changed = false;
    }
    // Pivot parts a structure edit has moved: the range a cache reads, and
    // where a pivot table sits on its sheet.
    for (const cache of this.pivotCaches.values()) {
      if (!cache.changed) continue;
      this.put(cache.partName, cache.text, PIVOT_CACHE_CONTENT_TYPE);
      cache.changed = false;
    }
    for (const table of this.pivotTables.values()) {
      if (!table.changed) continue;
      this.put(table.partName, table.text, PIVOT_TABLE_CONTENT_TYPE);
      table.changed = false;
    }
    // A form control's properties name the cell it is linked to.
    for (const [partName, text] of this.changedControls)
      this.put(partName, text, CTRLPROP_CONTENT_TYPE);
    this.changedControls.clear();
    const context = this.sheetContext();
    let sheetsChanged = false;
    /** Every sheet's new images, written together once they are gathered. */
    const images: [string, Uint8Array, string][] = [];
    /** Bytes of pictures let go of, written only where nothing else writes that name. */
    const spare: [string, Uint8Array, string][] = [];
    /** Images that may have lost their last reference, checked once all is written. */
    const orphans = new Set<string>();
    // A sheet taken out goes with the parts only it used, and with the
    // workbook's relationship to it.
    for (const gone of this.removedSheets.splice(0)) {
      sheetsChanged = true;
      // Its pictures are written all the same, in case a copy of the
      // sheet made here is showing one: the sweep below drops a part
      // nothing names, and keeps one something does.
      const drawn = gone.worksheet!.drawingChanges();
      const tiled = gone.worksheet!.backgroundChanges();
      const pending = [
        ...(drawn?.images ?? []),
        ...(tiled?.images ?? []),
        ...(drawn?.spare ?? []),
        ...(tiled?.spare ?? []),
      ];
      pushAll(images, drawn?.images ?? []);
      pushAll(images, tiled?.images ?? []);
      pushAll(spare, drawn?.spare ?? []);
      pushAll(spare, tiled?.spare ?? []);
      // Written, and then weighed with the rest at the end: where no
      // copy of this sheet is showing one, it goes out again.
      for (const [partName] of pending) orphans.add(partName);
      // Only a worksheet can be removed, and it owns its part.
      const used = [gone.partName, ...gone.worksheet!.claimedPartNames()];
      // Every sheet is reached through a relationship of the workbook's.
      const left = this.workbookRelationships.filter(
        (r) =>
          r.id !== gone.entry.relationshipId ||
          this.sheets.some((s) => s.entry.relationshipId === r.id),
      );
      this.workbookRelationships.length = 0;
      pushAll(this.workbookRelationships, left);
      this.relationshipsChanged = true;
      // What those parts lead to, and what those lead to — the
      // sheet's drawing, its charts, their styles — goes with them
      // where nothing else points at it. A set walked as it grows
      // follows the whole chain.
      const behind = new Set(used);
      for (const partName of behind) {
        if (!this.pkg.has(partName)) continue;
        for (const relationship of await this.pkg.relationships(partName)) {
          const target = this.pkg.targetOf(partName, relationship);
          if (target) behind.add(target);
        }
      }
      for (const partName of used)
        if (this.pkg.has(partName) && !this.claimedPart(partName))
          await this.pkg.removePart(partName);
      await this.removeOrphans(behind);
    }
    for (const sheet of this.sheets) {
      const text = sheet.worksheet?.serialize(context);
      if (text === undefined) continue;
      sheetsChanged = true;
      this.put(sheet.partName, text, CONTENT_TYPE.worksheet);
      const tables = sheet.worksheet!.tableChanges();
      for (const [partName, text] of tables?.written ?? [])
        this.pkg.setPart(partName, utf8Encode(text), TABLE_CONTENT_TYPE);
      const notes = sheet.worksheet!.noteChanges();
      for (const [partName, text, contentType] of notes?.written ?? [])
        this.put(partName, text, contentType);
      const drawing = sheet.worksheet!.drawingChanges();
      if (drawing?.drawing) {
        const { partName, text, relationships } = drawing.drawing;
        this.put(partName, text, DRAWING_CONTENT_TYPE);
        await this.pkg.setRelationships(partName, relationships);
      }
      for (const partName of drawing?.orphans ?? []) orphans.add(partName);
      // The picture behind the cells is the sheet's own part, related to
      // the sheet rather than to a drawing.
      const background = sheet.worksheet!.backgroundChanges();
      pushAll(images, drawing?.images ?? []);
      pushAll(images, background?.images ?? []);
      pushAll(spare, drawing?.spare ?? []);
      pushAll(spare, background?.spare ?? []);
      for (const partName of background?.orphans ?? []) orphans.add(partName);
      const changes = sheet.worksheet!.relationshipChanges();
      if (changes) {
        // By id, so committing again does not add them twice.
        const current = await this.pkg.relationships(sheet.partName);
        const replaced = new Set([
          ...changes.removed,
          ...changes.added.map((r) => r.id),
        ]);
        await this.pkg.setRelationships(sheet.partName, [
          ...current.filter((r) => !replaced.has(r.id)),
          ...changes.added,
        ]);
      }
      // After the relationships: removing a part also drops relationships to it.
      // A part another sheet's new table took since is not removed.
      for (const partName of [
        ...(tables?.removed ?? []),
        ...(notes?.removed ?? []),
        ...(drawing?.removed ?? []),
      ])
        if (this.pkg.has(partName) && !this.claimedPart(partName))
          await this.pkg.removePart(partName);
    }
    // By the number in the part name, which is the order the names were
    // handed out: the package then holds the images in the order they
    // were added — across the sheets, not just within one — and a
    // reader numbers them by that order.
    const byName = (
      [a]: [string, Uint8Array, string],
      [b]: [string, Uint8Array, string],
    ) => a.localeCompare(b, undefined, { numeric: true });
    for (const image of images.sort(byName)) this.putImage(image);
    // Last, so a name a picture of this write owns is never taken by
    // the bytes of one that was let go of.
    for (const image of spare.sort(byName)) this.putImage(image);
    await this.removeOrphans(orphans);
    // Every name handed out is written now; removed ones may be taken again.
    this.partSeries.clear();
    // Only changed values can make cached formula results stale.
    if (
      this.sheets.some((s) => s.worksheet?.hasValueChanges) &&
      this.hasFormulas()
    )
      this.workbook.requestFullCalculation();

    if (
      this.sharedStrings?.isModified ||
      (this.sharedStrings && sheetsChanged)
    ) {
      this.sharedStrings.setReferenceCount(this.countSharedStringReferences());
      const text = this.sharedStrings.serialize();
      if (text !== undefined && this.sharedStrings.length > 0) {
        this.sharedStringsName ??= this.newPart(
          '/xl/sharedStrings.xml',
          'sharedStrings',
        );
        this.put(this.sharedStringsName, text, CONTENT_TYPE.sharedStrings);
      }
    }
    // Excel lists the sheets in `docProps/app.xml`; a sheet added or
    // copied here makes that list stale, so it is written again where
    // the part holds one (it is never made for this). Chart sheets are
    // not worksheets: Excel counts them in a group of their own.
    this.extendedProperties?.setSheetTitles(
      this.sheetsRead,
      this.sheets
        .filter((s) => s.worksheet !== undefined)
        .map((s) => s.entry.name),
    );
    if (this.coreProperties?.isModified) {
      this.corePropertiesName ??= await this.newRootPart(
        '/docProps/core.xml',
        CORE_PROPERTIES_RELATIONSHIP,
      );
      this.put(
        this.corePropertiesName,
        this.coreProperties.serialize(),
        CORE_PROPERTIES_CONTENT_TYPE,
      );
    }
    if (this.extendedProperties?.isModified) {
      this.extendedPropertiesName ??= await this.newRootPart(
        '/docProps/app.xml',
        EXTENDED_PROPERTIES_RELATIONSHIP,
      );
      this.put(
        this.extendedPropertiesName,
        this.extendedProperties.serialize(),
        EXTENDED_PROPERTIES_CONTENT_TYPE,
      );
    }
    if (this.metadata?.isModified) {
      this.metadataName ??= this.newPart('/xl/metadata.xml', 'sheetMetadata');
      this.put(
        this.metadataName,
        this.metadata.serialize(),
        METADATA_CONTENT_TYPE,
      );
    }
    const styles =
      this.styles.serialize() ??
      (this.stylesName ? undefined : this.styles.text());
    if (styles !== undefined) {
      this.stylesName ??= this.newPart('/xl/styles.xml', 'styles');
      this.put(this.stylesName, styles, CONTENT_TYPE.styles);
    }
    // An opened document always has its workbook part, and a new one has added
    // a sheet before it can get here, so an unchanged workbook needs no write.
    const workbook = this.workbook.serialize();
    if (workbook !== undefined) {
      this.put(this.workbookName, workbook, CONTENT_TYPE.workbook);
    }
    if (this.relationshipsChanged) {
      await this.pkg.setRelationships(
        this.workbookName,
        this.workbookRelationships,
      );
      this.relationshipsChanged = false;
    }
    if (this.pendingRootRelationships) {
      await this.pkg.setRelationships('/', this.pendingRootRelationships);
      this.pendingRootRelationships = undefined;
    }
  }

  /**
   * Stores a part's new text. An existing part keeps its content type: the
   * workbook of an .xlsm or template has a different one from a plain .xlsx.
   */
  private put(partName: string, text: string, contentType: string): void {
    const keep =
      this.pkg.has(partName) && this.pkg.contentTypeOf(partName) !== undefined;
    this.pkg.setPart(
      partName,
      utf8Encode(text),
      keep ? undefined : contentType,
    );
  }

  async write(options: WriteOptions = {}): Promise<Uint8Array<ArrayBuffer>> {
    await this.commit();
    // What is looked at and what goes out are the same object: a save
    // drops some parts (the calculation chain, signatures), and
    // refusing over a part that was about to be dropped would be
    // refusing over nothing.
    const target = await this.pkg.forWriting();
    const checked = await this.checkBeforeWriting(target, options);
    return checked.write({ dropStaleParts: false });
  }

  /**
   * Looks over the parts as they are about to be written, and by
   * default refuses rather than hand back a file Excel will not open
   * (P3).
   *
   * What this catches is the way in the edits do not cover: a part
   * read from somebody else's file and carried through untouched (P2).
   * Every rule there was then was measured surviving a read and a
   * write unchanged (2026-12-22), so without this, reading a broken file and
   * saving it gave back a broken file and said nothing.
   *
   * Gives back the package to write: `target`, or what `check: 'fix'`
   * made of it.
   */
  private async checkBeforeWriting(
    target: OpcPackage,
    options: WriteOptions,
  ): Promise<OpcPackage> {
    const how = options.check ?? 'refuse';
    if (how === 'off') return target;
    if (how === 'report' && typeof options.onFindings !== 'function')
      throw new WriteError(
        'check: "report" needs an onFindings to report to; use check: "off" to look for nothing',
      );
    const rules = options.skip ? { skip: options.skip } : {};
    const looked = await lookOver(target, rules, 'leave');
    if (looked.length === 0) return target;
    let found = looked.map((one) => one.finding);
    let out = target;
    if (how === 'fix') {
      await repair(target, looked);
      if (looked.some((one) => one.repair?.kind === 'formula'))
        await this.askToRecalculate(target);
      // What a repair makes false goes too: a signature over the bytes
      // as they were, which an unmodified file still had until now.
      out = await target.forWriting();
      found = looked.map(({ finding, repair: one }) =>
        one === undefined ? finding : { ...finding, fixed: true },
      );
    }
    if (typeof options.onFindings === 'function') options.onFindings(found);
    if (how === 'report') return target;
    // Looked over again rather than reckoned: what goes out is what
    // must be clean.
    const left = how === 'fix' ? await findingsIn(out, rules, 'leave') : found;
    if (left.length === 0) return out;
    const [first] = left;
    const fixable =
      how !== 'fix' && looked.every((one) => one.repair !== undefined);
    throw new WriteError(
      `this workbook would not open in Excel, or would lose something there: ` +
        `${first!.part} ${first!.where} — ` +
        `${first!.message}${left.length > 1 ? ` (and ${left.length - 1} more)` : ''}. ` +
        `Pass skip: ['${first!.rule}'] to write it anyway, or check: 'report' to be told and written.` +
        (fixable ? ` check: 'fix' puts it right.` : ''),
    );
  }

  /**
   * A repaired formula still has the result of the one it was, as an
   * edited one would, so Excel is asked to work them all out again.
   */
  private async askToRecalculate(target: OpcPackage): Promise<void> {
    const workbook = WorkbookPart.parse(
      await target.readText(this.workbookName),
    );
    workbook.requestFullCalculation();
    const text = workbook.serialize();
    if (text !== undefined) target.setPart(this.workbookName, utf8Encode(text));
  }

  private hasFormulas(): boolean {
    for (const sheet of this.sheets) {
      for (const row of sheet.worksheet?.rows.values() ?? []) {
        for (const cell of row.cells.values())
          if (cell.value.kind === 'formula') return true;
      }
    }
    return false;
  }

  private countSharedStringReferences(): number {
    let count = 0;
    for (const sheet of this.sheets) {
      for (const row of sheet.worksheet?.rows.values() ?? []) {
        for (const cell of row.cells.values()) {
          if (cell.value.kind === 'string' || cell.value.kind === 'richText')
            count++;
        }
      }
    }
    return count;
  }

  /**
   * A new part the package itself points at, rather than the workbook:
   * the document properties hang off the package root.
   */
  private async newRootPart(preferred: string, type: string): Promise<string> {
    let name = preferred;
    for (let n = 2; this.pkg.has(name); n++)
      name = preferred.replace(/\.xml$/, `${n}.xml`);
    const held =
      this.pendingRootRelationships ?? (await this.pkg.relationships('/'));
    const ids = new Set(held.map((r) => r.id));
    let n = held.length + 1;
    while (ids.has(`rId${n}`)) n++;
    const added = [
      ...held,
      { id: `rId${n}`, type, target: relativeTarget('/', name) },
    ];
    if (this.pendingRootRelationships) this.pendingRootRelationships = added;
    else await this.pkg.setRelationships('/', added);
    return name;
  }

  private newPart(preferred: string, type: string): string {
    let name = preferred;
    for (let n = 2; this.pkg.has(name); n++)
      name = preferred.replace(/\.xml$/, `${n}.xml`);
    this.addRelationship(type, name);
    return name;
  }

  /** Adds a relationship from the workbook part and returns its id. */
  private addRelationship(type: string, partName: string): string {
    const relationships = this.workbookRelationships;
    const ids = new Set(relationships.map((r) => r.id));
    let n = relationships.length + 1;
    while (ids.has(`rId${n}`)) n++;
    const id = `rId${n}`;
    relationships.push({
      id,
      type: REL + type,
      target: relativeTarget(this.workbookName, partName),
    });
    this.relationshipsChanged = true;
    return id;
  }

  /**
   * Names a new table may not take, lower-cased: every table's name and the
   * workbook's defined names (they share one namespace in formulas).
   */
  takenTableNames(): Set<string> {
    const names = this.tableNames();
    for (const name of this.workbook.definedNames())
      names.add(name.toLowerCase());
    return names;
  }

  /** Every table's name, lower-cased: a defined name may not take one. */
  tableNames(): Set<string> {
    const names = new Set<string>();
    for (const sheet of this.sheets)
      for (const table of sheet.worksheet?.tables.list() ?? []) {
        names.add(table.name.toLowerCase());
        if (table.nameAttribute !== undefined)
          names.add(table.nameAttribute.toLowerCase());
      }
    return names;
  }

  /**
   * Where a formula refers to `table` on `sheet`, for refusing its removal:
   * Excel turns such references into `#REF!` when it opens the file. Every
   * cell formula and defined name is searched for the table's name before
   * `[`; a formula inside the table counts as soon as it holds a `[` (a
   * calculated column). Returns a description of the first one found.
   */
  /**
   * Why a table's totals row cannot be hidden, or `undefined`; nothing is
   * changed. A structured reference to the row that goes (`T[[#Totals],
   * [Q1]]`) would be left reading nothing, which Excel shows as `#REF!`,
   * so one is refused. A formula naming the table and `#Totals` anywhere
   * counts, even where another table's totals row is the one it reads:
   * refusing too often is the safe side. A plain reference to a totals
   * cell (`=C5`) is left alone, as it goes on reading an empty cell.
   */
  /**
   * Why a table's header row cannot be hidden, or `undefined`: what reads
   * it with a structural reference would be left as `#REF!` (Excel
   * 16.115.2, measured 2026-12-15 — a `[[#Headers],[Q1]]` on a table with
   * `headerRowCount="0"` reads `#REF!`, while `SUM(T[Q1])` goes on
   * working). Written as {@link totalsReference} is, with the row that
   * goes being the table's first instead of its last.
   */
  headersReference(
    table: TableModel,
    sheet: WorksheetPart,
  ): string | undefined {
    const names = [table.name, table.nameAttribute].filter(
      (n): n is string => n !== undefined,
    );
    const headers = (formula: string) => /\[\s*#Headers\s*\]/iu.test(formula);
    const reads = (formula: string) =>
      headers(formula) && names.some((name) => mentionsTable(formula, name));
    const said = (what: string) =>
      `${what} reads the header row of table "${table.name}", which hiding it would leave as #REF!`;
    for (const handle of this.sheets) {
      const part = handle.worksheet;
      if (!part) continue;
      for (const [r, row] of part.rows)
        for (const [c, record] of row.cells) {
          const value = record.value;
          if (value.kind !== 'formula') continue;
          const within =
            part === sheet &&
            r >= table.ref.top &&
            r <= table.ref.bottom &&
            c >= table.ref.left &&
            c <= table.ref.right;
          // The header row's own cells hold the column names and nothing
          // else — the toggle has already turned down a table whose do
          // not — so there is no formula of its own to leave out here.
          // A formula inside the table says `[[#Headers],[Q1]]` with no
          // name: the table it stands in is the one it means.
          if (within ? headers(value.formula) : reads(value.formula))
            return said(
              `cell ${quoteSheetName(handle.entry.name)}!${columnName(c)}${r}`,
            );
        }
    }
    for (const held of this.workbook.definedNameEntries())
      if (reads(held.formula)) return said(`the name "${held.name}"`);
    // A column formula is written in its table's cells too, but the part
    // can be the only place it is said. Unlike the totals row, none of
    // this table's own are exempt: its totals formulas stay where they
    // are while the header goes.
    for (const handle of this.sheets)
      for (const {
        table: owner,
        formula,
      } of handle.worksheet?.tableFormulas() ?? [])
        if (owner === table.name ? headers(formula) : reads(formula))
          return said(
            owner === table.name
              ? `a column formula of the table itself`
              : `the column formula of table "${owner}"`,
          );
    return undefined;
  }

  totalsReference(table: TableModel, sheet: WorksheetPart): string | undefined {
    const names = [table.name, table.nameAttribute].filter(
      (n): n is string => n !== undefined,
    );
    const totals = (formula: string) => /\[\s*#Totals\s*\]/iu.test(formula);
    const reads = (formula: string) =>
      totals(formula) && names.some((name) => mentionsTable(formula, name));
    const said = (what: string) =>
      `${what} reads the totals row of table "${table.name}", which hiding it would leave as #REF!`;
    for (const handle of this.sheets) {
      const part = handle.worksheet;
      if (!part) continue;
      for (const [r, row] of part.rows)
        for (const [c, record] of row.cells) {
          const value = record.value;
          if (value.kind !== 'formula') continue;
          const within =
            part === sheet &&
            r >= table.ref.top &&
            r <= table.ref.bottom &&
            c >= table.ref.left &&
            c <= table.ref.right;
          // The totals row's own cells are the ones going, and showing
          // the row again writes them back from the part: a total
          // reading another total of the same row stays whole.
          if (within && r === table.ref.bottom) continue;
          // A formula inside the table says `[[#Totals],[Q1]]` with no
          // name: the table it stands in is the one it means.
          if (within ? totals(value.formula) : reads(value.formula))
            return said(
              `cell ${quoteSheetName(handle.entry.name)}!${columnName(c)}${r}`,
            );
        }
    }
    for (const held of this.workbook.definedNameEntries())
      if (reads(held.formula)) return said(`the name "${held.name}"`);
    // A column formula is written in its table's cells too, but the part
    // can be the only place it is said: a table whose rows are all its
    // first row has none of them, and a file may hold the formula with
    // plain numbers in the cells. This table's own *totals* formulas are
    // left out — they are the ones being hidden, which the part keeps
    // saying — but its calculated columns are not: they go on filling
    // rows added later, which would then read a row that had gone. Its
    // own say `[[#Totals],[Q1]]` with no name, as its cells do.
    for (const handle of this.sheets)
      for (const {
        table: owner,
        formula,
        calculated,
      } of handle.worksheet?.tableFormulas() ?? [])
        if (owner === table.name) {
          if (calculated && totals(formula))
            return said(`a column formula of the table itself`);
        } else if (reads(formula))
          return said(`the column formula of table "${owner}"`);
    // Charts and pivot tables are left out, as {@link tableReference}
    // leaves them out: they read a table by range or by field name, and
    // Excel's own interface gives no way to point one at `#Totals`.
    return undefined;
  }

  tableReference(
    table: TableModel,
    sheet: WorksheetPart,
    /** Cells of the table itself to pass over: they go, or are rewritten. */
    skipOwn?: (row: number, col: number) => boolean,
  ): string | undefined {
    const names = [table.name, table.nameAttribute].filter(
      (n): n is string => n !== undefined,
    );
    const mentions = (formula: string) =>
      names.some((name) => mentionsTable(formula, name));
    for (const handle of this.sheets) {
      const part = handle.worksheet;
      if (!part) continue;
      for (const [r, row] of part.rows)
        for (const [c, record] of row.cells) {
          const value = record.value;
          if (value.kind !== 'formula') continue;
          const inside =
            part === sheet &&
            r >= table.ref.top &&
            r <= table.ref.bottom &&
            c >= table.ref.left &&
            c <= table.ref.right;
          if (inside && skipOwn?.(r, c)) continue;
          if (
            (inside && value.formula.includes('[')) ||
            mentions(value.formula)
          )
            return `cell ${quoteSheetName(handle.entry.name)}!${columnName(c)}${r}`;
        }
    }
    // Another table's column formula fills its new rows.
    for (const handle of this.sheets)
      for (const {
        table: owner,
        formula,
      } of handle.worksheet?.tableFormulas() ?? [])
        if (owner !== table.name && mentions(formula))
          return `the column formula of table "${owner}"`;
    for (const { name, formula } of this.workbook.definedNameEntries())
      if (mentions(formula)) return `defined name "${name}"`;
    return undefined;
  }

  /** An id no table of the workbook has. */
  nextTableId(): number {
    let max = 0;
    for (const table of this.allTables())
      if (Number.isFinite(table.id)) max = Math.max(max, table.id);
    return max + 1;
  }

  /** The tables of every worksheet. */
  private allTables(): TableModel[] {
    return this.sheets.flatMap((s) => s.worksheet?.tables.list() ?? []);
  }

  /**
   * Whether the workbook holds the part, or is about to write it: a
   * picture added a moment ago is not in the package yet.
   */
  holdsPart(partName: string): boolean {
    return this.pkg.has(partName) || this.claimedPart(partName);
  }

  /**
   * Refuses to write a sheet two tabs share. A file may give two `<sheet>`s
   * one part; each is read as a sheet of its own, so an edit of one would
   * be lost under the other's, or show on both. Taking one of them out
   * leaves the part to the other, and then it can be edited.
   */
  private checkSharedSheets(): void {
    const first = new Map<string, SheetHandle>();
    for (const sheet of this.sheets) {
      const key = partKey(sheet.partName);
      const other = first.get(key);
      if (!other) first.set(key, sheet);
      else if (other.worksheet?.isModified || sheet.worksheet?.isModified)
        throw new WriteError(
          `sheets "${other.entry.name}" and "${sheet.entry.name}" are one part of the file (${sheet.partName}); remove one of them to edit the other`,
        );
    }
  }

  /** Whether a sheet is or uses the part now (a table, note or image part, read or new). */
  private claimedPart(partName: string): boolean {
    const key = partName.toLowerCase();
    return this.sheets.some((s) => {
      if (partKey(s.partName) === key) return true;
      if (s.worksheet?.claimedPartNames().some((n) => n.toLowerCase() === key))
        return true;
      // The picture behind the cells is named from the sheet's own
      // relationships, which a copy made here has but the package does
      // not hold yet.
      const target = s.worksheet?.background.target;
      return (
        target !== undefined &&
        resolveTarget(s.partName, target).toLowerCase() === key
      );
    });
  }

  /** The first name of the series that neither the package nor a sheet uses. */
  private freePartName(series: string, name: (n: number) => string): string {
    // Names from the cursor on were not handed out since the last commit,
    // which wrote every one handed out before; parts read from the file are
    // in the package. So a name past the cursor that the package does not
    // have is free, without looking at the sheets.
    let n = this.partSeries.get(series) ?? 1;
    while (this.pkg.has(name(n))) n++;
    this.partSeries.set(series, n + 1);
    return name(n);
  }

  /** A part name for a new table that neither the package nor a pending table uses. */
  newTablePartName(): string {
    return this.freePartName('table', (n) => `/xl/tables/table${n}.xml`);
  }

  /**
   * Removes the images no relationship in the package targets any more and
   * no sheet uses: an image may be shared by several drawings.
   */
  private async removeOrphans(candidates: ReadonlySet<string>): Promise<void> {
    // A part may only become an orphan once the part pointing at it is
    // gone — a sheet's drawing, then that drawing's chart — so this
    // goes round until a pass takes nothing.
    for (;;) {
      const left = [...candidates].filter(
        (partName) => this.pkg.has(partName) && !this.claimedPart(partName),
      );
      if (left.length === 0) return;
      const targeted = new Set<string>();
      for (const relsPart of this.pkg.partNames) {
        if (!isRelationshipsPart(relsPart)) continue;
        const source = sourceOfRelationshipsPart(relsPart);
        for (const relationship of await this.pkg.relationships(source)) {
          const target = this.pkg.targetOf(source, relationship);
          if (target) targeted.add(target.toLowerCase());
        }
      }
      let taken = false;
      for (const partName of left)
        if (!targeted.has(partName.toLowerCase())) {
          await this.pkg.removePart(partName);
          taken = true;
        }
      if (!taken) return;
    }
  }

  /**
   * What the parts reading cells say, to find a table or a defined name one
   * of them takes its data from by name: the pivot caches as well as the
   * parts that cannot follow an edit at all.
   */
  /**
   * Takes a sheet out of the workbook. Its part and the parts only it
   * used go, the names that belonged to it go with it, and everything
   * counted by a sheet's place — the other names' sheet, the window's
   * chosen tab — follows the sheets left.
   *
   * **Only a sheet nothing points at can go**: Excel leaves `#REF!`
   * behind, and xcelljs does not write that yet, so a formula, a name,
   * a rule, a chart or a pivot table naming the sheet refuses the
   * removal and nothing is changed (apps/docs/migration.md). A workbook
   * needs a sheet, so the last one cannot go either.
   */
  removeSheet(sheet: SheetHandle): void {
    const name = sheet.entry.name;
    const refuse = (why: string): never => {
      throw new WriteError(`cannot remove sheet "${name}": ${why}`);
    };
    if (this.workbook.ns.strict)
      refuse('editing Strict OOXML workbooks is not supported');
    if (!sheet.worksheet) refuse('only worksheets can be removed');
    if (this.sheets.length === 1) refuse('a workbook needs at least one sheet');
    // Excel shows a sheet: a workbook whose sheets are all hidden is
    // one it puts right as it opens it.
    if (
      sheet.entry.state === 'visible' &&
      !this.sheets.some(
        (other) => other !== sheet && other.entry.state === 'visible',
      )
    )
      refuse('a workbook needs a sheet that is not hidden');
    const key = name.toLowerCase();
    const quoted = key.replace(/'/g, "''");
    const mentioned = ({ text, sheets }: Mentions) =>
      text.includes(`${key}!`) ||
      text.includes(`'${quoted}'!`) ||
      sheets.includes(key);
    if (
      this.structureParts.some(mentioned) ||
      [...this.pivotCaches.values()].some((cache) => mentioned(cache.mentions))
    )
      refuse('a pivot table or a part xcelljs only keeps reads it');
    // A chart's references are rewritten, as a rename's are.
    const charts = new Map<string, string>();
    for (const [part, chart] of this.charts) {
      // A span (`Data:Other!$A$1`) names the sheet without writing
      // `Data!`, so the formulas are read as formulas as well.
      const reads =
        mentioned(chart.mentions) ||
        chart.mentions.formulas.some((formula) => mentionsSheet(formula, key));
      if (!reads) continue;
      // A reference spanning sheets is left as it is, so a chart
      // holding one would be left reading a sheet that is gone.
      let spans = false;
      const text = copiedChartText(chart.text, (formula) => {
        const now = dropSheetReferences(formula, name);
        if (mentionsSheet(now, name)) spans = true;
        return now;
      });
      if (spans) refuse('a chart has a reference spanning sheets to it');
      if (text !== chart.text) charts.set(part, text);
    }
    // Anything else still naming the sheet would be left reading a sheet
    // that is not there, which Excel writes as `#REF!`.
    for (const other of this.sheets) {
      const worksheet = other.worksheet;
      // A chart sheet holds no formula of its own to look at.
      if (other === sheet || !worksheet) continue;
      const why =
        worksheet.checkSheetMentions(name) ?? worksheet.checkSheetDrop(name);
      if (why) refuse(`on "${other.entry.name}", ${why}`);
    }
    const at = this.sheets.indexOf(sheet);
    const local = String(at);
    // A table of the sheet goes with it, so a structured reference to
    // one would be left reading nothing either.
    // Only a worksheet reaches here, and it knows its tables.
    const tables = sheet
      .worksheet!.tables.list()
      .flatMap((table) =>
        [table.name, table.nameAttribute].filter(
          (held): held is string => held !== undefined,
        ),
      );
    const namesTable = (formula: string) =>
      tables.some((table) => mentionsTable(formula, table));
    for (const other of this.sheets) {
      const worksheet = other.worksheet;
      if (other === sheet || !worksheet) continue;
      // A table's own column formula is written in its cell too, so
      // the cells say everything there is to say here.
      for (const formula of [
        ...worksheet.formulaTexts(),
        ...worksheet.ruleFormulas(),
      ])
        if (namesTable(formula))
          refuse(
            `a formula on "${other.entry.name}" reads a table of it (${formula})`,
          );
    }
    // A name of the sheet goes with it; any other naming it is left
    // reading nothing, as Excel leaves it.
    for (const held of this.workbook.definedNameEntries()) {
      if (held.sheet === local) continue;
      if (namesTable(held.formula))
        refuse(`the defined name "${held.name}" reads a table of it`);
      // What the name still says once the references that can go have
      // gone: one naming the sheet both ways still names it.
      if (mentionsSheet(dropSheetReferences(held.formula, name), name))
        refuse(
          `the defined name "${held.name}" spans sheets to it (${held.formula})`,
        );
    }
    this.removedSheets.push(sheet);
    this.sheets.splice(at, 1);
    this.workbook.removeSheet(at);
    // What named it now reads nothing, as Excel leaves it.
    for (const other of this.sheets) other.worksheet?.dropSheet(name);
    this.workbook.mapDefinedNames((formula) =>
      dropSheetReferences(formula, name),
    );
    for (const [part, text] of charts)
      this.charts.set(part, {
        partName: this.charts.get(part)!.partName,
        text,
        mentions: readMentions(text),
        changed: true,
      });
  }

  /**
   * Puts a worksheet at `to`, counting the worksheets from 0. The names of
   * one sheet and the tab a window has picked go with their sheet.
   *
   * A reference spanning sheets (`First:Last!A1`) reads the sheets that
   * stand between the two, so Excel is asked to work the workbook out
   * again where those are others now. Where a move puts its last sheet
   * before its first, Excel has the reference name the next sheet along
   * (`Aa:Cc` is `Bb:Cc` once `Aa` is behind `Cc`, and `Aa:Bb` is `Bb`
   * alone: 16.118, 2027-01-02); that is refused, changing nothing.
   */
  moveSheet(sheet: SheetHandle, to: number): void {
    const { name } = sheet.entry;
    const refuse = (why: string): never => {
      throw new WriteError(`cannot move sheet "${name}": ${why}`);
    };
    if (this.workbook.ns.strict)
      refuse('editing Strict OOXML workbooks is not supported');
    const others = this.sheets.filter(
      (other) => other !== sheet && other.worksheet !== undefined,
    );
    if (!Number.isInteger(to) || to < 0 || to > others.length)
      refuse(
        `its place must be a whole number from 0 to ${others.length}, not ${to}`,
      );
    const was = this.sheets;
    const now = was.filter((other) => other !== sheet);
    // A chart sheet between two worksheets stays behind the first.
    const next = others[to];
    const last = others.at(-1);
    now.splice(
      next
        ? now.indexOf(next)
        : last
          ? now.indexOf(last) + 1
          : was.indexOf(sheet),
      0,
      sheet,
    );
    const from = was.indexOf(sheet);
    const at = now.indexOf(sheet);
    if (at === from) return;
    const order = (sheets: readonly SheetHandle[]) =>
      sheets.map((held) => held.entry.name.toLowerCase());
    const [before, after] = [order(was), order(now)];
    let read = false;
    for (const formula of this.everyFormula())
      for (const [first, end] of sheetSpans(formula)) {
        const [a, b] = [before.indexOf(first), before.indexOf(end)];
        // One naming a sheet that is not there reads nothing either way.
        if (a === -1 || b === -1) continue;
        const [c, d] = [after.indexOf(first), after.indexOf(end)];
        if (a <= b !== c <= d)
          refuse(
            `a reference spanning sheets would run from its last to its first (${formula})`,
          );
        const between = (held: number, one: number, two: number) =>
          held >= Math.min(one, two) && held <= Math.max(one, two);
        if (
          before.some(
            (held, place) =>
              between(place, a, b) !== between(after.indexOf(held), c, d),
          )
        )
          read = true;
      }
    was.splice(at, 0, ...was.splice(from, 1));
    this.workbook.moveSheet(from, at);
    if (read) this.workbook.requestFullCalculation();
  }

  /**
   * Every formula that may read a span of sheets. A chart is not among
   * them: Excel takes no such reference for one.
   */
  private *everyFormula(): IterableIterator<string> {
    for (const { worksheet } of this.sheets) {
      if (!worksheet) continue;
      yield* worksheet.formulaTexts();
      yield* worksheet.ruleFormulas();
    }
    for (const { formula } of this.workbook.definedNameEntries()) yield formula;
  }

  /** Sheets taken out here, whose parts go when the workbook is written. */
  private readonly removedSheets: SheetHandle[] = [];

  /**
   * Calls a sheet `to`, and points at it everything that named it: the
   * cell formulas of every sheet, their data validations, conditional
   * formats and links into the workbook, the defined names (the print
   * area and the print titles among them) and the charts.
   *
   * Nothing moves: a sheet keeps its place, so the window's chosen tab,
   * the `localSheetId` of every name and the calculation chain are
   * what they were. Refused, changing nothing, when another sheet is
   * called that (Excel tells sheet names apart without case), when the
   * name breaks Excel's rules, or when something that names the sheet
   * cannot be rewritten: a pivot table, an external link, the sheets'
   * `<extLst>` extensions or a table's column formula.
   */
  renameSheet(sheet: SheetHandle, to: string): void {
    const from = sheet.entry.name;
    const refuse = (why: string): never => {
      throw new WriteError(`cannot rename sheet "${from}": ${why}`);
    };
    validateSheetName(to);
    // Nothing to say differently: the file stays byte-for-byte.
    if (from === to) return;
    if (this.workbook.ns.strict)
      refuse('editing Strict OOXML workbooks is not supported');
    if (!sheet.worksheet) refuse('only worksheets can be renamed');
    if (
      this.sheets.some(
        (other) =>
          other !== sheet &&
          other.entry.name.toLowerCase() === to.toLowerCase(),
      )
    )
      refuse(`a sheet named "${to}" already exists`);
    const key = from.toLowerCase();
    const quoted = key.replace(/'/g, "''");
    const mentioned = ({ text, sheets }: Mentions) =>
      text.includes(`${key}!`) ||
      text.includes(`'${quoted}'!`) ||
      sheets.includes(key);
    if (
      this.structureParts.some(mentioned) ||
      [...this.pivotCaches.values()].some((cache) => mentioned(cache.mentions))
    )
      refuse(
        'a pivot table or a part xcelljs only keeps names it, and renaming would not rewrite that',
      );
    // A chart's references are rewritten, as a copy's are.
    const charts = new Map<string, string>();
    const rename = (formula: string) =>
      renameSheetReferences(formula, from, to, 'rename');
    for (const [part, chart] of this.charts) {
      if (!mentioned(chart.mentions)) continue;
      const text = copiedChartText(chart.text, rename);
      if (text !== chart.text) charts.set(part, text);
    }
    for (const other of this.sheets) {
      const why = other.worksheet?.checkSheetMentions(from);
      if (why) refuse(`on "${other.entry.name}", ${why}`);
    }
    for (const other of this.sheets) other.worksheet?.renameSheet(from, to);
    this.workbook.mapDefinedNames(rename);
    this.workbook.renameSheet(this.sheets.indexOf(sheet), to);
    for (const [part, text] of charts)
      this.charts.set(part, {
        partName: this.charts.get(part)!.partName,
        text,
        mentions: readMentions(text),
        changed: true,
      });
  }

  /**
   * Shows sheet `sheet` or hides it. That a workbook needs one that is
   * shown is asked as it is written (see {@link WorkbookPart.checkShown}).
   */
  setSheetState(sheet: SheetHandle, state: SheetState): void {
    checkSheetState(state);
    if (sheet.entry.state === state) return;
    if (this.workbook.ns.strict)
      throw new WriteError(
        `cannot change whether sheet "${sheet.entry.name}" is shown: editing Strict OOXML workbooks is not supported`,
      );
    sheet.entry.state = state;
  }

  /**
   * Why {@link renameTable} would refuse to call `table` `to`, or
   * `undefined`; nothing is changed either way. Said on its own so that a
   * caller putting several renames through can hear about all of them
   * before the first one goes in.
   */
  whyTableRenameIsStuck(table: TableModel, to: string): string | undefined {
    const wrong = whyExcelNameIsWrong(to, 'table name');
    if (wrong) return wrong;
    if (to === table.name && table.nameAttribute === undefined)
      return undefined;
    const key = to.toLowerCase();
    const names = [table.name, table.nameAttribute].filter(
      (n): n is string => n !== undefined,
    );
    const own = new Set(names.map((n) => n.toLowerCase()));
    const taken = this.takenTableNames();
    for (const name of own) taken.delete(name);
    if (taken.has(key))
      return `cannot rename table "${table.name}" to "${to}": another table or defined name is called that`;
    for (const name of names)
      if (
        // A pivot cache names the table it reads in one attribute; the
        // rest of what a part says is no reference to it.
        this.namedParts().some((p) => p.sources.includes(name.toLowerCase())) ||
        this.chartNames(name)
      )
        return `cannot rename table "${table.name}": a pivot table or chart may refer to it`;
    // Formulas name a table by its `displayName`; the other attribute is
    // only checked above, so that nothing else comes to be called that.
    for (const handle of this.sheets) {
      const reason = handle.worksheet?.checkTableRename(table.name, to);
      if (reason)
        return `cannot rename table "${table.name}": on "${handle.entry.name}", ${reason}`;
    }
    return undefined;
  }

  /**
   * Renames a table and every structured reference to it: cell formulas on
   * every sheet, the column formulas of every table, and defined names.
   * Refused, changing nothing, when the new name is taken or a part xcelljs
   * only preserves may name the table.
   */
  renameTable(table: TableModel, to: string): void {
    const why = this.whyTableRenameIsStuck(table, to);
    if (why) throw new WriteError(why);
    // Nothing to say differently: the part stays byte-for-byte.
    if (to === table.name && table.nameAttribute === undefined) return;
    const from = table.name;
    for (const handle of this.sheets) handle.worksheet?.renameTable(from, to);
    this.workbook.mapDefinedNames((formula) =>
      renameTableReferences(formula, from, to),
    );
  }

  /**
   * Why renaming this table's columns to `columns` — one name per column,
   * in order — would be refused, or `undefined`; nothing is changed
   * either way. {@link renameTableColumn} says the same of one column at
   * a time, and this says it of a whole set before the first one goes in.
   */
  whyTableColumnsAreStuck(
    table: TableModel,
    columns: readonly string[],
  ): string | undefined {
    // The name rules, and the columns one may not be called after.
    const wrong = whyColumnNamesAreWrong(columns);
    if (wrong) return wrong;
    const changed = table.columns.flatMap((from, at) =>
      columns[at] === from ? [] : [[from, columns[at]!] as const],
    );
    if (changed.length === 0) return undefined;
    const refuse = (from: string, reason: string) =>
      `cannot rename column "${from}" of table "${table.name}": ${reason}`;
    // A pivot cache reads a table's fields by name, and a chart by its
    // structured reference; neither follows a rename here.
    for (const name of [table.name, table.nameAttribute]
      .filter((n): n is string => n !== undefined)
      .map((n) => n.toLowerCase()))
      if (
        this.namedParts().some((p) => p.sources.includes(name)) ||
        this.chartNames(name)
      )
        return refuse(changed[0]![0], 'a pivot table or chart may read it');
    const names = [table.name.toLowerCase()];
    for (const [from, to] of changed)
      for (const handle of this.sheets) {
        const reason = handle.worksheet?.checkColumnRename(names, from, to);
        if (reason) return refuse(from, `on "${handle.entry.name}", ${reason}`);
      }
    return undefined;
  }

  /**
   * Names a table's column `to`, and every structured reference to it: cell
   * formulas on every sheet, the column formulas of every table and defined
   * names, as renaming one in Excel does (measured 2026-11-22). Refused,
   * changing nothing, when the name breaks Excel's rules or another column
   * of the table is called that, when a pivot table or chart may read the
   * table's columns by name, or when a formula that would be rewritten
   * holds markup xcelljs does not model.
   */
  renameTableColumn(
    table: TableModel,
    sheet: SheetHandle,
    from: string,
    to: string,
  ): void {
    const key = from.toLowerCase();
    const index = table.columns.findIndex((c) => c.toLowerCase() === key);
    const columns = [...table.columns];
    columns[index] = to;
    const why = this.whyTableColumnsAreStuck(table, columns);
    if (why) throw new WriteError(why);
    // A formula names a table by its `displayName`; another table may be
    // called what this one's `name` attribute says.
    const names = [table.name.toLowerCase()];
    for (const handle of this.sheets)
      handle.worksheet?.renameColumn(table, names, from, to, handle === sheet);
    this.workbook.mapDefinedNames((formula) =>
      renameColumnReferences(formula, names, from, to),
    );
  }

  /**
   * Resizes a table to `ref`, as Excel's Resize does (measured
   * 2026-11-22, 2026-11-23): the cells it lets go keep their values,
   * structured references to a column it takes off become `#REF!`, and a
   * totals row goes to the new last row with the workbook's references
   * following the cells it moves. `names` are the names of the columns it
   * takes in. Refused, changing nothing, when the sheet cannot follow it
   * or a pivot table or chart reads the table by column name.
   */
  resizeTable(
    table: TableModel,
    sheet: SheetHandle,
    ref: CellRange,
    names: readonly string[],
  ): void {
    const part = sheet.worksheet!;
    const refuse = (reason: string) => {
      throw new WriteError(`cannot resize table "${table.name}": ${reason}`);
    };
    const reason = part.checkTableResize(table, ref);
    if (reason) refuse(reason);
    // A totals row goes to the new last row and the cells between go one
    // row the other way (measured 2026-11-23), inside the table's columns.
    const move = part.tableResizeMove(table, ref);
    if (move) this.checkTotalsMove(move, sheet, refuse);
    const cut = part.tableResizeCut(table, ref);
    const cuts = cut ? [cut] : [];
    if (cut) {
      // A pivot cache reads a table's fields by name. Either name may be
      // the one it says, and refusing too often is the safe side.
      for (const name of [table.name, table.nameAttribute]
        .filter((n): n is string => n !== undefined)
        .map((n) => n.toLowerCase()))
        if (
          this.namedParts().some((p) => p.sources.includes(name)) ||
          this.chartNames(name)
        )
          refuse('a pivot table or chart may read a column it would take off');
      for (const other of this.sheets) {
        const why = other.worksheet?.checkColumnReferences(cuts);
        if (why) refuse(`on "${other.entry.name}": ${why}`);
      }
    }
    // References to the columns it takes off become #REF!, read while the
    // table still has them (as a column delete does).
    if (cuts.length > 0) {
      for (const other of this.sheets)
        other.worksheet?.dropColumnReferences(cuts, other.worksheet === part);
      this.workbook.mapDefinedNames((formula) =>
        dropColumnReferences(formula, cuts),
      );
    }
    if (move) {
      const scope = this.moveScope(sheet);
      // A shared formula is read from its anchor, which the move takes to
      // another row: each cell of one says what it says on its own first,
      // as a row or column edit does. Only the groups the move touches —
      // a group elsewhere on the sheet keeps its `si` and its range.
      part.expandSharedFormulas(part.sharedGroupsInBlock(move));
      part.moveBlockCells(move);
      for (const other of this.sheets)
        other.worksheet?.moveBlockFormulas(move, scope(other === sheet));
      this.workbook.mapDefinedNames((formula) =>
        moveBlockFormula(formula, move, scope(false)),
      );
    }
    part.resizeTable(table, ref, names);
  }

  /** Where references point while a block move runs on `sheet`. */
  private moveScope(sheet: SheetHandle): (own: boolean) => ShiftScope {
    const order = this.sheets.map((s) => s.entry.name);
    return (own: boolean) => ({ sheet: sheet.entry.name, own, order });
  }

  /**
   * Refuses a totals row move the workbook cannot follow; nothing is
   * changed. A chart or pivot table reading the sheet is refused whole:
   * xcelljs moves their references only for row and column edits.
   */
  private checkTotalsMove(
    move: BlockMove,
    sheet: SheetHandle,
    refuse: (reason: string) => never,
  ): void {
    const scope = this.moveScope(sheet);
    const key = sheet.entry.name.toLowerCase();
    const quoted = key.replace(/'/g, "''");
    const mentioned = ({ text, sheets }: Mentions) =>
      text.includes(`${key}!`) ||
      text.includes(`'${quoted}'!`) ||
      sheets.includes(key);
    const reads =
      this.structureParts.some(mentioned) ||
      [...this.charts.values()].some((chart) => mentioned(chart.mentions)) ||
      [...this.pivotCaches.values()].some((cache) =>
        mentioned(cache.mentions),
      ) ||
      [...this.pivotTables.values()].some(
        (table) => table.sheet === sheet.partName,
      );
    if (reads)
      refuse(
        'a chart or pivot table reads the sheet, which cannot follow the cells its totals row would move',
      );
    for (const other of this.sheets) {
      const why = other.worksheet?.checkBlockMove(move, scope(other === sheet));
      if (why) refuse(`on "${other.entry.name}", ${why}`);
    }
    // A reference that cannot move is found before anything changes.
    for (const { formula } of this.workbook.definedNameEntries())
      moveBlockFormula(formula, move, scope(false));
  }

  /**
   * Whether a chart of the workbook may read the table `name`: a chart's
   * references follow an edit of the cells they read, but xcelljs does not
   * rewrite a table name in one, so a rename it cannot follow is refused.
   * Chart kinds xcelljs does not read (chartex) are searched with it. Only
   * the `<f>` elements it reads its data with are searched: a series name
   * or a cached category label of the same text is no reference.
   */
  private chartNames(name: string): boolean {
    const parts = [
      ...this.structureParts,
      ...[...this.charts.values()].map((chart) => chart.mentions),
    ];
    return parts.some(({ formulas }) =>
      formulas.some((formula) => mentionsTable(formula, name)),
    );
  }

  private namedParts(): Mentions[] {
    return [
      ...this.structureParts,
      ...[...this.pivotCaches.values()].map((cache) => cache.mentions),
    ];
  }

  /**
   * Inserts (`count > 0`) or deletes rows or columns on a sheet, moving what points at
   * them across the workbook: cells, formulas on every sheet, merges, the
   * autofilter and defined names. Refused, changing nothing, when something
   * that cannot follow yet would be affected.
   */
  shiftAxis(
    sheet: SheetHandle,
    edit: AxisEdit,
    what = edit.count > 0 ? 'insert' : 'delete',
    copied = false,
  ): void {
    const part = sheet.worksheet!;
    const name = sheet.entry.name;
    const refuse = (reason: string) => {
      throw new WriteError(
        `cannot ${what} ${axisNoun(edit)} on "${name}": ${reason}`,
      );
    };
    if (this.workbook.ns.strict)
      refuse('editing Strict OOXML workbooks is not supported');
    const order = this.sheets.map((s) => s.entry.name);
    const scope = (own: boolean) => ({ sheet: name, own, order });
    const reason = part.checkEdit(edit, scope(true));
    if (reason) refuse(reason);
    // A table whose rows all go takes nothing others still refer to.
    for (const table of part.removedTables(edit, scope(true))) {
      const where = this.tableReference(table, part, () => true);
      if (where)
        refuse(
          `it would delete table "${table.name}", and ${where} refers to it`,
        );
      // A pivot cache takes its data from a table by name.
      const key = table.name.toLowerCase();
      if (this.namedParts().some((p) => p.text.split('\n').includes(key)))
        refuse(
          `it would delete table "${table.name}", and a pivot table or chart may refer to it`,
        );
    }
    // A table losing columns changes the fields a pivot cache reads by name.
    const cuts = part.tableCuts(edit, scope(true));
    for (const { table } of cuts) {
      const key = table.name.toLowerCase();
      if (this.namedParts().some((p) => p.text.split('\n').includes(key)))
        refuse(
          `it would delete columns of table "${table.name}", and a pivot table or chart may refer to it`,
        );
    }
    for (const other of this.sheets) {
      const reason = other.worksheet?.checkColumnReferences(cuts);
      if (reason) refuse(`on "${other.entry.name}": ${reason}`);
    }
    const key = name.toLowerCase();
    const quoted = key.replace(/'/g, "''");
    // A pivot cache xcelljs cannot read names the sheet in
    // `<worksheetSource sheet="…">`, and a chart kind it does not read in a
    // reference of its own.
    const mentioned = ({ text, sheets }: Mentions) =>
      text.includes(`${key}!`) ||
      text.includes(`'${quoted}'!`) ||
      sheets.includes(key);
    if (this.structureParts.some(mentioned))
      refuse(
        `a chart or pivot table refers to it, which cannot follow ${axisNoun(edit)} yet`,
      );
    // A chart's references move with the cells they read, worked out
    // before anything changes (see {@link charts}). One that names
    // neither the sheet nor a span of sheets is left unread.
    const charts = new Map<string, string>();
    for (const [key, chart] of this.charts) {
      // A pivot chart names the pivot it draws with the workbook's own
      // file name before the sheet (`[Book.xlsx]Report!PT1`), which is no
      // sheet name `mentions` reads when the two are quoted together.
      if (chart.text.includes('pivotSource')) {
        let draws = false;
        // One that cannot be read is left to the search of its text.
        try {
          draws = drawsPivotOf(chart.text, name);
        } catch {
          /* empty */
        }
        if (draws)
          refuse(
            `a chart of the workbook draws a pivot table of it, which cannot follow ${axisNoun(edit)} yet`,
          );
      }
      if (!mentioned(chart.mentions) && !/:[^:!\n]*!/.test(chart.mentions.text))
        continue;
      let moved;
      try {
        moved = shiftChartText(chart.text, edit, scope(false));
      } catch (error) {
        return refuse(
          `a chart of the workbook cannot follow it (${(error as Error).message})`,
        );
      }
      if (mentioned(moved.rest))
        refuse(
          `a chart of the workbook names it apart from its references, which cannot follow ${axisNoun(edit)} yet`,
        );
      // Excel caches the copies' values as the points a grown reference
      // reads; xcelljs writes no cached point of its own yet (see
      // {@link shiftChartText}).
      if (copied && moved.grew)
        refuse(
          `a chart of the workbook reads over the copies, whose cached points cannot follow them yet`,
        );
      if (moved.text !== chart.text) charts.set(key, moved.text);
    }
    // A pivot cache reads a range of the edited sheet, and a pivot table
    // sits on cells of it, both worked out before anything changes.
    const pivots = new Map<string, string>();
    for (const [key, cache] of this.pivotCaches) {
      if (!mentioned(cache.mentions)) continue;
      const moved = shiftPivotCacheText(cache.text, edit, name);
      if (mentioned(moved.rest))
        refuse(
          `a pivot cache of the workbook names it apart from the range it reads, which cannot follow ${axisNoun(edit)} yet`,
        );
      if (moved.text !== cache.text) pivots.set(key, moved.text);
    }
    for (const [key, table] of this.pivotTables) {
      if (table.sheet !== sheet.partName) continue;
      const moved = shiftPivotTableText(table.text, edit);
      if ('refusal' in moved) refuse(moved.refusal);
      else if (moved.text !== table.text) pivots.set(key, moved.text);
    }
    for (const other of this.sheets) {
      if (other === sheet || !other.worksheet) continue;
      if (other.worksheet.extensionsMention(name))
        refuse(
          `the Excel 2010 rules of "${other.entry.name}" refer to it, which cannot follow ${axisNoun(edit)} yet`,
        );
      const rules = other.worksheet.checkRules(edit, scope(false));
      if (rules) refuse(`on "${other.entry.name}": ${rules}`);
    }
    // References that cannot move (spanning sheets) are found before
    // anything changes.
    for (const other of this.sheets)
      for (const formula of other.worksheet?.formulaTexts() ?? [])
        shiftFormula(formula, edit, scope(other === sheet));
    for (const { formula } of this.workbook.definedNameEntries())
      shiftFormula(formula, edit, scope(false));

    // References to deleted table columns become #REF!, read where the
    // tables still are.
    if (cuts.length > 0) {
      for (const other of this.sheets)
        other.worksheet?.dropColumnReferences(cuts, other === sheet);
      this.workbook.mapDefinedNames((formula) =>
        dropColumnReferences(formula, cuts),
      );
    }
    part.expandSharedFormulas();
    for (const other of this.sheets)
      if (other !== sheet && other.worksheet?.sharedFormulasMention(name))
        other.worksheet.expandSharedFormulas();
    const filtered = part.section('autoFilter') !== undefined;
    part.shiftAxis(edit);
    // A form control is drawn over cells and names the cell it is linked
    // to, on its own sheet or another's.
    for (const other of this.sheets) {
      const worksheet = other.worksheet;
      if (!worksheet) continue;
      const own = other === sheet;
      const move = (formula: string) => shiftFormula(formula, edit, scope(own));
      worksheet.shiftControls(edit, move, own);
      const sources = this.controlSources.get(other.partName);
      if (!sources) continue;
      this.controlSources.set(
        other.partName,
        sources.map((source) => {
          const text = controlPropertiesWith(source.text, move);
          if (text !== source.text)
            this.changedControls.set(source.partName, text);
          return { ...source, text };
        }),
      );
    }
    for (const other of this.sheets) {
      other.worksheet?.shiftFormulas(edit, scope(other === sheet));
      other.worksheet?.shiftRules(edit, scope(other === sheet));
    }
    this.workbook.mapDefinedNames((formula) =>
      shiftFormula(formula, edit, scope(false)),
    );
    for (const [key, text] of charts)
      this.charts.set(key, {
        partName: this.charts.get(key)!.partName,
        text,
        mentions: readMentions(text),
        changed: true,
      });
    for (const [key, text] of pivots) {
      const cache = this.pivotCaches.get(key);
      if (cache) {
        this.pivotCaches.set(key, {
          ...cache,
          text,
          mentions: readMentions(text),
          changed: true,
        });
        continue;
      }
      this.pivotTables.set(key, {
        ...this.pivotTables.get(key)!,
        text,
        changed: true,
      });
    }
    // A deleted autofilter takes its hidden name.
    if (filtered && part.section('autoFilter') === undefined)
      this.workbook.setFilterDatabase(this.sheets.indexOf(sheet), undefined);
  }

  /**
   * Inserts copies of rows or columns `from` to `from + edit.count - 1`
   * before `edit.at`, as Excel's Insert Copied Cells does: the insert moves
   * everything as {@link shiftAxis} does, then the copies read their
   * formulas from where the originals are now. Refused, changing nothing,
   * when the insert is, or when the originals hold what copying cannot
   * carry yet.
   */
  copyAxis(sheet: SheetHandle, edit: AxisEdit, from: number): void {
    const part = sheet.worksheet!;
    const what = `insert copied`;
    const reason = part.checkCopy(
      edit.axis,
      from,
      from + edit.count - 1,
      edit.at,
      {
        sheet: sheet.entry.name,
        own: true,
        order: this.sheets.map((s) => s.entry.name),
      },
    );
    const refuse = (why: string) => {
      throw new WriteError(
        `cannot ${what} ${axisNoun(edit)} on "${sheet.entry.name}": ${why}`,
      );
    };
    if (reason) refuse(reason);
    // A form control on the copies gets properties of its own, copied from
    // the part the original reads.
    for (const control of part.planControlCopies(
      edit.axis,
      from,
      from + edit.count - 1,
    )) {
      const what = `the form control ${JSON.stringify(control.name)}`;
      const source = this.controlsOf(sheet).find(
        (one) => one.relationshipId === control.relationshipId,
      );
      if (!source) refuse(`${what} has no properties part to copy`);
      if (this.pkg.has(relationshipsPartFor(source!.partName)))
        refuse(
          `${what} relates to other parts, which copying cannot carry yet`,
        );
      const why = controlPropertiesRefusal(source!.text);
      if (why) refuse(why);
    }
    // Excel makes the copies a pivot table of their own, which xcelljs
    // cannot write yet; copying its cells alone would say something else.
    for (const table of this.pivotTables.values())
      if (
        table.sheet === sheet.partName &&
        pivotOn(table.text, edit.axis, from, from + edit.count - 1)
      )
        refuse(
          'the copies hold a pivot table, which Excel copies as a pivot table of its own',
        );
    const copies = this.tableCopies(
      part.wholeTables(edit.axis, from, from + edit.count - 1),
    );
    if (typeof copies === 'string') refuse(copies);
    this.shiftAxis(sheet, edit, what, true);
    const first = edit.at <= from ? from + edit.count : from;
    const plans = copies as {
      name: string;
      copy: { name: string; id: number };
    }[];
    part.pasteAxis(
      edit.axis,
      first,
      edit.count,
      edit.at,
      new Map(plans.map((p) => [p.name, p.copy.name])),
      this.metadata?.copiedValues(),
    );
    const d = edit.at - first;
    part.copyTables(
      plans.map((plan) => {
        const partName = this.newTablePartName();
        // Claimed before the next one is named.
        const target = relativeTarget(sheet.partName, partName);
        return { ...plan, partName, target };
      }),
      edit.axis === 'row' ? d : 0,
      edit.axis === 'col' ? d : 0,
    );
    this.copyControls(sheet, edit.axis, first, first + edit.count - 1, d);
  }

  /**
   * The form control parts a sheet relates to, as they stand now. Every
   * sheet read or copied has a list, empty when it relates to none.
   */
  private controlsOf(sheet: SheetHandle): ControlSource[] {
    return this.controlSources.get(sheet.partName)!;
  }

  /**
   * Puts a form control on the copies for each one the copied rows or
   * columns are drawn over, as Excel's paste does: the copy gets a shape
   * and properties of its own, reading what the original reads now.
   */
  private copyControls(
    sheet: SheetHandle,
    axis: AxisEdit['axis'],
    first: number,
    last: number,
    d: number,
  ): void {
    const part = sheet.worksheet!;
    const copied = part.planControlCopies(axis, first, last);
    if (copied.length === 0) return;
    const sources = this.controlsOf(sheet);
    const added: ControlSource[] = [];
    const plans = copied.map((from) => {
      const source = sources.find(
        (s) => s.relationshipId === from.relationshipId,
      );
      const partName = this.freePartName(
        'ctrlProps',
        (n) => `/xl/ctrlProps/ctrlProp${n}.xml`,
      );
      const relationshipId = part.takeRelationshipId();
      const text = source!.text;
      this.copiedTexts.push({
        partName,
        text,
        contentType: CTRLPROP_CONTENT_TYPE,
        relationships: [],
      });
      // The copy is a source of its own, so a copy of it finds its text.
      added.push({ relationshipId, partName, text });
      return {
        from,
        relationshipId,
        target: relativeTarget(sheet.partName, partName),
      };
    });
    part.copyControls(axis, d, plans);
    this.controlSources.set(sheet.partName, [...sources, ...added]);
  }

  /**
   * The names and ids of copies of `tables`, as Excel gives them, or why
   * they cannot be had. Excel takes the first table id no table of the
   * workbook has for what it copies, and gives each copy the next free one
   * after it; the copy's name is the table's with that number after it
   * (after `_` when the name has three characters or fewer, as `T_3`, so
   * it does not read as a cell). A name some table or defined name has is
   * refused (Excel's choice then is not known).
   */
  private tableCopies(
    tables: readonly TableModel[],
  ): { name: string; copy: { name: string; id: number } }[] | string {
    if (tables.length === 0) return [];
    const used = new Set(this.allTables().map((t) => t.id));
    let next = 0;
    const free = () => {
      do next++;
      while (used.has(next));
      return next;
    };
    free();
    const taken = this.takenTableNames();
    const copies = [];
    for (const table of tables) {
      const id = free();
      const name = `${table.name}${table.name.length <= 3 ? '_' : ''}${id}`;
      if (taken.has(name.toLowerCase()) || name.length > MAX_TABLE_NAME_LENGTH)
        return `the copy of table "${table.name}" would be named "${name}", which ${name.length > MAX_TABLE_NAME_LENGTH ? 'is too long' : 'another table or a defined name has'}`;
      taken.add(name.toLowerCase());
      copies.push({ name: table.name, copy: { name, id } });
    }
    return copies;
  }

  /** What a sheet's new pictures need: part names. */
  drawingContext(sheet: SheetHandle): DrawingContext {
    return {
      newPart: (kind, extension) => {
        const partName = this.freePartName(kind, (n) =>
          kind === 'drawing'
            ? `/xl/drawings/drawing${n}.xml`
            : `/xl/media/image${n}.${extension}`,
        );
        return { partName, target: relativeTarget(sheet.partName, partName) };
      },
    };
  }

  /**
   * An image part, written only where the package has none of that name:
   * the bytes of one already there are its own picture's. Its content
   * type is named only where the package's own default differs.
   */
  private putImage([partName, data, contentType]: [
    string,
    Uint8Array,
    string,
  ]): void {
    if (this.pkg.has(partName)) return;
    this.pkg.setPart(
      partName,
      data,
      this.pkg.contentTypeOf(partName) === contentType
        ? undefined
        : contentType,
    );
  }

  /** The parts of the package, in the order it holds them. */
  get partNames(): string[] {
    return this.pkg.partNames;
  }

  /**
   * What the package says a part holds: `undefined` for a part it does
   * not hold (one a sheet has only claimed, say), and `''` for one it
   * holds without saying what is in it.
   */
  partType(partName: string): string | undefined {
    if (!this.pkg.has(partName)) return undefined;
    return this.pkg.contentTypeOf(partName) ?? '';
  }

  /** The bytes of a part the package holds, or `undefined` for one it does not. */
  async partData(partName: string): Promise<Uint8Array | undefined> {
    // A copy of its own: the package may be holding those very bytes,
    // and what a caller does with them is not to reach the file.
    if (!this.pkg.has(partName)) return undefined;
    return new Uint8Array(await this.pkg.read(partName));
  }

  /** A picture's image bytes, or `undefined` when its part is missing. */
  async imageData(
    image: Uint8Array | string | undefined,
  ): Promise<Uint8Array | undefined> {
    // A copy of an image added here, so changing it changes nothing stored.
    if (typeof image !== 'string') return image && new Uint8Array(image);
    return this.pkg.has(image) ? this.pkg.read(image) : undefined;
  }

  /** What a sheet's new notes need: part names and shape-id blocks. */
  noteContext(sheet: SheetHandle): NoteContext {
    return {
      newPart: (kind) => {
        const partName = this.freePartName(kind, (n) =>
          kind === 'comments'
            ? `/xl/comments${n}.xml`
            : `/xl/drawings/vmlDrawing${n}.vml`,
        );
        return { partName, target: relativeTarget(sheet.partName, partName) };
      },
      allocateBlock: () => this.allocateShapeBlock(),
    };
  }

  /** A shape-id block no VML drawing of the workbook uses. */
  private allocateShapeBlock(): number {
    let block = 1;
    while (this.shapeBlocks.has(block)) block++;
    this.shapeBlocks.add(block);
    return block;
  }

  /** @internal For tests: the workbook relationships part name. */
  get workbookRelationshipsName(): string {
    return relationshipsPartFor(this.workbookName);
  }
}

// Control characters, U+FFFE/U+FFFF and lone surrogates: XML cannot carry them.
const INVALID_SHEET_NAME_CHARS = new RegExp(
  // eslint-disable-next-line no-control-regex -- control characters are what is refused
  '[\\u0000-\\u001F\\u007F\\uFFFE\\uFFFF]|[\\uD800-\\uDBFF](?![\\uDC00-\\uDFFF])|(?<![\\uD800-\\uDBFF])[\\uDC00-\\uDFFF]',
);

/** The relationships a sheet may have to be copied (see {@link SpreadsheetDocument.copySheet}). */
const COPIED_RELATIONSHIPS = new Set([
  HYPERLINK_RELATIONSHIP,
  TABLE_RELATIONSHIP,
  COMMENTS_RELATIONSHIP,
  VML_RELATIONSHIP,
  DRAWING_RELATIONSHIP,
  CTRLPROP_RELATIONSHIP,
  PIVOT_TABLE_RELATIONSHIP,
  // A sheet relates to an image of its own only for the picture behind
  // its cells; the copy shows the same part.
  IMAGE_RELATIONSHIP,
]);

/** Excel's sheet name rules. Breaking them makes Excel repair the file (exceljs#2184). */
export function validateSheetName(name: string): void {
  if (typeof name !== 'string')
    throw new WriteError(`a sheet name is text, not ${typeof name}`);
  if (name.length === 0 || name.trim().length === 0)
    throw new WriteError('sheet name is empty');
  if (name.length > 31)
    throw new WriteError(`sheet name "${name}" is longer than 31 characters`);
  if (INVALID_SHEET_NAME_CHARS.test(name))
    throw new WriteError(
      `sheet name ${JSON.stringify(name)} contains a control or invalid character`,
    );
  if (/[\\/?*[\]:]/.test(name))
    throw new WriteError(`sheet name "${name}" contains one of \\ / ? * [ ] :`);
  if (name.startsWith("'") || name.endsWith("'"))
    throw new WriteError(
      `sheet name "${name}" starts or ends with an apostrophe`,
    );
  if (name.toLowerCase() === 'history')
    throw new WriteError('"History" is reserved by Excel');
}

/**
 * The drawing parts a sheet relates to, with their relationships, for
 * its pictures. `skipUnreadable` leaves out a part whose bytes are no
 * text xcelljs reads, for a reader that only looks (see
 * {@link readTableSources}); `withCharts: false` leaves the chart parts
 * unread, which only a copy of the sheet needs.
 */
export async function readDrawingSources(
  pkg: OpcPackage,
  sheetPart: string,
  relationships: readonly Relationship[],
  options: { skipUnreadable?: boolean; withCharts?: boolean } = {},
): Promise<DrawingSource[]> {
  const { skipUnreadable = false, withCharts = true } = options;
  const read = async (name: string): Promise<string | undefined> => {
    try {
      return await pkg.readText(name);
    } catch (error) {
      if (!skipUnreadable) throw error;
      return undefined;
    }
  };
  const sources: DrawingSource[] = [];
  for (const relationship of relationships) {
    if (!isType(relationship, 'drawing')) continue;
    const partName = pkg.targetOf(sheetPart, relationship);
    if (!partName || !pkg.has(partName)) continue;
    // Its relationships are read as text too, and a drawing whose own
    // `.rels` cannot be read is one whose pictures cannot be placed.
    let own;
    try {
      own = await pkg.relationships(partName);
    } catch (error) {
      if (!skipUnreadable) throw error;
      continue;
    }
    const targets = new Map<string, string>();
    for (const r of own) {
      const target = pkg.targetOf(partName, r);
      if (target) targets.set(r.id, target);
    }
    const charts: ChartSource[] = [];
    if (withCharts)
      for (const r of own) {
        if (r.type !== CHART_RELATIONSHIP) continue;
        const chartPart = targets.get(r.id);
        if (!chartPart || !pkg.has(chartPart)) continue;
        charts.push({
          relationshipId: r.id,
          partName: chartPart,
          text: await pkg.readText(chartPart),
          relationships: (await pkg.relationships(chartPart)).map((own) => ({
            relationship: own,
            part: pkg.targetOf(chartPart, own),
          })),
        });
      }
    const text = await read(partName);
    if (text === undefined) continue;
    sources.push({
      relationshipId: relationship.id,
      partName,
      text,
      relationships: own,
      targets,
      ...(withCharts ? { charts } : {}),
    });
  }
  return sources;
}

/** The comments and VML parts a sheet relates to, for its notes. */
export async function readNoteSources(
  pkg: OpcPackage,
  sheetPart: string,
  relationships: readonly Relationship[],
  skipUnreadable = false,
): Promise<NoteSources> {
  let comments: PartSource | undefined;
  const drawings: PartSource[] = [];
  for (const relationship of relationships) {
    const isComments = isType(relationship, 'comments');
    if (!isComments && !isType(relationship, 'vmlDrawing')) continue;
    const partName = pkg.targetOf(sheetPart, relationship);
    if (!partName || !pkg.has(partName) || (isComments && comments)) continue;
    let text;
    try {
      text = await pkg.readText(partName);
    } catch (error) {
      // As for the tables: a reader that only looks loses this part
      // rather than the sheet (see {@link readTableSources}).
      if (!skipUnreadable) throw error;
      continue;
    }
    const source = { relationshipId: relationship.id, partName, text };
    if (isComments) comments = source;
    else drawings.push(source);
  }
  return {
    ...(comments ? { comments } : {}),
    drawings,
    threaded: relationships.some(
      (r) => r.type === THREADED_COMMENT_RELATIONSHIP,
    ),
  };
}

/** The form control parts a sheet relates to, read so a copy can get its own. */
async function readControlSources(
  pkg: OpcPackage,
  sheetPart: string,
  relationships: readonly Relationship[],
): Promise<ControlSource[]> {
  const sources: ControlSource[] = [];
  for (const relationship of relationships) {
    if (relationship.type !== CTRLPROP_RELATIONSHIP) continue;
    const partName = pkg.targetOf(sheetPart, relationship);
    if (!partName || !pkg.has(partName)) continue;
    sources.push({
      relationshipId: relationship.id,
      partName,
      text: await pkg.readText(partName),
    });
  }
  return sources;
}

/**
 * The table parts a sheet relates to, read so names and ids can be
 * checked. A part whose bytes are no text xcelljs reads (UTF-16, say)
 * stops the read, because what the document cannot read it cannot write
 * again either — unless `skipUnreadable`, for a reader that only looks
 * and would otherwise lose the rest of the sheet with it.
 */
export async function readTableSources(
  pkg: OpcPackage,
  sheetPart: string,
  relationships: readonly Relationship[],
  skipUnreadable = false,
): Promise<TableSource[]> {
  const sources: TableSource[] = [];
  for (const relationship of relationships) {
    if (!isType(relationship, 'table')) continue;
    const partName = pkg.targetOf(sheetPart, relationship);
    if (!partName || !pkg.has(partName)) continue;
    let text;
    try {
      text = await pkg.readText(partName);
    } catch (error) {
      if (!skipUnreadable) throw error;
      continue;
    }
    sources.push({ relationshipId: relationship.id, partName, text });
  }
  return sources;
}
