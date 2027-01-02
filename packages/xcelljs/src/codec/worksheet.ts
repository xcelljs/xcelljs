import type { CellRange } from '../model/address';
import type { DateSystem } from '../model/date';
import type { CellValue, FormulaValue } from '../model/value';
import type { Relationship } from '../opc';
import type { TagSpan, XmlAttribute } from '../xml';
import type { Edit } from '../xml';
import type { SheetSection } from './sections';
import type { SharedStringsPart } from './shared-strings';
import type { StylesPart } from './styles';

import {
  MAX_COLUMNS,
  MAX_ROWS,
  columnName,
  formatAddress,
  formatRange,
  parseAddress,
  parseRange,
  rangeContains,
} from '../model/address';
import { parseIsoDate, serialToDate } from '../model/date';
import {
  type AxisEdit,
  type BlockMove,
  type ShiftScope,
  axisNoun,
  blockMeetsRule,
  moveBlockFormula,
  refusalOf,
  shiftFormula,
  shiftIndex,
  shiftRange,
  topLeft,
  translateFormula,
} from '../model/shift';
import { EMPTY } from '../model/value';
import { SpreadsheetError, WriteError, XcellError } from '../util/errors';
import { MAX_NAMESPACES, SaxParser, XML_DECLARATION } from '../xml';
import { splice } from '../xml';
import { getAttribute, isTrue, withAttribute } from './attributes';
import { SheetBackground } from './background';
import {
  breaksElement,
  breaksReachAll,
  breaksRefusal,
  holdsBreaks,
  shiftBreaks,
} from './breaks';
import { CellEncoder, formatAttributes } from './cells';
import {
  cfExtensionList,
  cfExtensionsRefusal,
  cfExtensionsRest,
  copyCfExtensions,
  shiftCfExtensions,
  shrinkCfExtensions,
} from './cf-extensions';
import {
  type ColumnRange,
  Columns,
  type ColumnsEntry,
  FALLBACK_COLUMN_WIDTH,
  type KeptMarkup,
} from './columns';
import { ConditionalFormats, type ExtendedRule } from './conditional-formats';
import {
  CTRLPROP_RELATIONSHIP,
  type CopiedControl,
  controlAnchorEdits,
  controlAnchorsRefusal,
  controlHoldersRefusal,
  controlsCopied,
  holdsControls,
  nextControlNumber,
  withControlCopies,
} from './controls';
import {
  type DrawingContext,
  type DrawingSource,
  SheetDrawing,
} from './drawing';
import { filterHasExtensions, shiftAutoFilter } from './filters';
import { Hyperlinks } from './hyperlinks';
import { type MergeSource, Merges } from './merges';
import { unsignedInt } from './metadata';
import { readMentions, withoutNumber } from './names';
import {
  NS_MAIN,
  NS_MAIN_STRICT,
  NS_MARKUP_COMPATIBILITY,
  NS_RELATIONSHIPS,
  NS_X14AC,
  Spelling,
  X14AC_PREFIX,
  bind,
  hasProcessContent,
  isCompatibilityMarkup,
} from './namespace';
import { type NoteContext, type NoteSources, SheetNotes } from './notes';
import { overlaps, rangesOf } from './ranges';
import { RelationshipIds } from './relationship-ids';
import { RowMap } from './row-map';
import { Scope } from './scope';
import { WORKSHEET_ORDER, insertionPoint, sectionEdit } from './sections';
import { parseStringItem } from './shared-strings';
import {
  dropSheetReferences,
  mentionsSheet,
  renameSheetReferences,
} from './sheet-copy';
import { readAutoFilter } from './sheet-settings';
import {
  copySparklines,
  dropSparklineSheet,
  shiftSparklines,
  sparklineEdits,
  sparklineFormulas,
  sparklinesMeet,
  sparklinesRefusal,
  sparklinesRest,
} from './sparklines';
import { copySqrefs, shiftSqrefs, sqrefsRefusal } from './sqrefs';
import { setAttribute } from './styles';
import {
  SheetTables,
  type TableCut,
  type TableFill,
  type TableModel,
  type TableSource,
  dropColumnReferences,
  mentionsOwnTable,
  renameColumnReferences,
  renameTableReferences,
} from './tables';
import { opened } from './tag';
import {
  validationExtensions,
  validationExtensionsRest,
} from './validation-extensions';
import { Validations } from './validations';
import { movedAnchorCells } from './vml';
import { decodeXstring } from './xstring';

/** Nothing more to bind: the scope in hand already holds it. */
const NO_ATTRIBUTES: readonly XmlAttribute[] = [];

export { MAX_STRING_LENGTH } from './cells';

export interface CellRecord {
  value: CellValue;
  /** Index into the styles part's `cellXfs`. */
  style: number;
  /**
   * `<c>` attributes other than `r`, `s` and `t` (for example `ph`, namespace
   * declarations), exactly as written. Kept across edits, except `cm` and
   * `vm`, which point at metadata of the old value.
   */
  attributes?: XmlAttribute[];
  /**
   * `<f>` attributes xcelljs does not model (`ca`, `aca`, data-table `t`/`ref`,
   * …). They belong to the formula, so they go when the value changes.
   */
  formulaAttributes?: XmlAttribute[];
  /**
   * Comments inside `<f>`, as written: those before the formula text and
   * those after it. They are no element of the formula, so they survive it
   * being rewritten (a rename, a row edit); one that sat in the middle of
   * the text is then written after it, its place having gone with the text
   * it sat in. Like {@link formulaAttributes} they belong to the formula,
   * so they go when the value changes.
   */
  formulaComments?: { before: string; after: string };
  /**
   * The original markup inside `<f>`, with the formula text it held, kept
   * when that markup holds a comment. While the formula is still that text
   * it is written back exactly as it was read, so a comment in the middle
   * of a formula stays where it was. {@link formulaComments} takes over
   * once the text is rewritten.
   */
  formulaXml?: { formula: string; raw: string };
  /**
   * The original `<is>` markup of an inline string, so phonetic runs and
   * anything unmodelled survive. Only present while the value is unchanged.
   */
  inlineXml?: string;
  /** Child elements xcelljs does not model (e.g. `extLst`), as raw markup. */
  extra?: string;
}

export interface RowRecord {
  /** `<row>` attributes other than `r` and `spans` (height, hidden, outline level, …). */
  attributes: XmlAttribute[];
  readonly cells: Map<number, CellRecord>;
  extra?: string;
}

/** Shared parts a sheet's cells refer to. */
export interface SheetContext {
  readonly sharedStrings: SharedStringsPart | undefined;
  readonly styles: StylesPart;
  readonly dateSystem: DateSystem;
  /** `cm` values that mark dynamic array formulas (from `metadata.xml`). */
  readonly dynamicArrays?: ReadonlySet<string>;
  /** The `cm` value to write on a dynamic array formula. */
  readonly dynamicArray?: () => number;
}

/**
 * The namespaces of a row that the cells it leaves to the one going on with it
 * may be written with. One element cannot bind a prefix to two of them, and
 * giving the cells a prefix of their own would write anew what is kept as it is.
 */
function stillDeclared(
  index: number,
  before: RowRecord,
  row: RowRecord,
  outer: ReadonlyMap<string, string>,
): XmlAttribute[] {
  const ahead = declarationsOf(before);
  const here = declarationsOf(row);
  const check = (name: string, uri: string, other: string | undefined) => {
    if (other !== undefined && other !== uri)
      throw new SpreadsheetError(
        `row ${index} is written twice, with ${name} for two namespaces`,
      );
  };
  const above = (name: string) => outer.get(name.slice('xmlns:'.length));
  for (const [name, uri] of here)
    check(name, uri, ahead.get(name) ?? above(name));
  const kept: XmlAttribute[] = [];
  for (const [name, value] of ahead) {
    const other = here.get(name) ?? above(name);
    check(name, value, other);
    if (other === undefined) kept.push({ name, value });
  }
  // More than a parser takes would be a file nothing reads again.
  if (kept.length > 0 && outer.size + here.size + kept.length > MAX_NAMESPACES)
    throw new SpreadsheetError(
      `row ${index} is written twice, with more than ${MAX_NAMESPACES} namespaces`,
    );
  return kept;
}

function declarationsOf(row: RowRecord): Map<string, string> {
  const declared = new Map<string, string>();
  for (const { name, value } of row.attributes)
    if (name === 'xmlns' || name.startsWith('xmlns:'))
      declared.set(name, value);
  return declared;
}

/**
 * A row the file writes again, as Excel reads one: the cells of both, the later
 * of a cell in both, and the height and the like of the later alone, even when
 * it says none (16.118, macOS, 2026-12-28).
 */
function goingOn(
  index: number,
  before: RowRecord,
  row: RowRecord,
  outer: ReadonlyMap<string, string>,
): RowRecord {
  const declared = stillDeclared(index, before, row, outer);
  for (const [col, cell] of row.cells) before.cells.set(col, cell);
  before.attributes = [...row.attributes, ...declared];
  if (row.extra !== undefined) before.extra = (before.extra ?? '') + row.extra;
  return before;
}

/** What decoding needs: styles are optional because a new, empty sheet has no cells. */
export type DecodeContext = Omit<SheetContext, 'styles'> & {
  /**
   * Told with each row a sheet read whole keeps: how many more cells that
   * makes, how many the row holds, and how many rows there are. It may
   * throw to stop there.
   */
  readonly keeping?: (more: number, inRow: number, rows: number) => void;
  readonly styles?: StylesPart;
};

/**
 * A worksheet part. `<sheetData>` is decoded into rows and cells; on write
 * only `<sheetData>` and `<dimension>` are regenerated and every other part
 * of the original text (columns, merges, conditional formats, page setup,
 * extLst, …) is copied verbatim.
 */
const COLS_FOREIGN =
  'column definitions (<cols>) hold extensions, which would be lost';
const COLS_EMPTIED =
  'column definitions (<cols>) would be left holding only the markup xcelljs ' +
  'keeps, which Excel will not open';

/** One `<cols>` element of a worksheet, as it sits in the original text. */
export interface ColsBlock {
  readonly open: TagSpan;
  readonly close: TagSpan;
  readonly opaque: boolean;
}

/** Where the regions xcelljs rewrites sit in the original text. */
export interface SheetLayout {
  readonly sheetData: { open: TagSpan; close: TagSpan };
  readonly dimension: TagSpan | undefined;
  /**
   * Every `<cols>` element, in file order: CT_Worksheet allows more than one,
   * and each carries namespace declarations of its own, so each is rewritten
   * from the entries read out of it.
   *
   * `opaque`: that `<cols>` holds markup xcelljs cannot put back where it
   * was — a `<col>` with children or one spelled in another namespace's
   * `col`, `<cols>` itself rebound, or Markup Compatibility, which may hold
   * `<col>` elements of its own that the model never sees. Markup that is
   * merely foreign rides along in the model instead ({@link KeptMarkup}).
   */
  readonly cols: readonly ColsBlock[];
  readonly sheetFormat:
    | { span: TagSpan; name: string; attributes: readonly XmlAttribute[] }
    | undefined;
  /** Every child of `<worksheet>`, for rewriting or inserting one in schema order. */
  readonly sections: readonly SheetSection[];
  readonly rootClose: TagSpan;
}

/** A range as written, or the whole sheet when it cannot be read (so it is in every edit's way). */
/** The smallest box holding both. */
function reaches(one: CellRange, other: CellRange): CellRange {
  return {
    top: Math.min(one.top, other.top),
    left: Math.min(one.left, other.left),
    bottom: Math.max(one.bottom, other.bottom),
    right: Math.max(one.right, other.right),
  };
}

function readRange(ref: string): CellRange {
  return (
    parseRange(ref) ?? {
      top: 1,
      bottom: MAX_ROWS,
      left: 1,
      right: MAX_COLUMNS,
    }
  );
}

const NO_NOTES: NoteSources = { drawings: [], threaded: false };

/** SpreadsheetML elements an `<autoFilter>` may hold that xcelljs moves or that hold no cells. */
/** Top-level elements that hold no cell references, or follow a row edit. */
const FOLLOWS_ROWS = new Set([
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'controls',
  'protectedRanges',
  'ignoredErrors',
  'mergeCells',
  'autoFilter',
  'hyperlinks',
  'dataValidations',
  'conditionalFormatting',
  'tableParts',
  'drawing',
  'legacyDrawing',
  // The pictures of a header or footer, which stand on the page.
  'legacyDrawingHF',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'phoneticPr',
  'picture',
]);

/**
 * Top-level elements whose children name cells in a `sqref`, and what to
 * call them. A protected range covers cells inserted inside it; an ignored
 * error does not (see {@link shiftSqrefs}).
 */
const SQREF_SECTIONS: Readonly<Record<string, string>> = {
  protectedRanges: 'protected ranges',
  ignoredErrors: 'ignored errors',
};

/** What to call the elements that cannot follow a row edit yet. */
const FEATURE_NAMES: Readonly<Record<string, string>> = {
  hyperlinks: 'hyperlinks',
  dataValidations: 'data validations',
  conditionalFormatting: 'conditional formats',
  tableParts: 'tables',
  legacyDrawing: 'notes or form controls',
  scenarios: 'scenarios',
  sortState: 'a sort state',
  customSheetViews: 'custom views',
  oleObjects: 'embedded objects',
};

/** Where a shared formula group's text is, and what it says there. */
export interface SharedAnchor {
  readonly row: number;
  readonly col: number;
  readonly formula: string;
}

export class WorksheetPart {
  readonly rows = new RowMap<RowRecord>();
  /** How many times the sheet has changed; `modified` reads it. */
  private changes = 0;
  /** Array formula ranges, keyed by anchor `row:col`. */
  private readonly arrays = new Map<string, CellRange>();
  /** The shared formula anchors last worked out, and the edit count they were read at. */
  private anchorsKept:
    Map<number, { row: number; col: number; formula: string }> | undefined;
  private anchorsAt = -1;
  /** The highest shared formula index this sheet has handed out. */
  private sharedGiven = -1;
  /**
   * Where a shared formula group's text was, by its index (`si`), for a
   * read that hands its rows over as it goes: the cell holding the text
   * is out of the sheet by the time the cells below it are asked what
   * they read. Nothing is set here for an ordinary sheet, which holds
   * its own anchors.
   */
  sharedTold: ((index: number) => SharedAnchor | undefined) | undefined;

  readonly columns: Columns;
  /** Current `<sheetFormatPr>` attributes (sheet defaults and outline levels). */
  private sheetFormat: XmlAttribute[];
  private sheetFormatChanged = false;
  private valuesChanged = false;
  private readonly syntheticWidths = new Set<number>();
  private layoutFrozen: string | undefined;
  private outlineChanged = false;
  /** `outlineLevelRow` is declared up front (streaming), not derived from the rows. */
  private rowOutlineDeclared = false;
  /** `outlineLevelCol` is declared outright, not derived from the columns. */
  private colOutlineDeclared = false;

  /** Merged ranges (`<mergeCells>`). */
  readonly merges: Merges;
  /** New markup of top-level elements, by local name (`''` removes the element). */
  private readonly replaced = new Map<string, string>();
  /** The sheet's form controls once moved, as markup to write in their place. */
  private controlsMarkup: string | undefined;
  private hyperlinkTable: Hyperlinks | undefined;
  private validationTable: Validations | undefined;
  private formatTable: ConditionalFormats | undefined;
  private tableSet: SheetTables | undefined;
  private noteSet: SheetNotes | undefined;
  private drawingSet: SheetDrawing | undefined;
  private backgroundSet: SheetBackground | undefined;
  /** New relationship ids for every kind of target (hyperlinks, tables). */
  private readonly ids: RelationshipIds;

  private constructor(
    private readonly text: string,
    readonly ns: Spelling,
    private readonly layout: SheetLayout,
    columns: readonly ColumnsEntry[],
    merges: readonly MergeSource[],
    /** The sheet part's relationships (hyperlink targets live there). */
    private readonly relationships: readonly Relationship[],
    /** The table parts the sheet relates to. */
    private readonly tableSources: readonly TableSource[] = [],
    /** The comments and VML parts the sheet relates to. */
    private readonly noteSources: NoteSources = NO_NOTES,
    /** The drawing parts the sheet relates to. */
    private readonly drawingSources: readonly DrawingSource[] = [],
  ) {
    this.ids = new RelationshipIds(relationships.map((r) => r.id));
    this.columns = new Columns(columns);
    this.merges = new Merges(merges);
    this.sheetFormat = [...(layout.sheetFormat?.attributes ?? [])];
  }

  /** Said on every write: the count is what {@link edits} gives. */
  private change(): void {
    this.changes++;
  }

  /** How often {@link shiftAxis} or {@link moveBlockCells} has moved cells. */
  moves = 0;

  /**
   * How many edits the sheet's own markup and its merges have taken. It
   * only grows, so anything worked out from the sheet — an index of where
   * the cells are, how far the rows reach — can be kept beside the number
   * it was built at and thrown away once the two differ. It counts edits,
   * not changes: writing a cell the value it already holds counts.
   */
  get edits(): number {
    return this.changes + this.merges.edits;
  }

  get isModified(): boolean {
    return (
      this.changes > 0 ||
      this.merges.isModified ||
      (this.hyperlinkTable?.isModified ?? false) ||
      (this.validationTable?.isModified ?? false) ||
      (this.formatTable?.isModified ?? false) ||
      (this.tableSet?.isModified ?? false) ||
      (this.noteSet?.isModified ?? false) ||
      (this.drawingSet?.isModified ?? false)
    );
  }

  /** Hyperlinks (`<hyperlinks>`), read when first asked for. */
  get hyperlinks(): Hyperlinks {
    return (this.hyperlinkTable ??= new Hyperlinks(
      this.section('hyperlinks'),
      this.ns,
      this.relationships,
      this.ids,
    ));
  }

  /** Tables (`<tableParts>` and their parts), read when first asked for. */
  get tables(): SheetTables {
    return (this.tableSet ??= new SheetTables(
      this.section('tableParts'),
      this.ns,
      this.tableSources,
      this.ids,
    ));
  }

  /** Notes (the comments and VML parts, `<legacyDrawing>`), read when first asked for. */
  get notes(): SheetNotes {
    return (this.noteSet ??= new SheetNotes(
      this.section('legacyDrawing'),
      this.ns,
      this.noteSources,
      this.ids,
    ));
  }

  /** Pictures (the drawing part, `<drawing>`), read when first asked for. */
  get drawing(): SheetDrawing {
    return (this.drawingSet ??= new SheetDrawing(
      this.section('drawing'),
      this.ns,
      this.drawingSources,
      this.ids,
    ));
  }

  /** The picture behind the cells (`<picture>`), read when first asked for. */
  get background(): SheetBackground {
    return (this.backgroundSet ??= new SheetBackground(
      this.section('picture'),
      this.ns,
      this.relationships,
      this.ids,
    ));
  }

  /** Data validations (`<dataValidations>`), read when first asked for. */
  get validations(): Validations {
    return (this.validationTable ??= new Validations(
      this.section('dataValidations'),
      this.ns,
      {
        read: () => this.section('extLst'),
        write: (markup) => this.replaceSection('extLst', markup),
      },
    ));
  }

  /** Conditional formats (every `<conditionalFormatting>`), read when first asked for. */
  get conditionalFormats(): ConditionalFormats {
    return (this.formatTable ??= new ConditionalFormats(
      this.conditionalSections().map((s) =>
        this.text.slice(s.open.start, s.end),
      ),
      this.ns,
      () => this.section('extLst'),
    ));
  }

  /**
   * Removes conditional formatting from the cells of `range`, the Excel
   * 2010 rules of the `<extLst>` with it: a rule written beside a 2007
   * element follows it, and one left on no cells goes. Returns whether
   * anything changed; refused, changing nothing, when they cannot follow.
   */
  removeConditionalFormat(range: CellRange): boolean {
    this.refuseStrictEdit();
    const { changed, extensions } = this.conditionalFormats.remove(range);
    if (extensions.size > 0)
      this.replaceSection(
        'extLst',
        shrinkCfExtensions(
          this.section('extLst')!,
          extensions,
          this.ns.bindings,
        ),
      );
    if (changed) this.change();
    return changed;
  }

  /**
   * Removes whole `<conditionalFormatting>` elements by their place in
   * the file, with the Excel 2010 rules written beside their rules.
   * Returns whether anything changed; refused, changing nothing, when
   * those cannot go with them.
   */
  removeConditionalFormatElements(
    places: readonly number[],
    extended: readonly number[] = [],
    rules: readonly ExtendedRule[] = [],
  ): boolean {
    this.refuseStrictEdit();
    const { changed, extensions, drops } =
      this.conditionalFormats.removeElements(places, extended, rules);
    if (extensions.size > 0 || drops.size > 0)
      this.replaceSection(
        'extLst',
        shrinkCfExtensions(
          this.section('extLst')!,
          extensions,
          this.ns.bindings,
          drops,
        ),
      );
    if (changed) this.change();
    return changed;
  }

  /**
   * Stops a conditional-formatting edit the sheet cannot be saved with,
   * before it changes anything. The adding path reaches the sheet
   * through several calls, so it asks here first.
   */
  checkConditionalFormatEdit(): void {
    this.refuseStrictEdit();
  }

  /**
   * Stops before anything changes where the file is Strict OOXML, which
   * xcelljs reads but does not write: the save would fail and leave the
   * sheet in memory already edited.
   */
  private refuseStrictEdit(): void {
    if (this.ns.strict)
      throw new WriteError('editing Strict OOXML workbooks is not supported');
  }

  /** Whether the sheet's `<extLst>` holds data validations (see {@link Validations}). */
  private hasValidationExtensions(): boolean {
    const written = this.section('extLst');
    return (
      !!written && validationExtensions(written, this.ns.bindings).length > 0
    );
  }

  /** Whether the sheet's `<extLst>` holds an Excel 2010 conditional format. */
  private hasCfExtensions(): boolean {
    const written = this.section('extLst');
    return written !== undefined
      ? cfExtensionList(written, this.ns.bindings).length > 0
      : false;
  }

  private conditionalSections(): SheetSection[] {
    return this.layout.sections.filter(
      (s) => s.local === 'conditionalFormatting',
    );
  }

  /** The sheet's relationships now: those read and not removed, and those added. */
  currentRelationships(): Relationship[] {
    const changes = this.relationshipChanges();
    const added = changes?.added ?? [];
    const replaced = new Set([
      ...(changes?.removed ?? []),
      ...added.map((r) => r.id),
    ]);
    return [...this.relationships.filter((r) => !replaced.has(r.id)), ...added];
  }

  /**
   * Marks the relationships read with the sheet (a copy's, from its
   * original) as the sheet's to write: its part is new, with no `.rels`.
   */
  carryRelationships(): void {
    this.carried = true;
  }

  /** Whether the relationships read are the sheet's to write (see {@link carryRelationships}). */
  private carried = false;

  /** Relationships to add to and remove from the sheet's `.rels`, if any changed. */
  relationshipChanges():
    | { added: readonly Relationship[]; removed: ReadonlySet<string> }
    | undefined {
    const tables = this.tableSet?.relationshipChanges();
    const notes = this.noteSet?.relationshipChanges();
    const drawing = this.drawingSet?.relationshipChanges();
    const background = this.backgroundSet?.isModified
      ? this.backgroundSet.relationshipChanges()
      : undefined;
    const added = [
      ...(this.carried ? this.relationships : []),
      ...this.controlRelationships,
      ...(this.hyperlinkTable?.added ?? []),
      ...(tables?.added ?? []),
      ...(notes?.added ?? []),
      ...(drawing?.added ?? []),
      ...(background?.added ?? []),
    ];
    const removed = new Set([
      ...(this.hyperlinkTable?.removed ?? []),
      ...(tables?.removed ?? []),
      ...(notes?.removed ?? []),
      ...(drawing?.removed ?? []),
      ...(background?.removed ?? []),
    ]);
    if (added.length === 0 && removed.size === 0) return undefined;
    // A carried relationship removed since is not written.
    return { added: added.filter((r) => !removed.has(r.id)), removed };
  }

  /** Table parts to write and remove, if any table was added or removed. */
  tableChanges():
    { written: [string, string][]; removed: string[] } | undefined {
    return this.tableSet?.isModified ? this.tableSet.partChanges() : undefined;
  }

  /**
   * What new notes need from the workbook (part names, shape-id blocks),
   * set by the workbook or streaming writer that owns the sheet.
   */
  noteContext: NoteContext | undefined;

  /**
   * Turns down a note this sheet cannot take, writing nothing (see
   * {@link SheetNotes.check}). What `setNote` would do first.
   */
  checkNote(
    row: number,
    col: number,
    note: Parameters<SheetNotes['check']>[2],
  ): void {
    checkPosition(row, col);
    if (!this.noteContext)
      throw new WriteError('notes cannot be added to this sheet');
    this.notes.check(row, col, note);
  }

  /** Sets a cell's note (see {@link SheetNotes.set}). */
  setNote(
    row: number,
    col: number,
    note: Parameters<SheetNotes['set']>[2],
  ): void {
    checkPosition(row, col);
    if (!this.noteContext)
      throw new WriteError('notes cannot be added to this sheet');
    this.notes.set(row, col, note, this.noteContext);
  }

  /** What new pictures need from the workbook, set like {@link noteContext}. */
  drawingContext: DrawingContext | undefined;

  /** Table, note, drawing and image parts the sheet uses now (read or added). */
  claimedPartNames(): string[] {
    return [
      ...this.tables.partNames(),
      ...(this.noteSet?.partNames() ?? []),
      ...(this.drawingSet?.partNames() ?? []),
    ];
  }

  /** The background image to write, and the ones let go of, if it changed. */
  backgroundChanges(): ReturnType<SheetBackground['partChanges']> | undefined {
    return this.backgroundSet?.isModified
      ? this.backgroundSet.partChanges()
      : undefined;
  }

  /** The drawing, images and orphaned images to write or remove, if a picture changed. */
  drawingChanges(): ReturnType<SheetDrawing['partChanges']> | undefined {
    return this.drawingSet?.isModified
      ? this.drawingSet.partChanges()
      : undefined;
  }

  /** Comments and VML parts to write and remove, if a note changed. */
  noteChanges():
    { written: [string, string, string][]; removed: string[] } | undefined {
    return this.noteSet?.isModified ? this.noteSet.partChanges() : undefined;
  }

  /**
   * Whether a cell value was set or removed (not just a style, row or column
   * property). Only then can other formulas' cached results be stale.
   */
  get hasValueChanges(): boolean {
    return this.valuesChanged;
  }

  /** Forces the sheet to be written (e.g. a newly added sheet with no cells yet). */
  markModified(): void {
    this.change();
  }

  static create(): WorksheetPart {
    return WorksheetPart.parse(
      `${XML_DECLARATION}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}">` +
        '<dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/><sheetData/>' +
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
        '</worksheet>',
      { sharedStrings: undefined, dateSystem: 1900 },
    );
  }

  static parse(
    text: string,
    context: DecodeContext,
    relationships: readonly Relationship[] = [],
    tables: readonly TableSource[] = [],
    notes: NoteSources = NO_NOTES,
    drawings: readonly DrawingSource[] = [],
  ): WorksheetPart {
    const rows = new Map<number, RowRecord>();
    const decoder = new SheetDecoder(context, (index, row, outer) => {
      const before = rows.get(index);
      // A row holds memory of its own, so an empty one counts as a cell.
      const had = before ? Math.max(1, before.cells.size) : 0;
      const kept = before ? goingOn(index, before, row, outer) : row;
      const inRow = kept.cells.size;
      context.keeping?.(
        Math.max(1, inRow) - had,
        inRow,
        before ? rows.size : rows.size + 1,
      );
      rows.set(index, kept);
    });
    decoder.write(text);
    const sheet = decoder.end();
    return WorksheetPart.fromDecoded(
      text,
      sheet,
      rows,
      relationships,
      tables,
      notes,
      drawings,
    );
  }

  /** @internal Used by the decoder. */
  static fromDecoded(
    text: string,
    sheet: DecodedSheet,
    rows: Map<number, RowRecord>,
    relationships: readonly Relationship[] = [],
    tables: readonly TableSource[] = [],
    notes: NoteSources = NO_NOTES,
    drawings: readonly DrawingSource[] = [],
  ): WorksheetPart {
    const part = new WorksheetPart(
      text,
      sheet.ns,
      sheet.layout,
      sheet.columns,
      sheet.merges,
      relationships,
      tables,
      notes,
      drawings,
    );
    for (const [index, row] of rows) part.rows.set(index, row);
    for (const [key, range] of sheet.arrays) part.arrays.set(key, range);
    return part;
  }

  cell(row: number, col: number): CellRecord | undefined {
    return this.rows.get(row)?.cells.get(col);
  }

  /**
   * Replaces a cell's value and/or style. Refuses edits that would orphan
   * formula cells until reference rewriting exists (M5).
   */
  /**
   * Everything {@link setCell} settles before it changes any state, so a
   * rejected edit leaves the sheet (and its formula guards) exactly as it
   * was. Asking here says exactly what writing would say.
   */
  checkCellWrite(
    row: number,
    col: number,
    value: CellValue,
    /**
     * Whether the table part is written with this cell (see {@link setCell}):
     * the header and totals cells it owns may then be written.
     */
    fromTable = false,
  ):
    | { existing: CellRecord; unchanged: true; newArray: undefined }
    | {
        existing: CellRecord | undefined;
        unchanged: false;
        newArray: ReturnType<typeof checkCell>;
      } {
    checkPosition(row, col);
    const existing = this.cell(row, col);
    if (existing !== undefined && sameValue(existing.value, value))
      return { existing, unchanged: true, newArray: undefined };
    const newArray = checkCell(row, col, value);
    // An absent cell is guarded too: an array formula's range may not have its
    // member cells written yet.
    // A group's anchor written back with another result: the cells that
    // share its formula read it just as before.
    if (existing === undefined || !sameAnchor(existing.value, value))
      this.checkFormulaEdit(row, col, existing);
    // As with a totals cell: a header cell comes to hold a column's name,
    // or to let go of it, only in a step that writes the part with it.
    if (!fromTable) this.checkHeaderEdit(row, col, value);
    if (value.kind !== 'empty' && !fromTable) this.checkTotalsEdit(row, col);
    return { existing, unchanged: false, newArray };
  }

  setCell(
    row: number,
    col: number,
    value: CellValue,
    style?: number,
    /**
     * Whether the table part is being written with this cell, which is how
     * a totals or header cell comes to hold anything: the two then say the
     * same.
     */
    fromTable = false,
  ): void {
    const { existing, unchanged, newArray } = this.checkCellWrite(
      row,
      col,
      value,
      fromTable,
    );

    if (!unchanged) {
      // Clearing a totals cell takes the total off its column, unless the
      // part is being written for it already.
      if (value.kind === 'empty' && !fromTable)
        this.tablesIfAny?.clearTotal(row, col);
      if (existing?.value.kind === 'formula' && existing.value.array)
        this.arrays.delete(`${row}:${col}`);
      if (newArray) this.arrays.set(`${row}:${col}`, newArray);
    }
    let rowRecord = this.rows.get(row);
    if (!rowRecord) {
      rowRecord = { attributes: [], cells: new Map() };
      this.rows.set(row, rowRecord);
    }
    const record: CellRecord = { value, style: style ?? existing?.style ?? 0 };
    const attributes = unchanged
      ? existing.attributes
      : existing?.attributes?.filter((a) => a.name !== 'cm' && a.name !== 'vm');
    if (attributes && attributes.length > 0) record.attributes = attributes;
    if (unchanged && existing.formulaAttributes)
      record.formulaAttributes = existing.formulaAttributes;
    if (unchanged && existing.formulaComments)
      record.formulaComments = existing.formulaComments;
    if (unchanged && existing.formulaXml)
      record.formulaXml = existing.formulaXml;
    if (unchanged && existing.inlineXml) record.inlineXml = existing.inlineXml;
    if (existing?.extra) record.extra = existing.extra;
    rowRecord.cells.set(col, record);
    // Styling an empty cell (or one that stays empty) changes no value.
    const wasEmpty = (existing?.value.kind ?? 'empty') === 'empty';
    if (!unchanged && !(wasEmpty && value.kind === 'empty'))
      this.valuesChanged = true;
    this.change();
  }

  /**
   * Everything the sheet holds for a cell, to put back with
   * {@link putCellState}: the value and style, and the markup xcelljs does
   * not model (unknown attributes, the comments inside `<f>`, an inline
   * string's own XML). `undefined` when the sheet holds no cell there.
   */
  cellState(row: number, col: number): CellRecord | undefined {
    const record = this.cell(row, col);
    if (!record) return undefined;
    return {
      ...record,
      ...(record.attributes ? { attributes: [...record.attributes] } : {}),
      ...(record.formulaAttributes
        ? { formulaAttributes: [...record.formulaAttributes] }
        : {}),
      ...(record.formulaComments
        ? { formulaComments: { ...record.formulaComments } }
        : {}),
    };
  }

  /**
   * Puts that back, exactly, and `undefined` puts the cell back to not
   * being stored. Nothing is checked: this is for undoing a write the
   * sheet has already allowed, not for making one.
   */
  putCellState(row: number, col: number, state: CellRecord | undefined): void {
    const key = `${row}:${col}`;
    this.arrays.delete(key);
    if (state === undefined) {
      const record = this.rows.get(row);
      if (record?.cells.delete(col)) this.dropRowIfEmpty(row);
    } else {
      let record = this.rows.get(row);
      if (!record) {
        record = { attributes: [], cells: new Map() };
        this.rows.set(row, record);
      }
      record.cells.set(col, state);
      const { value } = state;
      if (value.kind === 'formula' && value.array)
        this.arrays.set(key, parseRange(value.array.ref)!);
    }
    this.valuesChanged = true;
    this.change();
  }

  /** Removes a cell entirely (value and style). */
  deleteCell(row: number, col: number): void {
    const existing = this.cell(row, col);
    if (!existing) return;
    this.checkFormulaEdit(row, col, existing);
    this.checkHeaderEdit(row, col, EMPTY);
    this.tablesIfAny?.clearTotal(row, col);
    if (existing.value.kind === 'formula' && existing.value.array)
      this.arrays.delete(`${row}:${col}`);
    this.rows.get(row)!.cells.delete(col);
    this.dropRowIfEmpty(row);
    if (existing.value.kind !== 'empty') this.valuesChanged = true;
    this.change();
  }

  /**
   * Takes a cell out without asking what reads it, for a row already
   * written out: a streaming writer's buffer lets go of its rows as it
   * goes, and the cells of a shared formula group are written from what
   * is already out, not from the anchor still sitting here.
   */
  dropCellAsWritten(row: number, col: number): void {
    const existing = this.cell(row, col);
    if (!existing) return;
    if (existing.value.kind === 'formula' && existing.value.array)
      this.arrays.delete(`${row}:${col}`);
    this.rows.get(row)!.cells.delete(col);
    this.dropRowIfEmpty(row);
    if (existing.value.kind !== 'empty') this.valuesChanged = true;
    this.change();
  }

  /** Forgets a row that holds nothing: no cell, no attribute of its own. */
  private dropRowIfEmpty(row: number): void {
    const record = this.rows.get(row)!;
    if (
      record.cells.size === 0 &&
      record.attributes.length === 0 &&
      !record.extra
    )
      this.rows.delete(row);
  }

  /** Throws unless a cell's value may be replaced (formulas, table headers). Changes nothing. */
  checkEditable(row: number, col: number): void {
    this.checkFormulaEdit(row, col, this.cell(row, col));
  }

  /** The sheet's tables, read on the first edit of a sheet that has any. */
  private get tablesIfAny(): SheetTables | undefined {
    return (
      this.tableSet ??
      (this.layout.sections.some((s) => s.local === 'tableParts')
        ? this.tables
        : undefined)
    );
  }

  /**
   * A table's header cell must hold its column's name, or Excel repairs the
   * file; renaming columns is not supported yet, so other values are refused.
   */
  private checkHeaderEdit(row: number, col: number, value: CellValue): void {
    const tables = this.tablesIfAny;
    const name = tables?.headerAt(row, col);
    if (name === undefined) return;
    if (value.kind === 'string' && value.value === name) return;
    throw new WriteError(
      `${columnName(col)}${row} is a table header: it must hold the column name "${name}"`,
    );
  }

  /**
   * A totals cell holds what the table part says (a label, or the `SUBTOTAL`
   * of its function), and Excel writes the part back from the cell: a value
   * xcelljs did not put there makes Excel fix one of the two silently
   * (measured 2026-11-21: it marks the workbook changed as it opens).
   * Clearing such a cell is allowed, which is how a table with a totals row
   * is taken apart.
   */
  private checkTotalsEdit(row: number, col: number): void {
    const name = this.tablesIfAny?.totalsAt(row, col);
    if (name === undefined) return;
    throw new WriteError(
      `${columnName(col)}${row} is in the totals row of table "${name}": Excel reads that cell from the table, so xcelljs only lets you clear it`,
    );
  }

  /** Throws if changing this cell would break a shared or array formula. Changes nothing. */
  private checkFormulaEdit(
    row: number,
    col: number,
    existing: CellRecord | undefined,
  ): void {
    const old = existing?.value;
    if (old?.kind === 'formula' && old.shared?.ref !== undefined) {
      throw new WriteError(
        `${columnName(col)}${row} is the anchor of a shared formula (${old.shared.ref}); ` +
          'overwriting it would break the other cells in the group',
      );
    }
    for (const [key, range] of this.arrays) {
      if (key !== `${row}:${col}` && rangeContains(range, { row, col })) {
        throw new WriteError(
          `${columnName(col)}${row} is inside the array formula ${formatRange(range)}; ` +
            'only its anchor cell can be changed',
        );
      }
    }
  }

  /**
   * Why this sheet cannot take a row or column edit yet: the features on it
   * that do not follow one (named), or `[]`. Nothing is changed.
   */
  structureBlockers(): string[] {
    const present = new Set<string | undefined>();
    for (const section of this.layout.sections) present.add(section.local);
    for (const [local, markup] of this.replaced) {
      if (markup) present.add(local);
      else present.delete(local);
    }
    const blockers: string[] = [];
    for (const local of present) {
      if (local !== undefined && FOLLOWS_ROWS.has(local)) continue;
      if (local === 'extLst') {
        // Excel 2010 rules, sparklines and slicers keep their ranges here.
        const ext = this.extensionsRest();
        if (/sqref|<[\w.-]*:?f>|sparkline|slicer/i.test(ext))
          blockers.push('extensions (Excel 2010 rules, sparklines, slicers)');
        continue;
      }
      if (local === undefined) {
        // An mc:AlternateContent wrapping the sheet's form controls moves
        // with its cells; one wrapping anything else does not.
        if (
          this.layout.sections
            .filter((section) => section.local === undefined)
            .every((section) =>
              holdsControls(this.sectionText(section), this.ns.bindings),
            )
        )
          continue;
        blockers.push('elements xcelljs does not model');
        continue;
      }
      // The name is the file's, and may be `constructor`.
      blockers.push(
        Object.hasOwn(FEATURE_NAMES, local)
          ? FEATURE_NAMES[local]!
          : `<${local}>`,
      );
    }
    if (this.hasDataTable) return [...new Set([...blockers, 'data tables'])];
    return [...new Set(blockers)];
  }

  /** Whether a cell of the sheet is part of a data table (`t="dataTable"`). */
  private get hasDataTable(): boolean {
    for (const row of this.rows.values())
      for (const cell of row.cells.values())
        if (
          cell.formulaAttributes?.some(
            (a) => a.name === 't' && a.value === 'dataTable',
          )
        )
          return true;
    return false;
  }

  /**
   * Turns every shared formula group into plain formulas, each cell's text
   * read from the group's anchor, so references can move one by one.
   * Given a set of group indices (`si`), only those groups are taken
   * apart and the rest are left shared as the file wrote them.
   */
  expandSharedFormulas(only?: ReadonlySet<number>): void {
    const anchors = this.sharedAnchors();
    if (anchors.size === 0) return;
    for (const [r, row] of this.rows)
      for (const [c, cell] of row.cells) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.shared) continue;
        if (only && !only.has(value.shared.index)) continue;
        const anchor = anchors.get(value.shared.index);
        // A member without its anchor keeps what it has (it cannot be read).
        if (!anchor) continue;
        const { shared: _, ...rest } = value;
        cell.value = {
          ...rest,
          formula: translateFormula(
            anchor.formula,
            r - anchor.row,
            c - anchor.col,
          ),
        };
      }
    this.change();
    this.valuesChanged = true;
  }

  /**
   * Lets each cell of `cells` read the formula held at `anchor`, moved to
   * where that cell is: one shared formula group (`<f t="shared">`,
   * ECMA-376 18.3.1.40), which is what Excel's fill writes. The anchor
   * keeps the text and its `ref` grows to the box that holds every member
   * — a member outside the `ref` reads `#N/A` in Excel (16.115.2 measured,
   * 2026-12-11). Nothing changes unless every cell can be written.
   */
  shareFormula(
    anchor: { row: number; col: number },
    cells: readonly {
      row: number;
      col: number;
      result?: Exclude<CellValue, FormulaValue>;
    }[],
  ): void {
    const at = `${columnName(anchor.col)}${anchor.row}`;
    const held = this.cell(anchor.row, anchor.col)?.value;
    if (held?.kind !== 'formula')
      throw new WriteError(`${at} holds no formula to share`);
    if (held.shared !== undefined && held.shared.ref === undefined)
      throw new WriteError(
        `${at} reads another cell's formula; share from the cell that holds the text`,
      );
    if (held.array !== undefined || held.dynamic === true)
      throw new WriteError(
        `${at} holds an array formula, which fills its own cells; it cannot be shared`,
      );
    const index = held.shared?.index ?? this.freeSharedIndex();
    let box: CellRange = {
      top: anchor.row,
      left: anchor.col,
      bottom: anchor.row,
      right: anchor.col,
    };
    // The group keeps what it already covered: its other members are
    // still there, and dropping them from the `ref` would lose them.
    const was =
      held.shared?.ref === undefined ? undefined : parseRange(held.shared.ref);
    if (was) box = reaches(box, was);
    const writes: { row: number; col: number; value: CellValue }[] = [];
    for (const cell of cells) {
      if (cell.row === anchor.row && cell.col === anchor.col) continue;
      const where = `${columnName(cell.col)}${cell.row}`;
      // Excel reads a member's text from the anchor by how far away it is,
      // so a cell above or left of the anchor would read references moved
      // the other way — Excel wraps them round the sheet (16.115.2
      // measured, 2026-12-11: `A1+5` read from a cell one column left was
      // `XFD3+5`), which is a different formula, quietly.
      if (cell.row < anchor.row || cell.col < anchor.col)
        throw new WriteError(
          `${where} is above or left of ${at}: the cells of a shared formula all read it from below and to the right`,
        );
      const dRow = cell.row - anchor.row;
      const dCol = cell.col - anchor.col;
      // A reference that leaves the sheet reads `#REF!` here and wraps
      // round in Excel, so the two readings differ exactly where one
      // does. Looking for `#REF!` in the text would miss it in a formula
      // that already says `#REF!`, in a reference or inside a string.
      if (
        translateFormula(held.formula, dRow, dCol) !==
        translateFormula(held.formula, dRow, dCol, true)
      )
        throw new WriteError(
          `${at} read from ${where} would point off the sheet`,
        );
      const value: CellValue = {
        kind: 'formula',
        formula: '',
        shared: { index },
        ...(cell.result === undefined ? {} : { result: cell.result }),
      };
      this.checkCellWrite(cell.row, cell.col, value);
      writes.push({ row: cell.row, col: cell.col, value });
      box = reaches(box, {
        top: cell.row,
        left: cell.col,
        bottom: cell.row,
        right: cell.col,
      });
    }
    for (const write of writes) this.setCell(write.row, write.col, write.value);
    // The anchor is written in place: setCell refuses to overwrite one,
    // and what changes here is the group it already heads.
    this.cell(anchor.row, anchor.col)!.value = {
      ...held,
      shared: { index, ref: formatRange(box) },
    };
    // Only now that the group is written: an index a refused write asked
    // for is still free.
    this.sharedGiven = Math.max(this.sharedGiven, index);
    this.change();
    this.valuesChanged = true;
  }

  /** The `si` a new group on this sheet takes: past every one it has. */
  private freeSharedIndex(): number {
    // The highest index handed out here counts too, not only the ones
    // the sheet still holds: a streaming writer lets go of the cells it
    // has written, and an index already in the file must not be handed
    // out a second time.
    let most = this.sharedGiven;
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind === 'formula' && value.shared)
          most = Math.max(most, value.shared.index);
      }
    return most + 1;
  }

  /**
   * The formula a cell reads where it is, as the file stores it: a cell
   * that shares another's formula says what that text reads from here,
   * which is what Excel shows in it. `undefined` where the cell holds no
   * formula, and the empty text where it is a member whose group has no
   * cell holding the text (all the file gives).
   */
  formulaAt(row: number, col: number): string | undefined {
    const value = this.cell(row, col)?.value;
    if (value?.kind !== 'formula') return undefined;
    if (value.shared === undefined || value.shared.ref !== undefined)
      return value.formula;
    const anchor =
      this.sharedAnchors().get(value.shared.index) ??
      this.sharedTold?.(value.shared.index);
    if (!anchor) return value.formula;
    return translateFormula(anchor.formula, row - anchor.row, col - anchor.col);
  }

  /**
   * Each shared formula group's anchor, by its index (`si`). Reading one
   * cell's formula asks for this, so the answer is kept until the sheet
   * changes: a sheet of a thousand sharing cells would otherwise be
   * walked a thousand times over.
   */
  private sharedAnchors(): Map<number, SharedAnchor> {
    if (this.anchorsAt === this.edits) return this.anchorsKept!;
    const anchors = new Map<number, SharedAnchor>();
    for (const [r, row] of this.rows)
      for (const [c, cell] of row.cells) {
        const value = cell.value;
        if (value.kind === 'formula' && value.shared?.ref !== undefined)
          anchors.set(value.shared.index, {
            row: r,
            col: c,
            formula: value.formula,
          });
      }
    this.anchorsKept = anchors;
    this.anchorsAt = this.edits;
    return anchors;
  }

  /**
   * Every formula cell with the text it reads where it is: a shared
   * formula's member says what its anchor says from its own place, which
   * is the text that moves (and the one a refusal must see).
   */
  private *ownFormulas(): IterableIterator<{
    formula: string;
    /** The `si` group the cell belongs to, where it belongs to one. */
    shared: number | undefined;
  }> {
    const anchors = this.sharedAnchors();
    for (const [r, row] of this.rows)
      for (const [c, cell] of row.cells) {
        const value = cell.value;
        if (value.kind !== 'formula') continue;
        const anchor = value.shared && anchors.get(value.shared.index);
        if (!anchor) {
          // A member without its anchor keeps what it has (it cannot be read).
          yield { formula: value.formula, shared: value.shared?.index };
          continue;
        }
        yield {
          formula: translateFormula(
            anchor.formula,
            r - anchor.row,
            c - anchor.col,
          ),
          shared: value.shared!.index,
        };
      }
  }

  /**
   * The formulas of this sheet's data validations and conditional
   * formats, for checking an edit before making it.
   */
  *ruleFormulas(): IterableIterator<string> {
    const { validations, formats } = this.ruleModels();
    for (const formula of validations?.formulas() ?? []) yield formula;
    for (const formula of formats?.formulas() ?? []) yield formula;
    const ext = this.section('extLst');
    if (ext) yield* sparklineFormulas(ext, this.ns.bindings);
  }

  /** The `<extLst>` without what xcelljs moves of it, or `''`. */
  private extensionsRest(): string {
    const ext = sparklinesRest(
      this.section('extLst') ?? '<extLst/>',
      this.ns.bindings,
    );
    return (
      ext &&
      cfExtensionsRest(
        validationExtensionsRest(ext, this.ns.bindings) || '<extLst/>',
        this.ns.bindings,
      )
    );
  }

  /** Formula texts on this sheet, for checking an edit before making it. */
  *formulaTexts(): IterableIterator<string> {
    for (const row of this.rows.values())
      for (const cell of row.cells.values())
        if (cell.value.kind === 'formula' && cell.value.formula)
          yield cell.value.formula;
  }

  /**
   * Whether the parts of this sheet's `<extLst>` that xcelljs only keeps
   * (anything unknown) mention a sheet by name:
   * their formulas would have to follow its rows, and nothing moves them.
   * The Excel 2010 conditional formats, the data validations and the
   * sparklines are not among them: theirs follow (see {@link shiftRules}).
   */
  extensionsMention(name: string): boolean {
    const ext = this.extensionsRest();
    if (!ext) return false;
    const key = name.toLowerCase();
    const quoted = key.replace(/'/g, "''");
    const { text } = readMentions(ext);
    // A reference spanning sheets (`S1:S3!A1`) may cover it without naming it.
    return (
      text.includes(`${key}!`) ||
      text.includes(`'${quoted}'!`) ||
      /:[^:!\n]*!/.test(text)
    );
  }

  /**
   * Whether anything in this sheet's `<extLst>` names a sheet — the
   * Excel 2010 conditional formats included, which no rename rewrites;
   * the data validations and the sparklines are left out, which one does.
   */
  extensionsName(name: string): boolean {
    const section = this.section('extLst');
    if (!section) return false;
    const key = name.toLowerCase();
    const quoted = key.replace(/'/g, "''");
    const rest = validationExtensionsRest(
      sparklinesRest(section, this.ns.bindings) || '<extLst/>',
      this.ns.bindings,
    );
    if (!rest) return false;
    const { text } = readMentions(rest);
    return text.includes(`${key}!`) || text.includes(`'${quoted}'!`);
  }

  /**
   * What this sheet holds that names sheet `from` and no edit of that
   * sheet rewrites, or `undefined`: what makes renaming or removing it
   * something to refuse. The caller says what it was trying to do.
   */
  checkSheetMentions(from: string): string | undefined {
    if (this.extensionsName(from))
      return 'its extensions (extLst) name it, which nothing here rewrites';
    for (const { table, formula } of this.tableFormulas())
      if (mentionsSheet(formula, from))
        return `a column formula of table "${table}" names it, which nothing here rewrites`;
    return undefined;
  }

  /**
   * Why this sheet's formulas cannot lose sheet `from`, or `undefined`:
   * a reference spanning sheets with it at one end would have to say
   * where the span runs now, which nothing here works out.
   */
  checkSheetDrop(from: string): string | undefined {
    for (const formula of [...this.formulaTexts(), ...this.ruleFormulas()])
      // What is left after the references that can go have gone: a
      // formula naming the sheet both ways (`SUM(Gone:Three!A1)+Gone!A1`)
      // still names it, so looking only at whether anything changed
      // would let the span through.
      if (mentionsSheet(dropSheetReferences(formula, from), from))
        return `a reference spanning sheets names it (${formula})`;
    for (const link of this.hyperlinks.list())
      if (link.location !== undefined && mentionsSheet(link.location, from))
        return `a link points into it (${link.location})`;
    // A picture's link lives in its drawing's relationships, not in the
    // sheet, but it points at the same cells.
    for (const place of this.pictureLinks?.internalLinks() ?? [])
      if (mentionsSheet(place, from))
        return `a picture is linked into it (#${place})`;
    return undefined;
  }

  /**
   * Leaves this sheet's formulas reading nothing where they named a
   * sheet that is gone (`#REF!`), as Excel does. Check with
   * {@link checkSheetDrop} first.
   */
  dropSheet(from: string): void {
    const drop = (formula: string) => dropSheetReferences(formula, from);
    // Only the groups whose own text names the sheet are taken apart:
    // the others say nothing of it and stay shared as they were written.
    const groups = new Set<number>();
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || value.shared === undefined) continue;
        if (drop(value.formula) === value.formula) continue;
        groups.add(value.shared.index);
      }
    if (groups.size > 0) this.expandSharedFormulas(groups);
    // The cells an array formula filled hold what it worked out last,
    // which goes the way the anchor's own cached value goes.
    const stale: CellRange[] = [];
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = drop(value.formula);
        if (formula === value.formula) continue;
        // What it worked out last is no longer what it says, so the
        // cached value goes with the reference — but the formula is the
        // formula it was: an array formula still fills its range.
        const { result: _stale, ...rest } = value;
        cell.value = { ...rest, formula };
        if (value.array) stale.push(parseRange(value.array.ref)!);
        this.change();
      }
    for (const range of stale)
      for (let r = range.top; r <= range.bottom; r++)
        for (let c = range.left; c <= range.right; c++) {
          const cell = this.rows.get(r)?.cells.get(c);
          if (!cell || cell.value.kind === 'formula') continue;
          cell.value = EMPTY;
          this.valuesChanged = true;
        }
    const { validations, formats } = this.ruleModels();
    validations?.mapFormulas(drop);
    formats?.mapFormulas(drop);
    this.editExtensions((ext) =>
      dropSparklineSheet(ext, this.ns.bindings, from),
    );
  }

  /**
   * Points this sheet at a renamed sheet: the cell formulas, the data
   * validations and conditional formats, and the links into the
   * workbook. Check with {@link checkSheetRename} first.
   */
  renameSheet(from: string, to: string): void {
    const rename = (formula: string) =>
      renameSheetReferences(formula, from, to, 'rename');
    // A shared formula is read from its anchor: make each cell's own
    // first, or rewriting the anchor would move the others with it.
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || value.shared === undefined) continue;
        if (rename(value.formula) === value.formula) continue;
        this.expandSharedFormulas();
        break;
      }
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = rename(value.formula);
        if (formula === value.formula) continue;
        // The formula is the one it was, naming the sheet as it is
        // called now: the cached value stands.
        cell.value = { ...value, formula };
        this.change();
      }
    const { validations, formats } = this.ruleModels();
    validations?.mapFormulas(rename);
    formats?.mapFormulas(rename);
    this.editExtensions((ext) =>
      splice(ext, sparklineEdits(ext, this.ns.bindings, rename)),
    );
    // Where a link points inside the workbook is rewritten where the
    // element stands: a link over a range is one element, and what it
    // says besides its place stays with it.
    this.hyperlinks.mapLocations(rename);
    this.pictureLinks?.mapInternalLinks(rename);
  }

  /** Rewrites the `<extLst>` where there is one; left as it is, it stays as written. */
  private editExtensions(edit: (ext: string) => string): void {
    const ext = this.section('extLst');
    if (!ext) return;
    const changed = edit(ext);
    if (changed !== ext) this.replaceSection('extLst', changed);
  }

  /**
   * The drawing, read for the sake of the links its pictures carry — but
   * only where there is one, so a sheet without pictures is not parsed
   * on every rename.
   */
  private get pictureLinks(): SheetDrawing | undefined {
    if (this.drawingSet) return this.drawingSet;
    return this.section('drawing') === undefined ? undefined : this.drawing;
  }

  /**
   * Says why the data validations and conditional formats cannot follow a
   * row or column edit (on this sheet, or another one they read), or
   * `undefined`. Nothing is changed.
   */
  /**
   * Says why an edit cannot happen when a shape's text here is linked to a
   * cell it would move (the link is not rewritten), or `undefined`.
   */
  private checkTextLinks(
    edit: AxisEdit,
    scope: ShiftScope,
  ): string | undefined {
    for (const link of this.drawingIfAny?.textLinks() ?? []) {
      const formula = link.replace(/^=/, '');
      // A link that cannot be moved at all (spanning sheets) moves too.
      let moves = true;
      refusalOf(() => {
        moves = shiftFormula(formula, edit, scope) !== formula;
      });
      if (moves)
        return `a shape's text is linked to ${link}, which the edit would move and xcelljs does not rewrite yet`;
    }
    return undefined;
  }

  checkRules(edit: AxisEdit, scope: ShiftScope): string | undefined {
    const { validations, formats, tables } = this.ruleModels();
    return (
      this.checkTextLinks(edit, scope) ??
      validations?.checkShift(edit, scope) ??
      formats?.checkShift(edit, scope) ??
      this.checkCfExtensions(edit, scope) ??
      this.checkSparklines(edit, scope) ??
      tables?.planShift(edit, scope).reason
    );
  }

  /** The column formulas of this sheet's tables (see {@link SheetTables.formulas}). */
  tableFormulas(): Iterable<{
    table: string;
    formula: string;
    calculated: boolean;
  }> {
    return this.ruleModels().tables?.formulas() ?? [];
  }

  /** The tables a row or column edit on this sheet would remove (all their cells deleted). */
  removedTables(edit: AxisEdit, scope: ShiftScope): readonly TableModel[] {
    return this.ruleModels().tables?.planShift(edit, scope).removed ?? [];
  }

  /** The tables a column edit on this sheet would take some columns from. */
  tableCuts(edit: AxisEdit, scope: ShiftScope): readonly TableCut[] {
    return this.ruleModels().tables?.planShift(edit, scope).cut ?? [];
  }

  /** Why this sheet cannot follow a column of `names` being renamed. */
  checkColumnRename(
    names: readonly string[],
    from: string,
    to: string,
  ): string | undefined {
    return this.ruleModels().tables?.checkColumnRename(names, from, to);
  }

  /**
   * Points this sheet at a renamed table column: its cell formulas and its
   * own table parts. Inside the table a formula may name the column
   * without the table (`[b]`), so the cells there are read that way.
   */
  renameColumn(
    table: TableModel,
    names: readonly string[],
    from: string,
    to: string,
    own: boolean,
  ): void {
    const rename = (r: number, c: number, formula: string) =>
      renameColumnReferences(
        formula,
        names,
        from,
        to,
        own &&
          r >= table.ref.top &&
          r <= table.ref.bottom &&
          c >= table.ref.left &&
          c <= table.ref.right,
      );
    // A shared formula is read from its anchor: make each cell's own first.
    const changes = (shared: boolean) => {
      for (const [r, row] of this.rows)
        for (const [c, cell] of row.cells) {
          const value = cell.value;
          if (value.kind !== 'formula' || !value.formula) continue;
          if (shared && value.shared === undefined) continue;
          if (rename(r, c, value.formula) !== value.formula) return true;
        }
      return false;
    };
    if (changes(true)) this.expandSharedFormulas();
    for (const [r, row] of this.rows)
      for (const [c, cell] of row.cells) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = rename(r, c, value.formula);
        if (formula === value.formula) continue;
        // The formula is the one it was, naming the column it names now:
        // the cached value stands, and the cell metadata with it.
        cell.value = { ...value, formula };
        this.change();
      }
    this.ruleModels().tables?.renameColumn(names, from, to);
  }

  /** Why `table` cannot be resized to `ref` on this sheet, or `undefined`. */
  checkTableResize(table: TableModel, ref: CellRange): string | undefined {
    const tables = this.ruleModels().tables!;
    const reason = tables.checkResize(table, ref);
    if (reason) return reason;
    // A calculated column fills the rows the resize takes in, so each of
    // those cells must be one this sheet can write. Excel leaves a cell
    // that already says something alone (measured 2026-11-22).
    for (const fill of tables.fills(table, ref))
      this.eachFill(fill, (row, col) => this.checkEditable(row, col));
    return undefined;
  }

  /** How resizing `table` to `ref` moves its cells (see {@link SheetTables.resizeMove}). */
  tableResizeMove(table: TableModel, ref: CellRange): BlockMove | undefined {
    return this.ruleModels().tables!.resizeMove(table, ref);
  }

  /** The columns resizing `table` to `ref` would take off it, if any. */
  tableResizeCut(table: TableModel, ref: CellRange): TableCut | undefined {
    return this.ruleModels().tables!.resizeCut(table, ref);
  }

  /** Resizes `table` to `ref` (see {@link SheetTables.resize}). */
  resizeTable(
    table: TableModel,
    ref: CellRange,
    names: readonly string[],
  ): void {
    const fills = this.ruleModels().tables!.resize(table, ref, names);
    for (const fill of fills)
      this.eachFill(fill, (row, col) => {
        // The formula is written as the first data row reads it, so each
        // row reads it from its own place, and one that falls off the
        // sheet reads `#REF!` as an ordinary cell formula does (Excel
        // wrote `#REF!+1` there too, measured 2026-11-22).
        const formula = translateFormula(fill.formula, row - fill.first, 0);
        this.setCell(row, col, { kind: 'formula', formula });
      });
  }

  /**
   * Runs `write` over the cells of `fill` the resize would fill: the empty
   * ones. Excel leaves a cell that already says something alone, so only
   * the cells actually written cost anything here.
   */
  private eachFill(
    fill: TableFill,
    write: (row: number, col: number) => void,
  ): void {
    for (let row = fill.top; row <= fill.bottom; row++)
      if ((this.cell(row, fill.col)?.value.kind ?? 'empty') === 'empty')
        write(row, fill.col);
  }

  /**
   * The cells a block move takes elsewhere, as a range: the rows it names,
   * across its band of columns.
   */
  private static blockOf(move: BlockMove): CellRange {
    let top = MAX_ROWS;
    let bottom = 1;
    for (const row of move.rows.keys()) {
      top = Math.min(top, row);
      bottom = Math.max(bottom, row);
    }
    return { top, bottom, left: move.left, right: move.right };
  }

  /**
   * Why this sheet cannot follow `move`, or `undefined`; nothing changes.
   * Excel moves a table's totals row as a cut does, taking what sits on
   * those cells along. xcelljs moves the cells alone, so anything else
   * over them — a merge, an array formula, a note, a link, a rule — is
   * refused, and so is a reference it cannot move.
   */
  checkBlockMove(move: BlockMove, scope: ShiftScope): string | undefined {
    const block = WorksheetPart.blockOf(move);
    const where = `${formatRange(block)}`;
    if (scope.own) {
      // A merged range cannot be inside a table, and one below it would
      // meet the range the table grows into, which is refused before this.
      for (const range of this.arrays.values())
        if (overlaps(range, block))
          return `the array formula over ${formatRange(range)} meets the cells it would move (${where})`;
      const { links } = this.copiedFeatures();
      for (const link of links?.list() ?? [])
        if (overlaps(readRange(link.ref), block))
          return `the link over ${link.ref} meets the cells it would move (${where})`;
      // A note is written on a cell, and Excel can be told to take shapes
      // and controls along with the cells they sit on; whether either
      // follows a move like this one is not measured.
      if ((this.notesIfAny?.list().length ?? 0) > 0)
        return `the sheet holds a note, which cannot follow the cells it would move (${where})`;
    }
    // A shape of any sheet may be linked to a cell of this one, and a
    // control to one it reads.
    if (this.hasDrawing || this.controlsSection())
      return `a sheet holds a drawing or a control, which cannot follow the cells it would move (${where})`;
    // What a sheet keeps in its `<extLst>` — Excel 2010 conditional
    // formats, sparklines — is moved only by row and column edits, and one
    // of any sheet may read these cells. Its data validations are judged
    // with the others below.
    const ext = this.section('extLst');
    if (
      this.hasCfExtensions() ||
      this.extensionsMention(scope.sheet) ||
      (ext &&
        sparklinesMeet(ext, this.ns.bindings, scope.sheet, block, scope.own))
    )
      return `a sheet holds an extension (an Excel 2010 rule, a sparkline), which cannot follow the cells it would move (${where})`;
    // A data table says which cells it reads in attributes of its own.
    if (scope.own && this.hasDataTable)
      return `the sheet holds a data table, which cannot follow the cells it would move (${where})`;
    const { validations, formats } = this.ruleModels();
    for (const { ranges, rule } of validations?.list() ?? []) {
      const reason = this.checkRuleMove(
        ranges,
        [rule.formula1, rule.formula2],
        'data validation',
        scope,
        block,
      );
      if (reason) return reason;
    }
    for (const { ranges, rules } of formats?.list() ?? []) {
      const reason = this.checkRuleMove(
        ranges,
        rules.flatMap((rule) => [
          ...rule.formulas,
          // A threshold of a data bar, colour scale or icon set reads
          // cells of its own.
          ...[rule.colorScale, rule.dataBar, rule.iconSet].flatMap(
            (part) => part?.thresholds.map((t) => t.value) ?? [],
          ),
        ]),
        'conditional format',
        scope,
        block,
      );
      if (reason) return reason;
    }
    return refusalOf(() => {
      this.moveBlockFormulas(move, scope, false);
      // A column formula is written as the first data row reads it, and
      // that row stays where it is; the cells under it are this sheet's
      // own formulas, which move with what they read.
      for (const { formula } of this.tableFormulas())
        if (moveBlockFormula(formula, move, scope) !== formula)
          throw new WriteError(
            `a table formula reads the cells it would move (${formula})`,
          );
    });
  }

  /** Why a rule cannot be left as it is while cells move under or beneath it. */
  private checkRuleMove(
    ranges: readonly string[],
    formulas: readonly (string | undefined)[],
    what: string,
    scope: ShiftScope,
    block: CellRange,
  ): string | undefined {
    const where = formatRange(block);
    const cells = ranges.flatMap((ref) => rangesOf(ref));
    if (scope.own)
      for (const ref of ranges)
        for (const range of rangesOf(ref))
          if (overlaps(range, block))
            return `the ${what} over ${ref} meets the cells it would move (${where})`;
    // Its formulas are written as the top-left cell of its ranges reads
    // them, and every other cell reads them from its own place.
    const anchor = topLeft(cells);
    let down = 0;
    let right = 0;
    for (const range of cells) {
      down = Math.max(down, range.bottom - anchor.row);
      right = Math.max(right, range.right - anchor.col);
    }
    for (const formula of formulas)
      if (
        formula !== undefined &&
        blockMeetsRule(formula, block, scope, down, right)
      )
        return `a ${what} over ${ranges.join(' ')} reads the cells it would move (${where})`;
    return undefined;
  }

  /**
   * Points this sheet's formulas at the cells `move` takes elsewhere, as
   * Excel's own Resize does (measured 2026-11-23). With `write` false it
   * only reads, to see whether every reference can follow.
   */
  moveBlockFormulas(move: BlockMove, scope: ShiftScope, write = true): void {
    const moved = (formula: string) => moveBlockFormula(formula, move, scope);
    // Each cell of a shared formula reads it from its own place, so its
    // own text is what moves: one that cannot follow the cells is found
    // here, before anything changes.
    // Only the groups whose own text moves are taken apart: the others
    // say nothing of the cells that move and stay shared as written.
    const expand = new Set<number>();
    for (const { formula, shared } of this.ownFormulas())
      if (moved(formula) !== formula && shared !== undefined)
        expand.add(shared);
    if (!write) return;
    // A shared formula is read from its anchor: make each cell's own first.
    if (expand.size > 0) this.expandSharedFormulas(expand);
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = moved(value.formula);
        if (formula === value.formula) continue;
        // The formula reads what it read, where it is now: the cached
        // value stands, and the cell metadata with it.
        cell.value = { ...value, formula };
        this.change();
      }
  }

  /**
   * Moves the cells `move` names, as Excel's Resize moves a totals row
   * (measured 2026-11-23): each one goes whole — value, formula and
   * format — and says what it said. The move is a rotation inside the
   * table's columns, so no cell is written over. Check with
   * {@link checkBlockMove} first.
   */
  /**
   * The shared groups a block move takes apart because it moves one of
   * their cells: a member read from an anchor that is no longer where it
   * was would say something else. The groups the move leaves alone keep
   * their `si` and their range.
   */
  sharedGroupsInBlock(move: BlockMove): Set<number> {
    const groups = new Set<number>();
    // The cells {@link moveBlockCells} carries, and only those.
    for (const row of move.rows.keys()) {
      const record = this.rows.get(row);
      if (!record) continue;
      for (let col = move.left; col <= move.right; col++) {
        const value = record.cells.get(col)?.value;
        if (value?.kind === 'formula' && value.shared)
          groups.add(value.shared.index);
      }
    }
    return groups;
  }

  moveBlockCells(move: BlockMove): void {
    this.moves++;
    const taken: [number, number, CellRecord][] = [];
    for (const [from, to] of move.rows) {
      const record = this.rows.get(from);
      if (!record) continue;
      for (let col = move.left; col <= move.right; col++) {
        const cell = record.cells.get(col);
        if (!cell) continue;
        taken.push([to, col, cell]);
        record.cells.delete(col);
      }
      this.dropRowIfEmpty(from);
    }
    for (const [row, col, cell] of taken) {
      let record = this.rows.get(row);
      if (!record) {
        record = { attributes: [], cells: new Map() };
        this.rows.set(row, record);
      }
      record.cells.set(col, cell);
    }
    // A totals row always says something, so a move always moves a value.
    this.valuesChanged = true;
    this.change();
  }

  /** Why this sheet's tables cannot follow `from` being renamed, or `undefined`. */
  checkTableRename(from: string, to: string): string | undefined {
    return this.ruleModels().tables?.checkRename(from, to);
  }

  /**
   * Points this sheet at a renamed table: the structured references of its
   * cell formulas and of its own table parts, and the table itself when it
   * is on this sheet.
   */
  renameTable(from: string, to: string): void {
    const rename = (formula: string) =>
      renameTableReferences(formula, from, to);
    // A shared formula is read from its anchor: make each cell's own first.
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || value.shared === undefined) continue;
        if (rename(value.formula) === value.formula) continue;
        this.expandSharedFormulas();
        break;
      }
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = rename(value.formula);
        if (formula === value.formula) continue;
        // The formula is the one it was, naming the table it names now: the
        // cached value stands, and the cell metadata with it.
        cell.value = { ...value, formula };
        this.change();
      }
    this.ruleModels().tables?.renameTable(from, to);
  }

  /** Why this sheet's formulas cannot lose references to deleted table columns, or `undefined`. */
  checkColumnReferences(cuts: readonly TableCut[]): string | undefined {
    return this.ruleModels().tables?.checkColumnReferences(cuts);
  }

  /**
   * Makes structured references to deleted table columns `#REF!` in this
   * sheet's cell and table formulas (see {@link dropColumnReferences}),
   * before the cells move. On the edited sheet (`own`), a formula inside a
   * cut table may name its columns without the table.
   */
  dropColumnReferences(cuts: readonly TableCut[], own: boolean): void {
    const drop = (r: number, c: number, formula: string) =>
      dropColumnReferences(
        formula,
        cuts,
        own
          ? cuts.find(
              ({ table: { ref } }) =>
                r >= ref.top &&
                r <= ref.bottom &&
                c >= ref.left &&
                c <= ref.right,
            )
          : undefined,
      );
    const changes = (shared: boolean) => {
      for (const [r, row] of this.rows)
        for (const [c, cell] of row.cells) {
          const value = cell.value;
          if (value.kind !== 'formula' || !value.formula) continue;
          if (shared && value.shared === undefined) continue;
          if (drop(r, c, value.formula) !== value.formula) return true;
        }
      return false;
    };
    // A shared formula is read from its anchor: make each cell's own first.
    if (changes(true)) this.expandSharedFormulas();
    for (const [r, row] of this.rows)
      for (const [c, cell] of row.cells) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = drop(r, c, value.formula);
        if (formula === value.formula) continue;
        cell.value = { ...value, formula };
        this.change();
        this.valuesChanged = true;
      }
    this.ruleModels().tables?.dropColumnReferences(cuts);
  }

  /**
   * Moves the data validations, conditional formats and tables (see
   * {@link checkRules}).
   */
  shiftRules(edit: AxisEdit, scope: ShiftScope): void {
    const { validations, formats, tables } = this.ruleModels();
    validations?.shift(edit, scope);
    formats?.shift(edit, scope);
    const ext = this.section('extLst');
    if (ext !== undefined)
      this.replaceSection(
        'extLst',
        shiftCfExtensions(ext, edit, scope, this.ns.bindings, () =>
          this.conditionalFormats.takePriority(),
        ),
      );
    this.editExtensions((rest) =>
      shiftSparklines(rest, edit, scope, this.ns.bindings),
    );
    // New table columns' header cells hold their names.
    for (const { row, col, name } of tables?.shift(edit, scope) ?? [])
      this.setCell(row, col, { kind: 'string', value: name });
  }

  /**
   * Says why the Excel 2010 conditional formats in `<extLst>` cannot
   * follow a row or column edit, or `undefined`. Nothing is changed.
   */
  private checkCfExtensions(
    edit: AxisEdit,
    scope: ShiftScope,
  ): string | undefined {
    const ext = this.section('extLst');
    return (
      ext &&
      cfExtensionsRefusal(
        ext,
        edit,
        scope,
        this.ns.bindings,
        this.conditionalFormats.priorityAhead,
      )
    );
  }

  /** Says why the sparklines cannot follow a row or column edit, or `undefined`. */
  private checkSparklines(
    edit: AxisEdit,
    scope: ShiftScope,
  ): string | undefined {
    const ext = this.section('extLst');
    return ext && sparklinesRefusal(ext, edit, scope, this.ns.bindings);
  }

  /** The rule models the sheet has: read already, or present in the file. */
  private ruleModels(): {
    validations: Validations | undefined;
    formats: ConditionalFormats | undefined;
    tables: SheetTables | undefined;
  } {
    const has = (local: string) =>
      this.layout.sections.some((s) => s.local === local);
    return {
      validations:
        this.validationTable ??
        (has('dataValidations') || this.hasValidationExtensions()
          ? this.validations
          : undefined),
      // The Excel 2010 rules of the `<extLst>` are copied through the same
      // model, which a sheet may hold without a 2007 element of its own.
      formats:
        this.formatTable ??
        (has('conditionalFormatting') || this.hasCfExtensions()
          ? this.conditionalFormats
          : undefined),
      tables: this.tableSet ?? (has('tableParts') ? this.tables : undefined),
    };
  }

  /** Whether any shared formula's text mentions `text` (a sheet name), ignoring case. */
  sharedFormulasMention(text: string): boolean {
    const key = text.toLowerCase();
    // Quoted, an apostrophe in a sheet name is written twice.
    const quoted = key.replace(/'/g, "''");
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || value.shared?.ref === undefined)
          continue;
        const formula = value.formula.toLowerCase();
        if (formula.includes(key) || formula.includes(quoted)) return true;
      }
    return false;
  }

  /** Moves the references in this sheet's formulas (see {@link shiftFormula}). */
  shiftFormulas(edit: AxisEdit, scope: ShiftScope): void {
    for (const row of this.rows.values())
      for (const cell of row.cells.values()) {
        const value = cell.value;
        if (value.kind !== 'formula' || !value.formula) continue;
        const formula = shiftFormula(value.formula, edit, scope);
        if (formula === value.formula) continue;
        cell.value = { ...value, formula };
        // The cell metadata and unmodelled formula attributes stay: the
        // formula is the same one, pointing where its cells went.
        this.change();
        this.valuesChanged = true;
      }
  }

  /**
   * Checks a row or column edit on this sheet and says why it cannot be made, or
   * `undefined`. Nothing is changed.
   */
  checkEdit(edit: AxisEdit, scope: ShiftScope): string | undefined {
    const blockers = this.structureBlockers();
    if (blockers.length > 0)
      return `the sheet has ${blockers.join(', ')}, which cannot follow ${axisNoun(edit)} yet`;
    const links =
      this.hyperlinkTable ??
      (this.layout.sections.some((s) => s.local === 'hyperlinks')
        ? this.hyperlinks
        : undefined);
    // Notes may be in the file without a drawing to show them.
    const notes =
      this.noteSet ??
      (this.layout.sections.some((s) => s.local === 'legacyDrawing') ||
      this.noteSources.comments ||
      this.noteSources.threaded
        ? this.notes
        : undefined);
    const drawing =
      this.drawingSet ??
      (this.layout.sections.some((s) => s.local === 'drawing')
        ? this.drawing
        : undefined);
    const across = edit.axis === 'row' ? 'col' : 'row';
    const crossing = this.section(breaksElement(across));
    if (crossing && !breaksReachAll(crossing, across, this.ns.bindings))
      return (
        'the sheet has page breaks reaching part of it, which cannot follow ' +
        `${axisNoun(edit)} yet`
      );
    for (const [local, name] of Object.entries(SQREF_SECTIONS)) {
      const section = this.section(local);
      const trouble = section && sqrefsRefusal(section, this.ns.bindings);
      if (trouble)
        return (
          `the sheet has ${name} ${trouble}, ` +
          `which cannot follow ${axisNoun(edit)} yet`
        );
    }
    for (const axis of ['row', 'col'] as const) {
      const section = this.section(breaksElement(axis));
      const trouble = section && breaksRefusal(section, this.ns.bindings);
      if (trouble)
        return (
          `the sheet has page breaks ${trouble}, ` +
          `which cannot follow ${axisNoun(edit)} yet`
        );
    }
    const controls = this.controlsSection();
    const bad =
      controls &&
      controlAnchorsRefusal(this.controlsNow(controls), this.ns.bindings, edit);
    if (bad) return `${bad}, which cannot follow ${axisNoun(edit)} yet`;
    const reason =
      links?.checkShift(edit) ??
      notes?.checkShift(edit) ??
      drawing?.checkShift(edit) ??
      this.checkRules(edit, scope);
    if (reason) return reason;
    const merges = this.merges.checkShift(edit);
    if (merges) return merges;
    if (
      edit.axis === 'col' &&
      this.columns.ranges.some((r) => r.max >= edit.at)
    ) {
      if (this.colsOpaque) return `its ${COLS_FOREIGN}`;
      if (this.columns.hasKept && this.columns.wouldStrand(edit))
        return `its ${COLS_EMPTIED}`;
    }
    const filter = this.section('autoFilter');
    if (filter && filterHasExtensions(filter, this.ns.bindings))
      return `its autofilter holds extensions, which cannot follow ${axisNoun(edit)} yet`;
    const rowAxis = edit.axis === 'row';
    if (edit.count > 0) {
      // The last row or column holding a cell.
      let last = 0;
      for (const [r, row] of this.rows) {
        if (rowAxis) {
          if (row.cells.size > 0) last = Math.max(last, r);
        } else for (const c of row.cells.keys()) last = Math.max(last, c);
      }
      const max = rowAxis ? MAX_ROWS : MAX_COLUMNS;
      if (last >= edit.at && last + edit.count > max)
        return rowAxis
          ? `it would push row ${last} past the sheet's last row`
          : `it would push column ${columnName(last)} past the sheet's last column`;
    }
    for (const [key, range] of this.arrays) {
      const [r, c] = key.split(':').map(Number) as [number, number];
      const value = this.cell(r, c)?.value;
      if (value?.kind === 'formula' && value.dynamic) continue;
      const at = edit.at;
      const last = edit.count > 0 ? at : at - edit.count - 1;
      const [first, end] = rowAxis
        ? [range.top, range.bottom]
        : [range.left, range.right];
      const cut =
        edit.count > 0
          ? first < at && at <= end
          : first <= last && end >= at && !(first >= at && end <= last);
      if (cut)
        return `it would change part of the array formula ${formatRange(range)}`;
    }
    return undefined;
  }

  /**
   * Inserts or deletes rows or columns: cells, row or column properties,
   * array formulas, merges, the autofilter, hyperlinks, notes and drawings
   * move; formulas on this sheet are moved by the caller with every other
   * sheet's. Check with {@link checkEdit} first.
   */
  shiftAxis(edit: AxisEdit): void {
    this.moves++;
    const rowAxis = edit.axis === 'row';
    if (rowAxis) {
      const rows = new Map<number, RowRecord>();
      for (const [r, row] of this.rows) {
        const moved = shiftIndex(r, edit);
        if (moved !== undefined) rows.set(moved, row);
      }
      this.rows.clear();
      for (const [r, row] of [...rows].sort((a, b) => a[0] - b[0]))
        this.rows.set(r, row);
    } else {
      for (const row of this.rows.values()) {
        const cells: [number, CellRecord][] = [];
        for (const [c, cell] of row.cells) {
          const moved = shiftIndex(c, edit);
          if (moved !== undefined) cells.push([moved, cell]);
        }
        row.cells.clear();
        for (const [c, cell] of cells.sort((a, b) => a[0] - b[0]))
          row.cells.set(c, cell);
      }
      if (this.columns.shift(edit)) this.outlineChanged = true;
    }
    const arrays = new Map<string, CellRange>();
    for (const [key, range] of this.arrays) {
      const [r, c] = key.split(':').map(Number) as [number, number];
      const row = rowAxis ? shiftIndex(r, edit) : r;
      const col = rowAxis ? c : shiftIndex(c, edit);
      const moved = shiftRange(range, edit);
      if (row === undefined || col === undefined || moved === undefined)
        continue;
      arrays.set(`${row}:${col}`, moved);
      const cell = this.cell(row, col)!;
      const value = cell.value as FormulaValue;
      cell.value = { ...value, array: { ref: formatRange(moved) } };
    }
    this.arrays.clear();
    for (const [key, range] of arrays) this.arrays.set(key, range);
    this.merges.shift(edit);
    this.hyperlinkTable?.shift(edit);
    this.noteSet?.shift(edit);
    this.drawingSet?.shift(edit);
    // Page breaks are on one axis and reach across the other, which an
    // edit of that other axis leaves alone (see {@link shiftBreaks}).
    const breaks = this.section(breaksElement(edit.axis));
    if (breaks)
      this.replaceSection(
        breaksElement(edit.axis),
        shiftBreaks(breaks, edit, this.ns.bindings),
      );
    for (const local of Object.keys(SQREF_SECTIONS)) {
      const section = this.section(local);
      if (section)
        this.replaceSection(
          local,
          shiftSqrefs(
            section,
            edit,
            this.ns.bindings,
            local === 'protectedRanges',
          ),
        );
    }
    const filter = this.section('autoFilter');
    if (filter)
      this.replaceSection(
        'autoFilter',
        shiftAutoFilter(filter, edit, this.ns.bindings),
      );
    this.change();
    this.valuesChanged = true;
  }

  /** The markup of a top-level element, as the sheet's text holds it. */
  private sectionText(section: SheetSection): string {
    return this.text.slice(section.open.start, section.end);
  }

  /**
   * The top-level element holding the sheet's form controls: `<controls>`
   * itself, or the `mc:AlternateContent` Excel wraps it in.
   */
  private controlsSection(): SheetSection | undefined {
    return this.layout.sections.find(
      (section) =>
        section.local === 'controls' ||
        (section.local === undefined &&
          holdsControls(this.sectionText(section), this.ns.bindings)),
    );
  }

  /**
   * The `mc:AlternateContent` holding a `<rowBreaks>` or `<colBreaks>`,
   * if the sheet wraps one that way. Excel resolves the wrapper and sees
   * the breaks in it; xcelljs does not reach inside, so it would read
   * none and write a second breaks element beside it.
   */
  private wrappedBreaks(local: string): SheetSection | undefined {
    return this.layout.sections.find(
      (section) =>
        section.local === undefined &&
        holdsBreaks(this.sectionText(section), local, this.ns.bindings),
    );
  }

  /**
   * Refuses page breaks the sheet keeps where xcelljs cannot reach them.
   * Moving the rows or columns of such a sheet is already refused: an
   * `mc:AlternateContent` holding anything but form controls blocks an
   * edit (see {@link structureBlockers}).
   */
  checkBreaksReachable(local: string): void {
    if (this.wrappedBreaks(local) !== undefined)
      throw new XcellError(
        `the sheet keeps its <${local}> inside markup compatibility ` +
          '(`mc:AlternateContent`), which xcelljs does not read or write yet',
      );
  }

  /**
   * Moves the sheet's form controls with the cells they are drawn over
   * (only `own` sheet's) and rewrites the cells their formulas name, `move`
   * reading each as a formula. Check with {@link checkEdit} first.
   */
  shiftControls(
    edit: AxisEdit,
    move: (formula: string) => string,
    own: boolean,
  ): void {
    const section = this.controlsSection();
    if (own && section) {
      // Moved from where they are now, so edit after edit builds up.
      const markup = this.controlsNow(section);
      const moved = splice(
        markup,
        controlAnchorEdits(markup, 0, this.ns.bindings, edit),
      );
      if (moved !== markup) {
        this.controlsMarkup = moved;
        this.change();
      }
    }
    // A control of the VML drawing moves even where the sheet names none.
    const legacy =
      this.noteSet !== undefined ||
      this.layout.sections.some((item) => item.local === 'legacyDrawing');
    if (!legacy) return;
    const before = this.notes.isModified;
    this.notes.shiftControls(edit, move, own);
    if (this.notes.isModified !== before) this.change();
  }

  /** The markup of the sheet's form controls, as they are now. */
  private controlsNow(section: SheetSection): string {
    return this.controlsMarkup ?? this.sectionText(section);
  }

  /**
   * Says why the form controls on rows or columns `first` to `last` cannot
   * be put on the copies, as Excel puts one on each, or `undefined`.
   */
  private checkControlCopy(
    insert: AxisEdit,
    first: number,
    last: number,
    d: number,
    notes: SheetNotes | undefined,
  ): string | undefined {
    const { axis } = insert;
    const copied = this.planControlCopies(axis, first, last);
    const named = new Set(copied.map((one) => one.shapeId));
    // One the sheet does not name would have no `<control>` on the copies.
    for (const id of notes?.controlsOver(axis, first, last) ?? [])
      if (!named.has(id))
        return `the copies hold a form control the sheet does not name (shape ${id}), which copying cannot carry yet`;
    const section = this.controlsSection();
    if (!section) return undefined;
    const markup = this.controlsNow(section);
    const two = controlHoldersRefusal(markup, this.ns.bindings);
    if (two) return two;
    // Where the insert leaves them, which it refuses to move off the sheet.
    const pushed = controlAnchorsRefusal(markup, this.ns.bindings, insert);
    if (pushed) return pushed;
    if (copied.length === 0) return undefined;
    if (!this.noteContext)
      return 'form controls cannot be copied on this sheet';
    const shapes = new Set(this.notes.controlIds());
    const drawn = new Set((this.drawingSet ?? this.drawing).controlShapeIds());
    const noun = axis === 'row' ? 'row' : 'column';
    const [start, end] = axis === 'col' ? [0, 4] : [2, 6];
    for (const one of copied) {
      const what = `the form control ${JSON.stringify(one.name)}`;
      if (one.relationshipId === undefined)
        return `${what} names no properties part, which copying cannot carry yet`;
      if (!shapes.has(one.shapeId))
        return `${what} names shape ${one.shapeId}, which its VML drawing has not got`;
      if (!drawn.has(one.shapeId))
        return `${what} has no shape in the sheet's drawing, which copying it would need`;
      const moved = movedAnchorCells(one.anchor, insert)!;
      if (moved[start]! + d < 0)
        return `the copy of ${what} would start before the sheet's first ${noun}`;
      if (moved[end]! + d > (axis === 'row' ? MAX_ROWS : MAX_COLUMNS) - 1)
        return `the copy of ${what} would go past the sheet's end`;
    }
    return undefined;
  }

  /** Relationships to the properties parts of copied form controls. */
  private readonly controlRelationships: Relationship[] = [];

  /**
   * The form controls Insert Copied Cells would put on the copies of rows
   * or columns `first` to `last`, as Excel puts one on each.
   */
  planControlCopies(
    axis: AxisEdit['axis'],
    first: number,
    last: number,
  ): CopiedControl[] {
    const section = this.controlsSection();
    return section
      ? controlsCopied(
          this.controlsNow(section),
          this.ns.bindings,
          axis,
          first,
          last,
        )
      : [];
  }

  /** A relationship id no other relationship of the sheet has. */
  takeRelationshipId(): string {
    return this.ids.allocate();
  }

  /**
   * Copies each form control of `plans` `d` rows or columns on, as Excel's
   * paste does: a shape of its own in the VML drawing and in the drawing
   * part, over the cells the copy is drawn on, and properties of its own in
   * a part the sheet relates to. Check with {@link checkCopy} first.
   */
  copyControls(
    axis: AxisEdit['axis'],
    d: number,
    plans: readonly {
      readonly from: CopiedControl;
      readonly relationshipId: string;
      readonly target: string;
    }[],
  ): void {
    const shapes = this.notes.copyControls(
      plans.map(({ from }) => from.shapeId),
      axis,
      d,
      this.noteContext!,
      this.drawing.shapeIds(),
    );
    const section = this.controlsSection()!;
    const markup = this.controlsNow(section);
    // Excel numbers each copy's name on from the highest the sheet names.
    let next = nextControlNumber(markup, this.ns.bindings);
    const copies = new Map(
      plans.map(({ from, relationshipId }) => [
        from.shapeId,
        {
          shapeId: shapes.get(from.shapeId)!,
          relationshipId,
          name:
            withoutNumber(from.name) === from.name
              ? from.name
              : `${withoutNumber(from.name)}${next++}`,
        },
      ]),
    );
    this.controlsMarkup = withControlCopies(
      markup,
      this.ns.bindings,
      axis,
      d,
      copies,
    );
    this.drawing.copyControls(axis, d, copies);
    for (const { relationshipId, target } of plans)
      this.controlRelationships.push({
        id: relationshipId,
        type: CTRLPROP_RELATIONSHIP,
        target,
      });
    this.change();
  }

  /**
   * Says why rows or columns `first` to `last` cannot be copied to new ones
   * inserted at `at` (before the insert), or `undefined`: what copying does
   * not carry yet must not sit on them, and the new ones must not land
   * inside a range that would grow over them. The insert itself is checked
   * with {@link checkEdit}. Nothing is changed.
   */
  checkCopy(
    axis: AxisEdit['axis'],
    first: number,
    last: number,
    at: number,
    scope: ShiftScope,
  ): string | undefined {
    const rowAxis = axis === 'row';
    if (!rowAxis && this.colsOpaque) return `its ${COLS_FOREIGN}`;
    // A copied <col> is written beside its new neighbour, which may be
    // another <cols>; an attribute whose prefix only the source's <cols>
    // declares would land where that prefix is unbound.
    if (
      !rowAxis &&
      this.layout.cols.length > 1 &&
      this.columns.ranges.some(
        (r) =>
          r.min <= last &&
          r.max >= first &&
          r.attributes.some(
            (a) => a.name.includes(':') && !a.name.startsWith('xmlns:'),
          ),
      )
    )
      return 'a copied column carries an attribute of another namespace, which cannot follow it between <cols> elements';
    const span = (range: CellRange) =>
      rowAxis ? [range.top, range.bottom] : [range.left, range.right];
    const on = (range: CellRange) => {
      const [lo, hi] = span(range);
      return lo! <= last && hi! >= first;
    };
    const around = (range: CellRange) => {
      const [lo, hi] = span(range);
      return lo! < at && at <= hi!;
    };
    const has = (local: string) =>
      this.layout.sections.some((s) => s.local === local);
    const { links, validations, formats } = this.copiedFeatures();
    const count = last - first + 1;
    // Where the copies go from the originals, once the insert moved them.
    const d = at - (at <= first ? first + count : first);
    const [dRow, dCol] = rowAxis ? [d, 0] : [0, d];
    const source = this.band(axis, first, last);
    const insert: AxisEdit = { axis, at, count };
    // The copies are taken after the insert has moved the originals, so
    // the rules are asked about the band where it leaves them.
    const after = at <= first ? first + count : first;
    const taken = this.band(axis, after, after + count - 1);
    const refusal =
      links?.checkCopy(source) ??
      validations?.checkCopy(taken, dRow, dCol, insert) ??
      formats?.checkCopy(taken, dRow, dCol, insert);
    if (refusal) return refusal;
    const grown =
      validations?.checkAround(insert, first, last, scope) ??
      formats?.checkAround(insert, first, last, scope);
    if (grown) return grown;
    // A sparkline is copied from where the insert leaves it, so that is
    // where it is read.
    const ext = this.section('extLst');
    const drawn = refusalOf(() => {
      if (!ext) return;
      const { bindings } = this.ns;
      const moved = shiftSparklines(ext, insert, scope, bindings);
      copySparklines(moved, taken, dRow, dCol, bindings);
    });
    if (drawn) return drawn;
    const tables =
      this.tableSet ?? (has('tableParts') ? this.tables : undefined);
    const inside = (range: CellRange) => {
      const [lo, hi] = span(range);
      return lo! >= first && hi! <= last;
    };
    for (const table of tables?.list() ?? []) {
      const range = table.ref;
      // Part of a table is copied as plain cells (as in Excel); a whole one
      // as a new table (see copyTables), which may not meet the autofilter.
      if (on(range) && inside(range)) {
        const reason = tables!.checkCopy(table.name);
        if (reason) return reason;
        const ref = readAutoFilter(this.section('autoFilter'));
        const insert: AxisEdit = { axis, at, count };
        // An insert moves or grows ranges; none goes.
        const shifted = (r: CellRange) => shiftRange(r, insert)!;
        const copy = shifted(range);
        const target = rowAxis
          ? { ...copy, top: copy.top + d, bottom: copy.bottom + d }
          : { ...copy, left: copy.left + d, right: copy.right + d };
        if (ref && overlaps(shifted(readRange(ref)), target))
          return `the copy of table "${table.name}" would meet the autofilter`;
        // A merged range the insert grows over the copy would cut into it.
        for (const merge of this.merges.refs)
          if (overlaps(shifted(readRange(merge)), target))
            return `the copy of table "${table.name}" would meet the merged range ${merge}`;
        continue;
      }
      if (on(range))
        for (const [r, row] of this.rows) {
          if (rowAxis && (r < first || r > last)) continue;
          for (const [c, cell] of row.cells) {
            const at = { row: r, col: c };
            if (
              (rowAxis || (c >= first && c <= last)) &&
              rangeContains(range, at) &&
              cell.value.kind === 'formula' &&
              mentionsOwnTable(cell.value.formula)
            )
              return `cell ${formatAddress(at)} holds a structured reference without a table name, which copying out of table "${table.name}" cannot carry yet`;
          }
        }
      // Inside a table, the copies would become table rows or columns.
      if (around(range))
        return `the copies would land inside table "${table.name}"`;
    }
    const notes = this.notesIfAny;
    const control = this.checkControlCopy(
      { axis, at, count },
      first,
      last,
      d,
      notes,
    );
    if (control) return control;
    const noted = (notes?.list() ?? [])
      .filter(([row, col]) =>
        on({ top: row, bottom: row, left: col, right: col }),
      )
      .map(([row, col]) => ({ row, col }));
    if (noted.length > 0) {
      if (!this.noteContext) return 'notes cannot be added to this sheet';
      const reason = notes!.checkCopy(noted);
      if (reason) return reason;
    }
    const drawing =
      this.drawingSet ?? (has('drawing') ? this.drawing : undefined);
    const moved = at <= first ? count : 0;
    const anchors = drawing?.checkCopy(
      { axis, at, count },
      first + moved,
      last + moved,
      d,
    );
    if (anchors) return anchors;
    let refused: string | undefined;
    // A merged range the insert grows over the copies keeps them empty
    // (Excel); merged ranges or array formulas copied into it cannot be.
    const cross = (range: CellRange) =>
      rowAxis ? [range.left, range.right] : [range.top, range.bottom];
    const merged = this.merges.refs.map(readRange);
    // The spans across the copy of what is copied: sorted by start, with
    // the furthest end so far, to find one meeting a span at once.
    const copied = [...merged, ...this.arrays.values()]
      .filter(on)
      .map(cross)
      .sort((a, b) => a[0]! - b[0]!);
    const reach: number[] = [];
    for (const [, end] of copied)
      reach.push(Math.max(end!, reach.at(-1) ?? -Infinity));
    const meetsCopied = (range: CellRange) => {
      const [p, q] = cross(range);
      // The last span starting at or before q.
      let lo = 0;
      let hi = copied.length;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (copied[mid]![0]! <= q!) lo = mid + 1;
        else hi = mid;
      }
      return lo > 0 && reach[lo - 1]! >= p!;
    };
    this.merges.refs.forEach((ref, i) => {
      const range = merged[i]!;
      if (on(range) && !inside(range))
        refused ??= `it would copy part of the merged range ${ref}`;
      if (around(range) && meetsCopied(range))
        refused ??= `the copies would land inside the merged range ${ref}`;
    });
    if (refused) return refused;
    for (const range of this.arrays.values())
      if (on(range) && !inside(range))
        return `it would copy part of the array formula ${formatRange(range)}`;
    return this.resultMetadata((r) => r >= first && r <= last, rowAxis);
  }

  /** The hyperlinks, data validations and conditional formats a copy carries, when the sheet has any. */
  private copiedFeatures() {
    const has = (local: string) =>
      this.layout.sections.some((s) => s.local === local);
    return {
      links:
        this.hyperlinkTable ??
        (has('hyperlinks') ? this.hyperlinks : undefined),
      validations:
        this.validationTable ??
        (has('dataValidations') || this.hasValidationExtensions()
          ? this.validations
          : undefined),
      // The Excel 2010 rules of the `<extLst>` are copied through the same
      // model, which a sheet may hold without a 2007 element of its own.
      formats:
        this.formatTable ??
        (has('conditionalFormatting') || this.hasCfExtensions()
          ? this.conditionalFormats
          : undefined),
    };
  }

  /** The sheet's drawing, read on the first edit of a sheet that has one. */
  private get drawingIfAny(): SheetDrawing | undefined {
    return (
      this.drawingSet ??
      (this.layout.sections.some((s) => s.local === 'drawing')
        ? this.drawing
        : undefined)
    );
  }

  /** Whether the sheet has a drawing holding anything (reading it adds none). */
  private get hasDrawing(): boolean {
    return (
      this.layout.sections.some((s) => s.local === 'drawing') ||
      (this.drawingSet?.list().length ?? 0) > 0
    );
  }

  /** The sheet's notes, read on the first edit of a sheet that has any. */
  private get notesIfAny(): SheetNotes | undefined {
    return (
      this.noteSet ??
      (this.layout.sections.some((s) => s.local === 'legacyDrawing') ||
      this.noteSources.comments ||
      this.noteSources.threaded
        ? this.notes
        : undefined)
    );
  }

  /** Rows or columns `first` to `last`, as a range across the sheet. */
  private band(axis: AxisEdit['axis'], first: number, last: number): CellRange {
    return axis === 'row'
      ? { top: first, bottom: last, left: 1, right: MAX_COLUMNS }
      : { top: 1, bottom: MAX_ROWS, left: first, right: last };
  }

  /**
   * Copies rows or columns `first` to `first + count - 1` onto the empty
   * ones at `at` (just inserted): cells with their styles, formulas read
   * from the new place (relative references move, as Excel's paste does),
   * array formulas, merges, hyperlinks, data validations, conditional
   * formats, and row or column properties (a hidden column's copy is shown
   * at the default width, as in Excel; a zero width hides a column too). Check with {@link checkCopy} before
   * the insert.
   */
  /**
   * Why a copy cannot carry a cell holding a formula's result with value
   * metadata (`vm`), or `undefined`. A copy keeps the `vm` of a plain
   * value: the metadata belongs to the workbook and many cells may name
   * the same record. A formula's metadata describes the result cached for
   * *that* formula, though, and a copy of it may give another one — its
   * references move, or it reads the sheet it is on. The cells an array
   * formula spills into hold results of its formula too.
   *
   * Only cells that have a `vm` are looked at, since a sheet of plain
   * values should not pay for the array ranges it does not meet.
   */
  resultMetadata(
    within: (index: number) => boolean,
    rowAxis = true,
  ): string | undefined {
    const spilled = (row: number, col: number) => {
      for (const range of this.arrays.values())
        if (
          row >= range.top &&
          row <= range.bottom &&
          col >= range.left &&
          col <= range.right
        )
          return true;
      return false;
    };
    for (const [r, row] of this.rows)
      for (const [c, cell] of row.cells)
        if (
          cell.attributes?.some((a) => a.name === 'vm') &&
          within(rowAxis ? r : c) &&
          (cell.value.kind === 'formula' || spilled(r, c))
        )
          return `cell ${formatAddress({ row: r, col: c })} holds a formula's result with metadata (vm), which copying cannot carry yet`;
    return undefined;
  }

  pasteAxis(
    axis: AxisEdit['axis'],
    first: number,
    count: number,
    at: number,
    /** Tables copied whole: their names, and their copies'. */
    renames: ReadonlyMap<string, string> = new Map(),
    /** `vm` values a copy may carry (see {@link MetadataPart.copiedValues}). */
    copiedValues: ReadonlySet<number> = new Set(),
  ): void {
    const rowAxis = axis === 'row';
    const d = at - first;
    const [dRow, dCol] = rowAxis ? [d, 0] : [0, d];
    const inBand = (i: number) => i >= first && i < first + count;
    const copy = (r: number, c: number, cell: CellRecord): CellRecord => {
      let value = cell.value;
      if (value.kind === 'formula') {
        const { array, ...rest } = value;
        let formula = translateFormula(value.formula, dRow, dCol);
        // References to a table copied whole name its copy (Excel).
        for (const [from, to] of renames)
          formula = renameTableReferences(formula, from, to);
        const moved = { ...rest, formula };
        if (array) {
          const range = parseRange(array.ref)!;
          const target = {
            top: range.top + dRow,
            bottom: range.bottom + dRow,
            left: range.left + dCol,
            right: range.right + dCol,
          };
          this.arrays.set(`${r + dRow}:${c + dCol}`, target);
          value = { ...moved, array: { ref: formatRange(target) } };
        } else value = moved;
      }
      const record: CellRecord = { value, style: cell.style };
      // Cell metadata belongs to the original; a dynamic array gets its own.
      // A value's metadata comes along only where its type says it is
      // copied, which is what Excel's own paste goes by.
      const attributes = cell.attributes?.filter(
        (a) =>
          a.name !== 'cm' &&
          // The number names the record, however the attribute spells it.
          (a.name !== 'vm' ||
            copiedValues.has(unsignedInt(a.value) ?? Number.NaN)),
      );
      if (attributes && attributes.length > 0) record.attributes = attributes;
      if (cell.formulaAttributes)
        record.formulaAttributes = [...cell.formulaAttributes];
      if (cell.formulaComments)
        record.formulaComments = { ...cell.formulaComments };
      // Only while the formula is still the text that markup held.
      if (cell.formulaXml) record.formulaXml = cell.formulaXml;
      if (cell.inlineXml) record.inlineXml = cell.inlineXml;
      if (cell.extra) record.extra = cell.extra;
      return record;
    };
    if (rowAxis) {
      for (let r = first; r < first + count; r++) {
        const row = this.rows.get(r);
        if (!row) continue;
        const cells = new Map<number, CellRecord>();
        for (const [c, cell] of row.cells) cells.set(c, copy(r, c, cell));
        const record: RowRecord = { attributes: [...row.attributes], cells };
        if (row.extra) record.extra = row.extra;
        this.rows.set(r + d, record);
        if (getAttribute(row.attributes, 'outlineLevel'))
          this.outlineChanged = true;
      }
      const rows = [...this.rows].sort((a, b) => a[0] - b[0]);
      this.rows.clear();
      for (const [r, row] of rows) this.rows.set(r, row);
    } else {
      for (const [r, row] of this.rows) {
        const copies: [number, CellRecord][] = [];
        for (const [c, cell] of row.cells)
          if (inBand(c)) copies.push([c + d, copy(r, c, cell)]);
        if (copies.length === 0) continue;
        const cells = [...row.cells, ...copies].sort((a, b) => a[0] - b[0]);
        row.cells.clear();
        for (const [c, cell] of cells) row.cells.set(c, cell);
      }
      for (let c = first; c < first + count; c++) {
        // A hidden column's copy is shown, at the default width (Excel). A
        // width of 0 hides a column as the flag does — Excel 16.115 drew a
        // column stored `width="0"` with no flag exactly as a flagged one,
        // 0 pixels wide (2026-11-25) — so its copy is shown too.
        const source = this.columnAttributes(c);
        const hidden =
          isTrue(getAttribute(source, 'hidden')) ||
          Number(getAttribute(source, 'width')) === 0;
        const dropped = hidden
          ? ['hidden', 'width', 'customWidth']
          : ['hidden'];
        let attributes = source.filter((a) => !dropped.includes(a.name));
        if (attributes.length === 0) continue;
        // A <col> without a width may be drawn zero-wide: give it the default.
        if (getAttribute(attributes, 'width') === undefined) {
          const width =
            this.sheetFormatAttribute('defaultColWidth') ??
            String(FALLBACK_COLUMN_WIDTH);
          attributes = [{ name: 'width', value: width }, ...attributes];
          this.syntheticWidths.add(c + d);
        }
        this.columns.update(c + d, () => attributes);
        if (getAttribute(attributes, 'outlineLevel'))
          this.outlineChanged = true;
      }
    }
    // Copies inside a merged range grown over them stay empty, as Excel
    // leaves them (the range's first cell is above or left of them).
    // Only the cells there are: the copies, in the inserted rows (columns).
    // A merged range on one is one the insert grew (copied ones come next).
    const start = first + d;
    if (this.merges.size > 0)
      for (const [r, row] of this.rows) {
        if (rowAxis && (r < start || r >= start + count)) continue;
        for (const c of [...row.cells.keys()])
          if (
            (rowAxis || (c >= start && c < start + count)) &&
            this.merges.at(r, c)
          )
            row.cells.delete(c);
      }
    for (const ref of this.merges.refs) {
      const range = parseRange(ref)!;
      const [lo, hi] = rowAxis
        ? [range.top, range.bottom]
        : [range.left, range.right];
      if (inBand(lo) && inBand(hi))
        this.merges.add({
          top: range.top + dRow,
          bottom: range.bottom + dRow,
          left: range.left + dCol,
          right: range.right + dCol,
        });
    }
    const { links, validations, formats } = this.copiedFeatures();
    const source = this.band(axis, first, first + count - 1);
    // Excel copies a protected range onto the copies, as it copies what a
    // cell is, and leaves an ignored error off them.
    const protectedRanges = this.section('protectedRanges');
    if (protectedRanges)
      this.replaceSection(
        'protectedRanges',
        copySqrefs(protectedRanges, source, dRow, dCol, this.ns.bindings),
      );
    links?.copy(source, dRow, dCol);
    validations?.copy(source, dRow, dCol);
    // Excel puts a conditional format on the copies, its Excel 2010 rules
    // and all: the copies of those are written here, named anew.
    const extensions = formats?.copy(source, dRow, dCol);
    if (extensions)
      this.replaceSection(
        'extLst',
        copyCfExtensions(this.section('extLst')!, extensions, this.ns.bindings),
      );
    this.editExtensions((ext) =>
      copySparklines(ext, source, dRow, dCol, this.ns.bindings),
    );
    // The drawing and notes were read by checkCopy when the sheet has any.
    this.drawingSet?.copy(axis, first, first + count - 1, d);
    const notes = this.noteSet;
    if (notes) {
      const moves = notes
        .list()
        .filter(([row, col]) => inBand(rowAxis ? row : col))
        .map(([row, col]) => ({
          from: { row, col },
          to: { row: row + dRow, col: col + dCol },
        }));
      notes.copy(moves, this.noteContext!);
    }
    this.change();
    this.valuesChanged = true;
  }

  /**
   * The tables all of whose cells are on rows or columns `first` to
   * `last`, which a copy of them copies whole.
   */
  wholeTables(
    axis: AxisEdit['axis'],
    first: number,
    last: number,
  ): TableModel[] {
    // checkCopy has read the tables when the sheet has any.
    return (this.tableSet?.list() ?? []).filter(({ ref }) =>
      axis === 'row'
        ? ref.top >= first && ref.bottom <= last
        : ref.left >= first && ref.right <= last,
    );
  }

  /**
   * Copies tables whole `dRow` rows down and `dCol` columns right, each as
   * its copy (see {@link SheetTables.copy}), after {@link pasteAxis}.
   */
  copyTables(
    copies: readonly {
      readonly name: string;
      readonly copy: { readonly name: string; readonly id: number };
      readonly partName: string;
      readonly target: string;
    }[],
    dRow: number,
    dCol: number,
  ): void {
    // Every table copied names its copy, in each other's formulas too.
    const translate = (formula: string) => {
      let out = translateFormula(formula, dRow, dCol);
      for (const { name, copy } of copies)
        out = renameTableReferences(out, name, copy.name);
      return out;
    };
    for (const { name, copy, partName, target } of copies)
      this.tables.copy(name, copy, dRow, dCol, translate, partName, target);
  }

  /**
   * Keeps `outlineLevelRow` as set instead of deriving it from the rows. The
   * streaming writer declares it before the first row and keeps no rows.
   */
  declareRowOutline(): void {
    this.rowOutlineDeclared = true;
  }

  /**
   * Writes `level` as the sheet's outline depth outright, so the rows' or
   * columns' own levels no longer set it. The attribute is a summary:
   * Excel showed the same groups whether the sheet said `2` or said
   * nothing at all (16.115.2 measured, 2026-12-03), and a sheet saying 3
   * over one level of groups opened without being repaired.
   *
   * `0` is written out as well, unlike the depth derived from the rows.
   * Leaving it unsaid would read back as the depth the rows are grouped
   * to, which is not what was said.
   */
  declareOutlineLevel(axis: 'row' | 'column', level: number): void {
    if (axis === 'row') this.rowOutlineDeclared = true;
    else this.colOutlineDeclared = true;
    this.setSheetFormatAttribute(outlineLevelAttribute(axis), String(level));
  }

  /**
   * The outline depth `<sheetFormatPr>` carries: the declared one, the
   * depth the rows and columns are grouped to once any group has moved,
   * else what the file itself said.
   */
  outlineLevel(axis: 'row' | 'column'): number {
    const declared =
      axis === 'row' ? this.rowOutlineDeclared : this.colOutlineDeclared;
    const written = this.sheetFormatAttribute(outlineLevelAttribute(axis));
    if (written === undefined) return this.deepestOutline(axis);
    if (declared || !this.outlineChanged) return Number(written);
    return this.deepestOutline(axis);
  }

  /**
   * The outline depth the sheet's own `<sheetFormatPr>` says, read from the
   * file or set; 0 where it says none, however deep the groups go.
   */
  saidOutlineLevel(axis: 'row' | 'column'): number {
    return Number(this.sheetFormatAttribute(outlineLevelAttribute(axis)) ?? 0);
  }

  /** The deepest group (outline) level any row or column is in; 0 when none is grouped. */
  private deepestOutline(axis: 'row' | 'column'): number {
    const groups =
      axis === 'row'
        ? [...this.rows.values()].map((row) => row.attributes)
        : this.columns.ranges.map((range) => range.attributes);
    let level = 0;
    for (const attributes of groups)
      level = Math.max(
        level,
        Number(getAttribute(attributes, 'outlineLevel') ?? 0),
      );
    return level;
  }

  /** Raw `<row>` attributes (height, hidden, outline level, style, …). */
  rowAttributes(row: number): readonly XmlAttribute[] {
    return this.rows.get(row)?.attributes ?? [];
  }

  /** Replaces a row's attributes. A row left with no attributes and no cells is removed. */
  updateRow(
    row: number,
    update: (attributes: readonly XmlAttribute[]) => XmlAttribute[],
  ): void {
    checkPosition(row, 1);
    const record: RowRecord = this.rows.get(row) ?? {
      attributes: [],
      cells: new Map(),
    };
    const before = getAttribute(record.attributes, 'outlineLevel');
    record.attributes = update(record.attributes);
    if (getAttribute(record.attributes, 'outlineLevel') !== before)
      this.outlineChanged = true;
    if (
      record.attributes.length === 0 &&
      record.cells.size === 0 &&
      !record.extra
    )
      this.rows.delete(row);
    else this.rows.set(row, record);
    this.change();
  }

  /** Whether any `<cols>` holds markup that rewriting it would lose. */
  private get colsOpaque(): boolean {
    return this.layout.cols.some((block) => block.opaque);
  }

  /** Raw `<col>` attributes of the range holding `col` (width, hidden, style, …). */
  columnAttributes(col: number): readonly XmlAttribute[] {
    return this.columns.find(col)?.attributes ?? [];
  }

  /** Replaces one column's attributes, splitting the range that holds it. */
  updateColumn(
    col: number,
    update: (attributes: readonly XmlAttribute[]) => XmlAttribute[],
  ): void {
    this.checkLayoutOpen();
    checkPosition(1, col);
    if (this.colsOpaque)
      throw new WriteError(
        `cannot change column ${columnName(col)}: the sheet's ${COLS_FOREIGN}`,
      );
    const before = getAttribute(this.columnAttributes(col), 'outlineLevel');
    if (!this.columns.update(col, update))
      throw new WriteError(
        `cannot change column ${columnName(col)}: the sheet's ${COLS_EMPTIED}`,
      );
    if (getAttribute(this.columnAttributes(col), 'outlineLevel') !== before)
      this.outlineChanged = true;
    this.change();
  }

  /**
   * Refuses further column and sheet-default changes. The streaming writer
   * calls this once it has written `<cols>` and `<sheetFormatPr>`, which come
   * before the rows in the file.
   */
  /** The current markup of a top-level element (`'sheetViews'`, …), or `undefined` when absent. */
  section(local: string): string | undefined {
    const replaced = this.replaced.get(local);
    if (replaced !== undefined) return replaced || undefined;
    const section = this.layout.sections.find((s) => s.local === local);
    return section && this.text.slice(section.open.start, section.end);
  }

  /**
   * Replaces a top-level element with new markup, or removes it (`''`); a
   * missing one is inserted in schema order on write. Markup equal to the
   * current one changes nothing. Elements before `<sheetData>` are part of
   * the layout, fixed once a streamed sheet starts.
   */
  replaceSection(local: string, markup: string): void {
    if (markup === (this.section(local) ?? '')) return;
    if (WORKSHEET_ORDER.indexOf(local) < WORKSHEET_ORDER.indexOf('sheetData'))
      this.checkLayoutOpen();
    this.replaced.set(local, markup);
    this.change();
  }

  freezeLayout(reason: string): void {
    this.layoutFrozen = reason;
  }

  private checkLayoutOpen(): void {
    if (this.layoutFrozen !== undefined)
      throw new WriteError(this.layoutFrozen);
  }

  /**
   * Whether column `col`'s width was filled in by the API rather than read or
   * set: such a width is removed again when the column has nothing else.
   */
  isSyntheticWidth(col: number): boolean {
    return this.syntheticWidths.has(col);
  }

  setSyntheticWidth(col: number, synthetic: boolean): void {
    if (synthetic) this.syntheticWidths.add(col);
    else this.syntheticWidths.delete(col);
  }

  /** A `<sheetFormatPr>` attribute (`defaultRowHeight`, `defaultColWidth`, …). */
  sheetFormatAttribute(name: string): string | undefined {
    return getAttribute(this.sheetFormat, name);
  }

  setSheetFormatAttribute(name: string, value: string | undefined): void {
    this.checkLayoutOpen();
    this.sheetFormat = withAttribute(this.sheetFormat, name, value);
    this.sheetFormatChanged = true;
    this.change();
  }

  /**
   * How far below the baseline the font of a sheet's rows reaches
   * (`sheetFormatPr/@x14ac:dyDescent`). The attribute is Excel 2009's,
   * in a namespace of its own: it is read by that namespace whatever
   * prefix the file binds it to.
   */
  get rowDescent(): number | undefined {
    const name = this.descentAttribute();
    const value =
      name === undefined ? undefined : getAttribute(this.sheetFormat, name);
    return value === undefined ? undefined : Number(value);
  }

  setRowDescent(value: number | undefined): void {
    this.checkLayoutOpen();
    const written = this.descentAttribute();
    if (value === undefined) {
      // Taking off what is not there changes nothing: a sheet with no
      // `<sheetFormatPr>` would otherwise be given one.
      if (written === undefined) return;
      this.sheetFormat = withAttribute(this.sheetFormat, written, undefined);
    } else if (written === undefined) {
      const name = `${this.descentPrefix()}:dyDescent`;
      this.sheetFormat = withAttribute(this.sheetFormat, name, String(value));
    } else {
      this.sheetFormat = withAttribute(
        this.sheetFormat,
        written,
        String(value),
      );
      // A file written before this marked it — or by something that
      // does not — is marked now, while the value is being written.
      this.ignorePrefix(
        written.slice(0, written.indexOf(':')),
        bind(this.ns.bindings, this.sheetFormat),
      );
    }
    this.sheetFormatChanged = true;
    this.change();
  }

  /**
   * A prefix bound to Excel 2009's namespace to write `dyDescent` with,
   * declared on `<sheetFormatPr>` where the sheet binds none. An
   * attribute with no prefix is in no namespace, so only a prefix will
   * do, and a prefix with no declaration is not well-formed XML.
   */
  private descentPrefix(): string {
    // In this element's scope, which may rebind what the sheet bound.
    const scope = bind(this.ns.bindings, this.sheetFormat);
    let prefix = [...scope].find(
      ([bound, uri]) => bound !== '' && uri === NS_X14AC,
    )?.[0];
    if (prefix === undefined) {
      // A prefix no one else here is using, so nothing already written
      // is read as saying something else.
      prefix = X14AC_PREFIX;
      for (let n = 2; scope.has(prefix); n++) prefix = `${X14AC_PREFIX}${n}`;
      this.sheetFormat = withAttribute(
        this.sheetFormat,
        `xmlns:${prefix}`,
        NS_X14AC,
      );
    }
    // Excel marks the prefix ignorable, so a reader that knows nothing
    // of it may drop what it spells (MS-XLSX, the worksheet part).
    this.ignorePrefix(prefix, scope);
    return prefix;
  }

  /** Marks `prefix` ignorable on this element, as Excel marks it. */
  private ignorePrefix(
    prefix: string,
    scope: ReadonlyMap<string, string>,
  ): void {
    // The element's own `Ignorable`, whatever it spells the namespace:
    // a second one under another prefix would be the same attribute
    // twice, which is no XML.
    const written = this.sheetFormat.find(({ name }) => {
      const colon = name.indexOf(':');
      if (colon === -1 || name.slice(colon + 1) !== 'Ignorable') return false;
      return scope.get(name.slice(0, colon)) === NS_MARKUP_COMPATIBILITY;
    })?.name;
    if (written !== undefined) {
      const said = getAttribute(this.sheetFormat, written)!;
      const names = said.split(/\s+/).filter(Boolean);
      if (names.includes(prefix)) return;
      this.sheetFormat = withAttribute(
        this.sheetFormat,
        written,
        [...names, prefix].join(' '),
      );
      return;
    }
    let mc = [...scope].find(
      ([bound, uri]) => bound !== '' && uri === NS_MARKUP_COMPATIBILITY,
    )?.[0];
    if (mc === undefined) {
      mc = 'mc';
      for (let n = 2; scope.has(mc); n++) mc = `mc${n}`;
      this.sheetFormat = withAttribute(
        this.sheetFormat,
        `xmlns:${mc}`,
        NS_MARKUP_COMPATIBILITY,
      );
    }
    this.sheetFormat = withAttribute(
      this.sheetFormat,
      `${mc}:Ignorable`,
      prefix,
    );
  }

  /** The `dyDescent` attribute as the element spells it, if it has one. */
  private descentAttribute(): string | undefined {
    const bindings = bind(this.ns.bindings, this.sheetFormat);
    return this.sheetFormat.find(({ name }) => {
      const colon = name.indexOf(':');
      if (colon === -1 || name.slice(colon + 1) !== 'dyDescent') return false;
      return bindings.get(name.slice(0, colon)) === NS_X14AC;
    })?.name;
  }

  /**
   * The style a cell without its own record displays: the row's style when the
   * row has `customFormat`, else its column's style, else the default (0).
   */
  inheritedStyle(row: number, col: number): number {
    return this.rowStyle(row) ?? this.columnStyle(col);
  }

  /** The row's own style, when it has one (`customFormat`); it overrides column styles. */
  rowStyle(row: number): number | undefined {
    const rowAttributes = this.rowAttributes(row);
    const rowStyle = getAttribute(rowAttributes, 's');
    return isTrue(getAttribute(rowAttributes, 'customFormat')) &&
      rowStyle !== undefined
      ? Number(rowStyle)
      : undefined;
  }

  /** The column's default style (0 when it has none). */
  columnStyle(col: number): number {
    return Number(getAttribute(this.columnAttributes(col), 'style') ?? 0);
  }

  /** The smallest range holding every cell, or `undefined` for an empty sheet. */
  usedRange(): CellRange | undefined {
    let top = Infinity;
    let left = Infinity;
    let bottom = 0;
    let right = 0;
    for (const [r, row] of this.rows) {
      for (const c of row.cells.keys()) {
        top = Math.min(top, r);
        bottom = Math.max(bottom, r);
        left = Math.min(left, c);
        right = Math.max(right, c);
      }
    }
    return bottom === 0 ? undefined : { top, left, bottom, right };
  }

  /** The part's new text, or `undefined` when nothing changed. */
  serialize(context: SheetContext): string | undefined {
    if (!this.isModified) return undefined;
    return this.render(context);
  }

  /** The part's text with the changes made, changed or not (for a copy of the sheet). */
  render(context: SheetContext): string {
    if (this.ns.strict)
      throw new WriteError('editing Strict OOXML workbooks is not supported');
    const encoder = new CellEncoder(this.ns, context);
    const q = (local: string) => this.ns.qualify(local);
    const parts: string[] = [];
    for (const r of [...this.rows.keys()].sort((a, b) => a - b))
      parts.push(encoder.row(r, this.rows.get(r)!));

    // Elements inserted at the same place must follow the schema order: sort
    // by it (splice keeps the given order for insertions at one position).
    const edits: Edit[] = [...this.layoutEdits(), ...this.sectionEdits()]
      .sort((a, b) => a[0] - b[0])
      .map(([, edit]) => edit);
    const body = parts.join('');
    const { open, close } = this.layout.sheetData;
    if (open.start === close.start) {
      edits.push({
        start: open.start,
        end: open.end,
        text: body
          ? `<${q('sheetData')}>${body}</${q('sheetData')}>`
          : this.text.slice(open.start, open.end),
      });
    } else {
      edits.push({ start: open.end, end: close.start, text: body });
    }
    const dimension = this.layout.dimension;
    if (dimension) {
      const used = this.usedRange();
      const tag = this.text.slice(dimension.start, dimension.end);
      edits.push({
        start: dimension.start,
        end: dimension.end,
        text: setAttribute(tag, 'ref', used ? formatRange(used) : 'A1'),
      });
    }
    return splice(this.text, edits);
  }

  /** Edits for the elements after `<sheetData>` that changed (merges, …). */
  private sectionEdits(): RankedEdit[] {
    const edits: RankedEdit[] = [];
    const controls = this.controlsSection();
    if (controls && this.controlsMarkup !== undefined)
      edits.push([
        rank('controls'),
        {
          start: controls.open.start,
          end: controls.end,
          text: this.controlsMarkup,
        },
      ]);
    const { sections, rootClose } = this.layout;
    for (const [local, markup] of this.replaced) {
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        local,
        () => markup,
      );
      if (edit) edits.push([rank(local), edit]);
    }
    if (this.hyperlinkTable?.isModified) {
      const table = this.hyperlinkTable;
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        'hyperlinks',
        (start) => {
          if (table.size === 0) return '';
          const name = start?.name ?? this.ns.qualify('hyperlinks');
          return `${start?.open ?? `<${name}>`}${table.body()}</${name}>`;
        },
      );
      if (edit) edits.push([rank('hyperlinks'), edit]);
    }
    if (this.validationTable?.isModified) {
      const table = this.validationTable;
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        'dataValidations',
        (start) => {
          if (table.size === 0) return '';
          const scope = Scope.of(this.ns).enter(start?.attributes ?? []);
          const { xml, count } = table.body(scope);
          const name = start?.name ?? this.ns.qualify('dataValidations');
          const open = start
            ? setAttribute(start.open, 'count', String(count))
            : `<${name} count="${count}">`;
          return `${open}${xml}</${name}>`;
        },
      );
      if (edit) edits.push([rank('dataValidations'), edit]);
    }
    if (this.formatTable?.isModified) {
      // The element repeats: each original one is edited on its own, and new
      // ones follow the last original one (or go in schema order).
      const { replaced, added } = this.formatTable.changes(Scope.of(this.ns));
      const originals = this.conditionalSections();
      for (const [index, text] of replaced) {
        const section = originals[index]!;
        edits.push([
          rank('conditionalFormatting'),
          { start: section.open.start, end: section.end, text },
        ]);
      }
      if (added) {
        const at =
          originals.length > 0
            ? originals[originals.length - 1]!.end
            : insertionPoint(sections, rootClose, 'conditionalFormatting');
        edits.push([
          rank('conditionalFormatting'),
          { start: at, end: at, text: added },
        ]);
      }
    }
    if (this.tableSet?.isModified) {
      const tables = this.tableSet;
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        'tableParts',
        (start) => {
          if (tables.size === 0) return '';
          const count = String(tables.size);
          const name = start?.name ?? this.ns.qualify('tableParts');
          const open = start
            ? setAttribute(start.open, 'count', count)
            : `<${name} count="${count}">`;
          return `${open}${tables.body()}</${name}>`;
        },
      );
      if (edit) edits.push([rank('tableParts'), edit]);
    }
    const drawing = this.drawingSet?.drawingElement();
    if (drawing !== undefined) {
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        'drawing',
        () => drawing,
      );
      if (edit) edits.push([rank('drawing'), edit]);
    }
    const legacyDrawing = this.noteSet?.legacyDrawing();
    if (legacyDrawing !== undefined) {
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        'legacyDrawing',
        () => legacyDrawing,
      );
      if (edit) edits.push([rank('legacyDrawing'), edit]);
    }
    if (this.merges.isModified) {
      const edit = sectionEdit(
        this.text,
        sections,
        rootClose,
        'mergeCells',
        (start) => {
          if (this.merges.size === 0) return '';
          const count = String(this.merges.size);
          const name = start?.name ?? this.ns.qualify('mergeCells');
          const open = start
            ? setAttribute(start.open, 'count', count)
            : `<${name} count="${count}">`;
          const scope = Scope.of(this.ns).enter(start?.attributes ?? []);
          return `${open}${this.merges.body(scope)}</${name}>`;
        },
      );
      if (edit) edits.push([rank('mergeCells'), edit]);
    }
    return edits;
  }

  /** Edits for `<sheetFormatPr>` and `<cols>`, inserted in schema order when missing. */
  private layoutEdits(): RankedEdit[] {
    const q = (local: string) => this.ns.qualify(local);
    const edits: RankedEdit[] = [];
    const { sheetData, cols, sheetFormat } = this.layout;
    // CT_Worksheet order: … sheetFormatPr, cols, sheetData …
    const beforeCols = cols[0]?.open.start ?? sheetData.open.start;

    if (this.outlineChanged) {
      const set = (name: string, level: number) => {
        if (level > 0 || this.sheetFormatAttribute(name) !== undefined)
          this.sheetFormat = withAttribute(
            this.sheetFormat,
            name,
            level > 0 ? String(level) : undefined,
          );
      };
      if (!this.rowOutlineDeclared)
        set('outlineLevelRow', this.deepestOutline('row'));
      if (!this.colOutlineDeclared)
        set('outlineLevelCol', this.deepestOutline('column'));
      this.sheetFormatChanged = true;
    }
    if (this.sheetFormatChanged) {
      // defaultRowHeight is required by CT_SheetFormatPr.
      if (this.sheetFormatAttribute('defaultRowHeight') === undefined)
        this.sheetFormat = [
          { name: 'defaultRowHeight', value: '15' },
          ...this.sheetFormat,
        ];
      const attributes = formatAttributes(this.sheetFormat);
      if (sheetFormat) {
        const selfClosing = this.text
          .slice(sheetFormat.span.start, sheetFormat.span.end)
          .endsWith('/>');
        edits.push([
          rank('sheetFormatPr'),
          {
            start: sheetFormat.span.start,
            end: sheetFormat.span.end,
            // The element's own name: a start tag spelled another way
            // than the end tag that stays is not XML at all.
            text: `<${sheetFormat.name}${attributes}${selfClosing ? '/>' : '>'}`,
          },
        ]);
      } else {
        edits.push([
          rank('sheetFormatPr'),
          {
            start: beforeCols,
            end: beforeCols,
            text: `<${q('sheetFormatPr')}${attributes}/>`,
          },
        ]);
      }
    }
    if (this.columns.isModified) {
      if (cols.length === 0) {
        const markup = this.columns.serialize(this.ns);
        edits.push([
          rank('cols'),
          {
            start: sheetData.open.start,
            end: sheetData.open.start,
            text: markup,
          },
        ]);
      } else
        // Each <cols> is rewritten from what was read out of it, so its own
        // namespace declarations still cover what goes back in.
        for (const [block, at] of cols.entries()) {
          if (!this.columns.holds(block)) {
            edits.push([
              rank('cols'),
              { start: at.open.start, end: at.close.end, text: '' },
            ]);
          } else if (at.open.start === at.close.start) {
            // <cols/> (empty, invalid) gains content; keep its start tag.
            const tag = opened(this.text.slice(at.open.start, at.open.end));
            const name = tag.slice(1).split(/[\s>]/)[0]!;
            edits.push([
              rank('cols'),
              {
                start: at.open.start,
                end: at.open.end,
                text: `${tag}${this.columns.body(this.ns, block)}</${name}>`,
              },
            ]);
          } else {
            // Keep the original start tag: it may declare namespaces the
            // columns use.
            edits.push([
              rank('cols'),
              {
                start: at.open.end,
                end: at.close.start,
                text: this.columns.body(this.ns, block),
              },
            ]);
          }
        }
    }
    return edits;
  }
}

/** An edit with the schema rank of the element it writes. */
type RankedEdit = [rank: number, edit: Edit];

function rank(local: string): number {
  return WORKSHEET_ORDER.indexOf(local);
}

/** Whether both are the anchor of one shared formula group, results aside. */
function sameAnchor(a: CellValue, b: CellValue): boolean {
  return (
    a.kind === 'formula' &&
    b.kind === 'formula' &&
    a.shared?.ref !== undefined &&
    a.shared.index === b.shared?.index &&
    a.shared.ref === b.shared.ref &&
    a.formula === b.formula
  );
}

/**
 * Validates what a cell write needs regardless of the sheet's state: its
 * position and, for an array formula, its range, which is returned. Shared by
 * the in-memory and streaming writers.
 */
export function checkCell(
  row: number,
  col: number,
  value: CellValue,
): CellRange | undefined {
  checkPosition(row, col);
  if (value.kind !== 'formula' || !value.array) return undefined;
  const range = parseRange(value.array.ref);
  if (!range)
    throw new WriteError(`invalid array formula range: ${value.array.ref}`);
  return range;
}

function checkPosition(row: number, col: number): void {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS)
    throw new WriteError(`row out of range: ${row} (1–${MAX_ROWS})`);
  if (!Number.isInteger(col) || col < 1 || col > MAX_COLUMNS)
    throw new WriteError(`column out of range: ${col} (1–${MAX_COLUMNS})`);
}

function sameValue(a: CellValue, b: CellValue): boolean {
  return a === b;
}

// ---------------------------------------------------------------- decoding

function parseColumn(
  attributes: readonly XmlAttribute[],
  block: number,
): ColumnRange {
  const min = Number(getAttribute(attributes, 'min'));
  const max = Number(getAttribute(attributes, 'max'));
  if (
    !Number.isInteger(min) ||
    !Number.isInteger(max) ||
    min < 1 ||
    max < min ||
    max > MAX_COLUMNS
  )
    throw new SpreadsheetError(
      `invalid <col min="${getAttribute(attributes, 'min')}" max="${getAttribute(attributes, 'max')}">`,
    );
  return {
    min,
    max,
    attributes: attributes.filter((a) => a.name !== 'min' && a.name !== 'max'),
    block,
  };
}

interface PendingCell {
  row: number;
  col: number;
  style: number;
  type: string;
  attributes: XmlAttribute[];
  v: string | undefined;
  f: { text: string; attributes: readonly XmlAttribute[] } | undefined;
  inline: Exclude<CellValue, FormulaValue> | undefined;
  inlineXml: string | undefined;
  formulaAttributes: XmlAttribute[] | undefined;
  formulaComments: { before: string; after: string } | undefined;
  formulaXml: { formula: string; raw: string } | undefined;
  extra: string;
}

/** What a sheet decode yields besides its rows. */
export interface DecodedSheet {
  readonly ns: Spelling;
  readonly layout: SheetLayout;
  readonly columns: readonly ColumnsEntry[];
  readonly arrays: ReadonlyMap<string, CellRange>;
  /** Children of `<mergeCells>`, with their markup. */
  readonly merges: readonly MergeSource[];
}

/**
 * Decodes a worksheet in one SAX pass, fed in chunks of any size. Each row is
 * handed to `onRow` when its end tag is reached, so the in-memory reader
 * (which keeps them) and the streaming reader (which yields and forgets them)
 * share one decoder (P4). Only the text since the current row's start is kept
 * for raw capture (`<is>`, unknown children), so memory does not grow with
 * the sheet.
 */
export class SheetDecoder {
  private readonly parser: SaxParser;
  /** Unconsumed text, starting at absolute offset `bufferStart`. */
  private buffer = '';
  private bufferStart = 0;
  private readonly arrays = new Map<string, CellRange>();
  private ns: Spelling | undefined;
  private depth = 0;
  /**
   * The namespace declarations in effect at the element being opened,
   * and one entry per element still open. A file may bind
   * SpreadsheetML to more than one prefix, or bind one part way down,
   * so a row or a cell is placed by the namespace its prefix resolves
   * to and never by the prefix the root happened to pick. Dropping
   * one would lose a cell: it would come back as opaque markup beside
   * whatever is later written for the same address.
   */
  private bindings: ReadonlyMap<string, string> = new Map();
  /** Whether anything below the root declared a namespace. */
  private rebound = false;
  /**
   * Only the elements that declared something, with what was in scope
   * outside them: most elements declare nothing, and a sheet has one
   * of them per cell.
   */
  private readonly scopes: {
    depth: number;
    outer: ReadonlyMap<string, string>;
  }[] = [];
  private sheetDataOpen: TagSpan | undefined;
  private sheetDataClose: TagSpan | undefined;
  private dimension: TagSpan | undefined;
  private inSheetData = false;
  private inCols = false;
  private colsOpaque = false;
  /** Whether Markup Compatibility asks for the content of elements in scope. */
  private processContent = false;
  private rootProcessContent = false;
  /** Where the markup being kept whole started, while it is being read. */
  private colsRaw: number | undefined;
  /** The `<cols>` elements seen so far, in file order. */
  private readonly colsBlocks: ColsBlock[] = [];
  /** The namespace declarations in scope inside `<cols>`. */
  private colsBindings: ReadonlyMap<string, string> = new Map();
  private colsOpen: TagSpan | undefined;
  private readonly columns: ColumnsEntry[] = [];
  private readonly sections: {
    local: string | undefined;
    open: TagSpan;
    end: number;
  }[] = [];
  private rootClose: TagSpan | undefined;
  private inMerges = false;
  private readonly merges: MergeSource[] = [];
  /** The `<mergeCells>` child being read, kept whole as markup. */
  private mergeChild:
    | { start: number; ref: string | undefined; isMergeCell: boolean }
    | undefined;
  private sheetFormat:
    | { span: TagSpan; name: string; attributes: readonly XmlAttribute[] }
    | undefined;
  private row: RowRecord | undefined;
  private rowIndex = 0;
  private lastCol = 0;
  private cell: PendingCell | undefined;
  /** Element whose text is being collected: a cell's `v` or `f`, or a `t` of an inline string. */
  private collecting: 'v' | 'f' | 't' | undefined;
  private collected = '';
  /** Absolute offset just after the `<f>` open tag, while one is open. */
  private formulaStart = 0;
  /** Whether the open `<f>` has held a comment. */
  private formulaCommented = false;
  /**
   * An inline string (`<is>`) made only of `<t>` children is decoded from the
   * events as they pass; anything else (runs, phonetic text) is parsed from
   * its captured markup afterwards.
   */
  private inlineText = '';
  private inlineSimple = true;
  /** Start of a subtree captured as raw markup (`is`, `extLst`, unknown children). */
  private rawStart:
    { depth: number; start: number; kind: 'is' | 'extra' } | undefined;

  constructor(
    private readonly context: DecodeContext,
    /** Told each row, and the namespaces in effect where it stands. */
    private readonly onRow: (
      index: number,
      row: RowRecord,
      outer: ReadonlyMap<string, string>,
    ) => void,
    /**
     * Collect array formula ranges for {@link DecodedSheet.arrays}. The
     * streaming reader keeps no rows and turns this off, so memory stays flat.
     */
    private readonly keepArrays = true,
  ) {
    this.parser = new SaxParser({
      openTag: (name, attributes, _selfClosing, span) =>
        this.open(name, attributes, span),
      closeTag: (name, span) => this.close(name, span),
      text: (value) => {
        if (this.collecting) this.collected += value;
      },
      cdata: (value) => {
        if (this.collecting) this.collected += value;
      },
      comment: (value) => {
        // A comment standing among the <mergeCell>s is a child of
        // <mergeCells> like any other: the element is written afresh
        // whenever a merge changes, so the comment has to be kept with
        // the merges or it goes with it (P2). One inside a <mergeCell>
        // is already in that element's own markup.
        if (this.inMerges && this.mergeChild === undefined) {
          this.merges.push({
            ref: undefined,
            xml: `<!--${value}-->`,
            isMergeCell: false,
            isComment: true,
          });
          return;
        }
        if (this.collecting !== 'f') return;
        const comments = (this.cell!.formulaComments ??= {
          before: '',
          after: '',
        });
        if (this.collected.trim() === '') comments.before += `<!--${value}-->`;
        else comments.after += `<!--${value}-->`;
        this.formulaCommented = true;
      },
    });
  }

  write(chunk: string): void {
    this.buffer += chunk;
    this.parser.write(chunk);
  }

  end(): DecodedSheet {
    this.parser.end();
    // The SAX parser rejects a document without a root, so `ns` is set here.
    if (!this.sheetDataOpen || !this.sheetDataClose)
      throw new SpreadsheetError('worksheet has no <sheetData>');
    return {
      ns: this.ns!,
      layout: {
        sheetData: { open: this.sheetDataOpen, close: this.sheetDataClose },
        dimension: this.dimension,
        cols: this.colsBlocks,
        sheetFormat: this.sheetFormat,
        sections: this.sections,
        // The SAX parser has checked that the root element is closed.
        rootClose: this.rootClose!,
      },
      columns: this.columns,
      arrays: this.arrays,
      merges: this.merges,
    };
  }

  /** Text between two absolute offsets that are still in the buffer. */
  private slice(start: number, end: number): string {
    return this.buffer.slice(start - this.bufferStart, end - this.bufferStart);
  }

  /** Drops buffered text before `offset`; nothing earlier is needed again. */
  private release(offset: number): void {
    this.buffer = this.buffer.slice(offset - this.bufferStart);
    this.bufferStart = offset;
  }

  /**
   * Whether the element rebinds the prefix a row or a cell is written
   * with. Its attributes are kept, so writing the element back under
   * the sheet's own spelling would hand the name to another namespace
   * and the cell would stop being one. Such an element is left where
   * it was, to be carried through rather than written beside — the
   * same care `<col>` already takes.
   */
  private rebindsWritten(attributes: readonly XmlAttribute[]): boolean {
    const declares = this.ns!.prefix ? `xmlns:${this.ns!.prefix}` : 'xmlns';
    return attributes.some(
      (a) =>
        a.name === declares &&
        a.value !== NS_MAIN &&
        a.value !== NS_MAIN_STRICT,
    );
  }

  /** The SpreadsheetML local name, by what the prefix stands for here. */
  private localIn(
    name: string,
    here: ReadonlyMap<string, string>,
  ): string | undefined {
    return this.rebound
      ? this.ns!.localBound(name, here, NO_ATTRIBUTES)
      : this.ns!.local(name);
  }

  private open(
    name: string,
    attributes: readonly XmlAttribute[],
    span: TagSpan,
  ): void {
    const depth = ++this.depth;
    // What is in scope inside this element, its own declarations
    // included, so nothing below binds them a second time.
    const outer = this.bindings;
    const here = bind(outer, attributes);
    if (here !== outer) {
      this.scopes.push({ depth, outer });
      this.bindings = here;
      // The root's own declarations are already in the Spelling; only
      // one made further down needs the scope consulted, and almost no
      // file has one. Without this a sheet pays a lookup per cell.
      if (depth > 1) this.rebound = true;
    }
    if (depth === 1) {
      this.ns = Spelling.fromRoot(name, attributes);
      // From here on the scope holds the root's declarations too, so
      // a name can be read against it alone.
      this.bindings = this.ns.bindings;
      this.rootProcessContent = hasProcessContent(this.ns.bindings, attributes);
      return;
    }
    const ns = this.ns!;
    if (this.rawStart) {
      if (this.rawStart.kind === 'is') {
        if (
          depth === 6 &&
          !this.collecting &&
          this.localIn(name, here) === 't'
        ) {
          this.collecting = 't';
          this.collected = '';
        } else {
          this.inlineSimple = false;
          this.collecting = undefined;
        }
      }
      return;
    }
    if (depth === 2) {
      // The prefix the sheet is written with first, and then one the
      // element declares for itself (`<q:picture xmlns:q="…">`). The
      // order matters: an element that rebinds the sheet's own prefix
      // to somewhere else is left where it was, to be refused rather
      // than written beside.
      const local =
        ns.local(name) ?? ns.localBound(name, ns.bindings, attributes);
      this.sections.push({ local, open: span, end: span.end });
      this.inMerges = local === 'mergeCells';
      if (local === 'sheetData') {
        this.sheetDataOpen = span;
        this.inSheetData = true;
      } else if (local === 'dimension') {
        this.dimension = span;
      } else if (local === 'cols') {
        this.colsOpen = span;
        this.inCols = true;
        this.colsOpaque = false;
        this.colsBindings = bind(ns.bindings, attributes);
        this.processContent =
          this.rootProcessContent ||
          hasProcessContent(this.colsBindings, attributes);
        // Columns written into <cols> must land in SpreadsheetML.
        if (this.colsBindings.get(ns.prefix) !== ns.bindings.get(ns.prefix))
          this.colsOpaque = true;
      } else if (local === 'sheetFormatPr') {
        this.sheetFormat = { span, name, attributes };
      }
      return;
    }
    if (this.inMerges) {
      if (depth === 3) {
        const isMergeCell = ns.is(name, 'mergeCell');
        this.mergeChild = {
          start: span.start,
          ref: isMergeCell ? getAttribute(attributes, 'ref') : undefined,
          isMergeCell,
        };
      }
      return;
    }
    if (this.inCols) {
      // CT_Cols holds only <col>, which has no children. A <col> may
      // redeclare its prefix into another namespace, so resolve it in scope.
      if (this.colsRaw !== undefined) return; // inside markup kept whole
      if (!ns.isBound(name, 'col', this.colsBindings, attributes)) {
        // A sibling of another namespace is inert: Excel reads past it and
        // everything in it, so xcelljs keeps the text and writes it back
        // where it stood. Markup Compatibility is not inert, and a child of
        // a <col> has no place to go when that <col> splits.
        if (
          depth !== 3 ||
          this.processContent ||
          isCompatibilityMarkup(name, this.colsBindings, attributes)
        )
          this.colsOpaque = true;
        else this.colsRaw = span.start;
        return;
      }
      // A rewritten <col> is spelled ns.qualify('col'): drop its own
      // declaration of that prefix (it may bind it elsewhere), unless an
      // attribute is spelled with it.
      const own = ns.prefix ? `xmlns:${ns.prefix}` : 'xmlns';
      const kept = attributes.filter((a) => a.name !== own);
      if (
        kept.length < attributes.length &&
        ns.prefix &&
        kept.some((a) => a.name.startsWith(`${ns.prefix}:`))
      )
        this.colsOpaque = true;
      this.columns.push(parseColumn(kept, this.colsBlocks.length));
      return;
    }
    if (!this.inSheetData) return;
    if (depth === 3) {
      if (
        this.localIn(name, here) !== 'row' ||
        this.rebindsWritten(attributes)
      ) {
        throw new SpreadsheetError(`unexpected <${name}> in <sheetData>`);
      }
      const r = attributes.find((a) => a.name === 'r')?.value;
      this.rowIndex = r === undefined ? this.rowIndex + 1 : Number(r);
      if (
        !Number.isInteger(this.rowIndex) ||
        this.rowIndex < 1 ||
        this.rowIndex > MAX_ROWS
      )
        throw new SpreadsheetError(`invalid row number: ${r}`);
      this.row = {
        attributes: attributes.filter(
          (a) => a.name !== 'r' && a.name !== 'spans',
        ),
        cells: new Map(),
      };
      this.lastCol = 0;
      return;
    }
    if (depth === 4) {
      if (this.localIn(name, here) !== 'c' || this.rebindsWritten(attributes)) {
        this.rawStart = { depth, start: span.start, kind: 'extra' };
        return;
      }
      // One pass over the attributes: this runs for every cell.
      let ref: string | undefined;
      let s: string | undefined;
      let t: string | undefined;
      const others: XmlAttribute[] = [];
      for (const a of attributes) {
        if (a.name === 'r') ref = a.value;
        else if (a.name === 's') s = a.value;
        else if (a.name === 't') t = a.value;
        else others.push(a);
      }
      let col = this.lastCol + 1;
      if (ref !== undefined) {
        const address = parseAddress(ref);
        if (!address)
          throw new SpreadsheetError(`invalid cell reference: ${ref}`);
        col = address.col;
      }
      this.lastCol = col;
      this.cell = {
        row: this.rowIndex,
        col,
        style: s === undefined ? 0 : Number(s),
        type: t ?? 'n',
        attributes: others,
        v: undefined,
        f: undefined,
        inline: undefined,
        inlineXml: undefined,
        formulaAttributes: undefined,
        formulaComments: undefined,
        formulaXml: undefined,
        extra: '',
      };
      return;
    }
    // A depth-4 element that is not <c> is captured raw, so depth 5 is inside a cell.
    if (depth === 5) {
      const cell = this.cell!;
      const local = this.localIn(name, here);
      if (local === 'v' || local === 'f') {
        this.collecting = local;
        this.collected = '';
        if (local === 'f') {
          cell.f = { text: '', attributes };
          this.formulaStart = span.end;
          this.formulaCommented = false;
        }
        if (local === 'v') cell.v = '';
      } else {
        this.rawStart = {
          depth,
          start: span.start,
          kind: local === 'is' ? 'is' : 'extra',
        };
        this.inlineText = '';
        this.inlineSimple = true;
      }
    }
  }

  private close(name: string, span: TagSpan): void {
    const depth = this.depth--;
    // What was in scope inside the element now closing.
    const inner = this.bindings;
    const left = this.scopes[this.scopes.length - 1];
    if (left?.depth === depth) this.bindings = this.scopes.pop()!.outer;
    if (this.rawStart) {
      if (this.collecting === 't' && depth === 6) {
        this.inlineText += decodeXstring(this.collected);
        this.collecting = undefined;
      }
      if (depth !== this.rawStart.depth) return;
      const raw = this.slice(this.rawStart.start, span.end);
      const kind = this.rawStart.kind;
      this.rawStart = undefined;
      if (depth === 4) {
        this.row!.extra = (this.row!.extra ?? '') + raw;
      } else if (kind === 'is') {
        this.cell!.inline = this.inlineSimple
          ? { kind: 'string', value: this.inlineText }
          : parseStringItem(raw, this.ns!.within(inner));
        this.cell!.inlineXml = raw;
      } else {
        this.cell!.extra += raw;
      }
      return;
    }
    if (depth === 1) this.rootClose = span;
    if (depth === 2) {
      this.sections.at(-1)!.end = span.end;
      this.inMerges = false;
    }
    if (depth === 3 && this.inMerges) {
      const { start, ref, isMergeCell } = this.mergeChild!;
      this.merges.push({ ref, xml: this.slice(start, span.end), isMergeCell });
      this.mergeChild = undefined;
    }
    if (depth === 3 && this.colsRaw !== undefined) {
      this.columns.push({
        raw: this.slice(this.colsRaw, span.end),
        block: this.colsBlocks.length,
      });
      this.colsRaw = undefined;
    }
    if (depth === 2 && this.inCols) {
      this.colsBlocks.push({
        open: this.colsOpen!,
        close: span,
        opaque: this.colsOpaque,
      });
      this.inCols = false;
      return;
    }
    if (depth === 2 && this.inSheetData) {
      this.sheetDataClose = span;
      this.inSheetData = false;
      return;
    }
    if (depth === 5 && this.collecting) {
      if (this.collecting === 'v') this.cell!.v = this.collected;
      else {
        this.cell!.f!.text = this.collected;
        // A comment is the one thing the text does not carry back, so the
        // markup that held it is kept whole.
        if (this.formulaCommented)
          this.cell!.formulaXml = {
            formula: decodeXstring(this.collected),
            raw: this.slice(this.formulaStart, span.start),
          };
      }
      this.collecting = undefined;
      return;
    }
    if (depth === 4 && this.cell) {
      this.finishCell(this.cell);
      this.cell = undefined;
      return;
    }
    if (depth === 3 && this.row) {
      this.onRow(this.rowIndex, this.row, this.bindings);
      this.row = undefined;
    }
    if (depth <= 3) this.release(span.end);
  }

  private finishCell(pending: PendingCell): void {
    // Of a cell written twice in one row Excel reads the first (16.118, macOS,
    // 2026-12-28).
    if (this.row!.cells.has(pending.col)) return;
    const result = this.decodeValue(pending);
    let value: CellValue = result;
    if (pending.f) {
      const get = (n: string) =>
        pending.f!.attributes.find((a) => a.name === n)?.value;
      const formula: { -readonly [K in keyof FormulaValue]: FormulaValue[K] } =
        {
          kind: 'formula',
          formula: decodeXstring(pending.f.text),
        };
      if (result.kind !== 'empty') formula.result = result;
      const type = get('t');
      const ref = get('ref');
      if (type === 'shared') {
        const index = Number(get('si'));
        formula.shared = ref === undefined ? { index } : { index, ref };
      } else if (type === 'array' && ref !== undefined) {
        formula.array = { ref };
        const cm = unsignedInt(
          pending.attributes.find((a) => a.name === 'cm')?.value,
        );
        if (cm !== undefined && this.context.dynamicArrays?.has(String(cm)))
          formula.dynamic = true;
        const range = this.keepArrays ? parseRange(ref) : undefined;
        if (range) this.arrays.set(`${pending.row}:${pending.col}`, range);
      }
      value = formula;
      // Attributes not modelled above (ca, aca, data-table t/ref/dt2D/r1, …) stay
      // with the cell's raw attributes so they are written back unchanged.
      const modelled =
        formula.shared !== undefined
          ? ['t', 'ref', 'si']
          : formula.array !== undefined
            ? ['t', 'ref']
            : [];
      const others = pending.f.attributes.filter(
        (a) => !modelled.includes(a.name),
      );
      if (others.length > 0) pending.formulaAttributes = others;
    }
    const record: CellRecord = { value, style: pending.style };
    if (pending.formulaAttributes)
      record.formulaAttributes = pending.formulaAttributes;
    if (pending.formulaComments)
      record.formulaComments = pending.formulaComments;
    if (pending.formulaXml) record.formulaXml = pending.formulaXml;
    if (pending.type === 'inlineStr' && pending.inlineXml && !pending.f)
      record.inlineXml = pending.inlineXml;
    if (pending.attributes.length > 0) record.attributes = pending.attributes;
    if (pending.extra) record.extra = pending.extra;
    this.row!.cells.set(pending.col, record);
  }

  private decodeValue(pending: PendingCell): Exclude<CellValue, FormulaValue> {
    const v = pending.v;
    switch (pending.type) {
      case 's': {
        const entry =
          v === undefined
            ? undefined
            : this.context.sharedStrings?.get(Number(v));
        if (!entry) {
          if (v === undefined) return { kind: 'empty' };
          throw new SpreadsheetError(
            `${columnName(pending.col)}${pending.row}: shared string ${v} does not exist`,
          );
        }
        return entry;
      }
      case 'str':
        return { kind: 'string', value: decodeXstring(v ?? '') };
      case 'inlineStr':
        return pending.inline ?? { kind: 'string', value: v ?? '' };
      case 'b':
        return v === undefined
          ? { kind: 'empty' }
          : { kind: 'boolean', value: v.trim() === '1' || v.trim() === 'true' };
      case 'e':
        return v === undefined ? { kind: 'empty' } : { kind: 'error', code: v };
      case 'd': {
        const date = v === undefined ? undefined : parseIsoDate(v);
        return date ? { kind: 'date', value: date } : { kind: 'empty' };
      }
      default: {
        if (v === undefined || v.trim() === '') return { kind: 'empty' };
        const number = Number(v);
        if (!Number.isFinite(number)) {
          throw new SpreadsheetError(
            `${columnName(pending.col)}${pending.row}: invalid number "${v}"`,
          );
        }
        if (this.context.styles?.isDateFormat(pending.style)) {
          const date = serialToDate(number, this.context.dateSystem);
          if (date) return { kind: 'date', value: date };
        }
        return { kind: 'number', value: number };
      }
    }
  }
}

/** `<sheetFormatPr>`'s name for one axis's outline depth. */
function outlineLevelAttribute(axis: 'row' | 'column'): string {
  return axis === 'row' ? 'outlineLevelRow' : 'outlineLevelCol';
}
