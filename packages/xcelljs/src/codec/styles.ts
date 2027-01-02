import type {
  Border,
  CellFormat,
  CellStyle,
  DifferentialStyle,
  Fill,
  Font,
} from '../model/style';
import type { XmlAttribute } from '../xml';
import type { Edit } from '../xml';

import {
  BUILTIN_NUMBER_FORMATS,
  DATE_TIME_FORMAT_ID,
  FIRST_CUSTOM_NUMBER_FORMAT_ID,
  isBuiltinDateFormatId,
  isDateFormatCode,
} from '../model/number-format';
import { DEFAULT_DIGIT_WIDTH } from '../model/units';
import { SpreadsheetError } from '../util/errors';
import { deepFreeze } from '../util/freeze';
import { XML_DECLARATION, escapeAttribute } from '../xml';
import { splice } from '../xml';
import { NS_MAIN, Spelling, bind } from './namespace';
import { type OutlineNode, markup, outline } from './outline';
import { checkRawMarkup } from './raw-markup';
import { Scope } from './scope';
import {
  type StoredDxf,
  parseBorder,
  parseCellFormat,
  parseDxf,
  parseFill,
  parseFont,
  serializeBorder,
  serializeCellFormat,
  serializeDxf,
  serializeFill,
  serializeFont,
  withElementAttributes,
} from './style-xml';
import { editTag, opened } from './tag';

/** Record-element attributes a section's parser models; everything else is carried over. */
const MODELLED_ATTRIBUTES: Record<Section, ReadonlySet<string>> = {
  numFmts: new Set(['numFmtId', 'formatCode']),
  fonts: new Set(),
  fills: new Set(),
  dxfs: new Set(),
  borders: new Set(['diagonalUp', 'diagonalDown', 'outline']),
  cellXfs: new Set([
    'numFmtId',
    'fontId',
    'fillId',
    'borderId',
    'xfId',
    'applyNumberFormat',
    'applyFont',
    'applyFill',
    'applyBorder',
    'applyAlignment',
    'applyProtection',
    'quotePrefix',
    'pivotButton',
  ]),
};

/** Child order of `<styleSheet>` (CT_Stylesheet). New sections are inserted in this order. */
const SECTION_ORDER = [
  'numFmts',
  'fonts',
  'fills',
  'borders',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'tableStyles',
  'colors',
  'extLst',
] as const;

type Section = 'numFmts' | 'fonts' | 'fills' | 'borders' | 'cellXfs' | 'dxfs';

type Attributes = readonly XmlAttribute[];
type Serialize<T> = (record: T, attributes: Attributes) => string;

/**
 * One record table that can only grow: existing records are never rewritten
 * or reordered. Each record carries the unmodelled attributes of its element
 * (`xmlns:*`, `mc:Ignorable`, future attributes); they are part of the
 * record's identity, so two records differing only there stay distinct.
 */
class Table<T> {
  readonly records: T[] = [];
  readonly attributes: Attributes[] = [];
  readonly appended: string[] = [];
  private readonly keys = new Map<string, number>();

  constructor(private readonly content: (record: T) => string) {}

  /**
   * Content key plus the attributes as JSON: decoded values may contain any
   * character (quotes included), so a delimiter-based encoding could collide.
   */
  private key(record: T, attributes: Attributes): string {
    return JSON.stringify([
      this.content(record),
      attributes.map((a) => [a.name, a.value]),
    ]);
  }

  load(record: T, attributes: Attributes): void {
    deepFreeze(record);
    const key = this.key(record, attributes);
    if (!this.keys.has(key)) this.keys.set(key, this.records.length);
    this.records.push(record);
    this.attributes.push(attributes);
  }

  intern(record: T, attributes: Attributes, serialize: Serialize<T>): number {
    const key = this.key(record, attributes);
    const found = this.keys.get(key);
    if (found !== undefined) return found;
    const markup = serialize(record, attributes);
    const index = this.records.length;
    this.records.push(deepFreeze(structuredClone(record)));
    this.attributes.push(attributes);
    this.keys.set(key, index);
    this.appended.push(markup);
    return index;
  }

  /** Replaces record 0 in place, keeping its element attributes. */
  replaceFirst(record: T, serialize: Serialize<T>): void {
    // Serialize first: it validates the record, and a rejected record must
    // leave the table unchanged.
    const attributes = this.attributes[0]!;
    const key = this.key(record, attributes);
    const appendedFirst = this.appended.length === this.records.length;
    const markup = appendedFirst ? serialize(record, attributes) : undefined;
    for (const [k, at] of this.keys) if (at === 0) this.keys.delete(k);
    this.records[0] = deepFreeze(structuredClone(record));
    this.keys.set(key, 0);
    // Record 0 was itself appended (the file had no fonts): update its markup.
    if (markup !== undefined) this.appended[0] = markup;
  }
}

const CANONICAL = Spelling.DEFAULT;

/** One change of style: what it says, and what became of each format given it. */
export interface StyleChange {
  readonly copy: unknown;
  readonly formats: Map<number, number>;
}

/** The changes of style made so far, and where each led. */
export interface StyleChanges {
  /** By what the change says. */
  readonly texts: Map<string, StyleChange>;
  /** By the object that said it, as it was then. */
  readonly inputs: WeakMap<object, StyleChange>;
  /** The ones looked up in `texts` last, newest first. */
  recent: readonly StyleChange[];
  /** How many formats the changes in `texts` hold between them, or more. */
  held: number;
}

const noChanges = (): StyleChanges => ({
  texts: new Map(),
  inputs: new WeakMap(),
  recent: [],
  held: 0,
});

/**
 * The styles part (`xl/styles.xml`). Reads the record tables, resolves cell
 * formats into {@link CellStyle}s, and interns new styles by appending records.
 * Writing splices the appended records into the original text, so everything
 * xcelljs does not model (named styles, dxfs, table styles, extLst) is kept
 * byte-for-byte.
 */
export class StylesPart {
  /**
   * The maximum digit width of the workbook's default font, in pixels: what
   * column widths are counted in. Not part of the file — it depends on the
   * screen as well as the font — so it is a setting, not a decoded value
   * ({@link DEFAULT_DIGIT_WIDTH}).
   */
  digitWidth: number = DEFAULT_DIGIT_WIDTH;

  /**
   * Which cell format a change of style led to before, for whoever applies
   * changes to remember (`api/style-change.ts`). Formats are only ever
   * added, so an answer holds until {@link setDefaultFont}.
   */
  changes: StyleChanges = noChanges();
  readonly numberFormats = new Map<number, string>();
  private readonly appendedNumberFormats: [number, string][] = [];
  // Told apart by all they say, `bold: false` too, though a cell's font is
  // written without it: a style reads back as it was set.
  private readonly fonts = new Table<Font>((f) =>
    serializeFont(f, CANONICAL, 'dxf'),
  );
  private readonly fills = new Table<Fill>((f) => serializeFill(f, CANONICAL));
  private readonly borders = new Table<Border>((b) =>
    serializeBorder(b, CANONICAL),
  );
  private readonly formats = new Table<CellFormat>((x) =>
    serializeCellFormat(x, CANONICAL),
  );
  /** Differential formats (conditional formatting). */
  private readonly dxfs = new Table<StoredDxf>((d) =>
    serializeDxf(d, CANONICAL, 0),
  );
  private readonly dateFormatCache = new Map<number, boolean>();
  /** The built-in format a date with a time of day is given where it has none. */
  dateTimeFormat: number = DATE_TIME_FORMAT_ID;
  /** The first `<font>` element, replaced in place when the default font changes. */
  private defaultFontNode: OutlineNode | undefined;
  private defaultFontChanged = false;

  private constructor(
    private readonly source: string,
    private readonly ns: Spelling,
    private readonly root: OutlineNode,
    private readonly sections: Map<string, OutlineNode>,
  ) {}

  static parse(text: string): StylesPart {
    const root = outline(text, 2);
    const ns = Spelling.fromRoot(root.name, root.attributes);
    if (!ns.is(root.name, 'styleSheet'))
      throw new SpreadsheetError(
        `styles part root is <${root.name}>, expected <styleSheet>`,
      );
    // By the namespace a prefix resolves to, not by the one the root
    // picked: a file may bind SpreadsheetML to more than one prefix,
    // and a dropped record would move every record after it up, so a
    // cell would quietly be given another cell's format.
    const inside = Scope.of(ns).enter(root.attributes);
    const sections = new Map<string, { node: OutlineNode; scope: Scope }>();
    for (const child of root.children) {
      const scope = inside.enter(child.attributes);
      const local = scope.local(child.name);
      if (local && !sections.has(local))
        sections.set(local, { node: child, scope });
    }
    const nodes = new Map(
      [...sections].map(([local, one]) => [local, one.node] as const),
    );
    const childrenOf = (section: string) => {
      const found = sections.get(section);
      if (!found) return [];
      return found.node.children.map(
        (c) => [c, found.scope.enter(c.attributes)] as const,
      );
    };
    const part = new StylesPart(text, ns, root, nodes);
    // The record's markup is cut out of the part, so the declarations
    // standing over it travel with the scope, not with the fragment.
    const records = (section: Section, element: string) =>
      childrenOf(section)
        .filter(([c, scope]) => scope.local(c.name) === element)
        .map(
          ([c, scope]) =>
            [
              markup(text, c),
              c.attributes.filter(
                (a) => !MODELLED_ATTRIBUTES[section].has(a.name),
              ),
              ns.within(scope.prefixes),
            ] as const,
        );

    for (const [node, scope] of childrenOf('numFmts')) {
      if (scope.local(node.name) !== 'numFmt') continue;
      const id = Number(
        node.attributes.find((a) => a.name === 'numFmtId')?.value,
      );
      const code = node.attributes.find((a) => a.name === 'formatCode')?.value;
      if (Number.isInteger(id) && code !== undefined)
        part.numberFormats.set(id, code);
    }
    for (const [xml, attributes, at] of records('fonts', 'font'))
      part.fonts.load(parseFont(xml, at), attributes);
    part.defaultFontNode = childrenOf('fonts').find(
      ([c, scope]) => scope.local(c.name) === 'font',
    )?.[0];
    for (const [xml, attributes, at] of records('fills', 'fill'))
      part.fills.load(parseFill(xml, at), attributes);
    for (const [xml, attributes, at] of records('borders', 'border'))
      part.borders.load(parseBorder(xml, at), attributes);
    for (const [xml, attributes, at] of records('cellXfs', 'xf'))
      part.formats.load(parseCellFormat(xml, at), attributes);
    for (const [xml, attributes, at] of records('dxfs', 'dxf'))
      part.dxfs.load(parseDxf(xml, at), attributes);
    return part;
  }

  /** A minimal styles part for a new workbook, with the records Excel requires. */
  static create(): StylesPart {
    return StylesPart.parse(
      `${XML_DECLARATION}<styleSheet xmlns="${NS_MAIN}">` +
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
        '</styleSheet>',
    );
  }

  get formatCount(): number {
    return this.formats.records.length;
  }

  get isModified(): boolean {
    return (
      this.appendedNumberFormats.length > 0 ||
      this.defaultFontChanged ||
      this.fonts.appended.length > 0 ||
      this.fills.appended.length > 0 ||
      this.borders.appended.length > 0 ||
      this.formats.appended.length > 0 ||
      this.dxfs.appended.length > 0
    );
  }

  /** Font 0: the workbook's default font, used by the Normal style and every unformatted cell. */
  get defaultFont(): Font {
    return this.fonts.records[0] ?? {};
  }

  /**
   * Replaces font 0 in place. This is the one deliberate exception to the
   * append-only tables: every cell that uses the default font changes with
   * it, which is what "default font" means. Column widths are stored in units
   * of this font's digit width, so their on-screen width follows it too.
   */
  setDefaultFont(font: Font): void {
    this.checkExtra(font, this.fonts.attributes[0] ?? [], 'fonts');
    this.changes = noChanges(); // they merged fonts into the old one
    if (this.fonts.records.length === 0) {
      this.fonts.intern(font, [], this.serializer(serializeFont));
      return;
    }
    this.fonts.replaceFirst(font, this.serializer(serializeFont));
    // A font 0 read from the file is replaced in place on write; an appended
    // one was updated in the appended markup above.
    if (this.defaultFontNode) this.defaultFontChanged = true;
  }

  cellFormat(index: number): CellFormat | undefined {
    return this.formats.records[index];
  }

  numberFormatCode(id: number): string {
    return (
      this.numberFormats.get(id) ?? BUILTIN_NUMBER_FORMATS.get(id) ?? 'General'
    );
  }

  /** Whether cells with this cell format display their number as a date or time. */
  isDateFormat(index: number): boolean {
    let cached = this.dateFormatCache.get(index);
    if (cached === undefined) {
      const format = this.formats.records[index];
      const id = format?.numFmtId ?? 0;
      const custom = this.numberFormats.get(id);
      cached =
        custom !== undefined
          ? isDateFormatCode(custom)
          : isBuiltinDateFormatId(id);
      // Only existing records are cached: an out-of-range index may name a
      // format appended later.
      if (format) this.dateFormatCache.set(index, cached);
    }
    return cached;
  }

  /** The complete style of cell format `index`. Out-of-range indexes resolve like 0, as Excel does. */
  resolve(index: number): CellStyle {
    const format = this.formats.records[index] ?? this.formats.records[0];
    const style: { -readonly [K in keyof CellStyle]: CellStyle[K] } = {
      numberFormat: this.numberFormatCode(format?.numFmtId ?? 0),
      font: this.fonts.records[format?.fontId ?? 0] ?? {},
      fill: this.fills.records[format?.fillId ?? 0] ?? {
        type: 'pattern',
        pattern: 'none',
      },
      border: this.borders.records[format?.borderId ?? 0] ?? {},
    };
    if (format?.alignment) style.alignment = format.alignment;
    if (format?.protection) style.protection = format.protection;
    return Object.freeze(style);
  }

  /**
   * Returns the index of a cell format with exactly this style, appending new
   * records when none exists. `base` is the format the style was derived from;
   * its named style (`xfId`), quote prefix and unmodelled parts carry over.
   */
  intern(style: CellStyle, base?: number): number {
    const from = base === undefined ? undefined : this.formats.records[base];
    // Parts the caller did not change keep the base format's ids, even when the
    // file has an equal record elsewhere or the id is a locale-specific
    // built-in this table cannot spell (e.g. numFmtId 27 in Korean files).
    const was = from && this.resolve(base!);
    const fontAttributes = (from && this.fonts.attributes[from.fontId]) ?? [];
    const borderAttributes =
      (from && this.borders.attributes[from.borderId]) ?? [];
    // Before any record is added: a style refused leaves nothing behind.
    if (style.font !== was?.font)
      this.checkExtra(style.font, fontAttributes, 'fonts');
    if (style.border !== was?.border)
      this.checkExtra(style.border, borderAttributes, 'borders');
    const numFmtId =
      from && style.numberFormat === was!.numberFormat
        ? from.numFmtId
        : this.internNumberFormat(style.numberFormat);
    const fontId =
      from && style.font === was!.font
        ? from.fontId
        : this.fonts.intern(
            style.font,
            fontAttributes,
            this.serializer(serializeFont),
          );
    const fillId =
      from && style.fill === was!.fill
        ? from.fillId
        : this.fills.intern(
            style.fill,
            from ? (this.fills.attributes[from.fillId] ?? []) : [],
            this.serializer(serializeFill),
          );
    const borderId =
      from && style.border === was!.border
        ? from.borderId
        : this.borders.intern(
            style.border,
            borderAttributes,
            this.serializer(serializeBorder),
          );
    const format: { -readonly [K in keyof CellFormat]: CellFormat[K] } = {
      numFmtId,
      fontId,
      fillId,
      borderId,
      xfId: from?.xfId ?? 0,
    };
    if (style.alignment && Object.keys(style.alignment).length > 0)
      format.alignment = style.alignment;
    if (style.protection && Object.keys(style.protection).length > 0)
      format.protection = style.protection;
    if (numFmtId !== 0) format.applyNumberFormat = true;
    if (fontId !== 0) format.applyFont = true;
    if (fillId !== 0) format.applyFill = true;
    if (borderId !== 0) format.applyBorder = true;
    if (format.alignment) format.applyAlignment = true;
    if (format.protection) format.applyProtection = true;
    if (from?.quotePrefix) format.quotePrefix = true;
    if (from?.extra) format.extra = from.extra;
    return this.formats.intern(
      format,
      from ? this.formats.attributes[base!]! : [],
      this.serializer(serializeCellFormat),
    );
  }

  /** Differential format `id`, if there is one. */
  differentialStyle(id: number): DifferentialStyle | undefined {
    const record = this.dxfs.records[id];
    if (!record?.extra) return record;
    const { extra: _extra, ...modelled } = record;
    return modelled;
  }

  /** The id of a differential format with exactly this content, appended when new. */
  internDifferentialStyle(dxf: DifferentialStyle): number {
    return this.dxfs.intern(dxf, [], (record) =>
      serializeDxf(
        record,
        this.ns,
        record.numberFormat === undefined
          ? undefined
          : this.internNumberFormat(record.numberFormat),
      ),
    );
  }

  /** A record serializer that writes the record's element attributes too. */
  private serializer<T>(
    serialize: (record: T, ns: Spelling) => string,
  ): (record: T, attributes: Attributes) => string {
    return (record, attributes) => {
      const markup = serialize(record, this.ns);
      return attributes.length
        ? withElementAttributes(markup, attributes)
        : markup;
    };
  }

  /**
   * What a record carries unread may come from another workbook, where a
   * prefix was bound that this part does not have.
   */
  private checkExtra(
    { extra }: { readonly extra?: string },
    attributes: Attributes,
    section: Section,
  ): void {
    if (!extra) return;
    const over = this.sections.get(section)?.attributes ?? [];
    checkRawMarkup(extra, bind(bind(this.ns.bindings, over), attributes));
  }

  private internNumberFormat(code: string): number {
    for (const [id, existing] of this.numberFormats)
      if (existing === code) return id;
    for (const [id, builtin] of BUILTIN_NUMBER_FORMATS) {
      if (builtin === code && !this.numberFormats.has(id)) return id;
    }
    let id = FIRST_CUSTOM_NUMBER_FORMAT_ID;
    for (const existing of this.numberFormats.keys())
      if (existing >= id) id = existing + 1;
    this.numberFormats.set(id, code);
    this.appendedNumberFormats.push([id, code]);
    return id;
  }

  /** The part's current text, whether or not anything was added. */
  text(): string {
    return this.serialize() ?? this.source;
  }

  /** The part's new text, or `undefined` when nothing was added. */
  serialize(): string | undefined {
    if (!this.isModified) return undefined;
    const q = (local: string) => this.ns.qualify(local);
    const additions: Record<Section, { records: string[]; total: number }> = {
      numFmts: {
        records: this.appendedNumberFormats.map(
          ([id, code]) =>
            `<${q('numFmt')} numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`,
        ),
        total: this.numberFormats.size,
      },
      fonts: { records: this.fonts.appended, total: this.fonts.records.length },
      fills: { records: this.fills.appended, total: this.fills.records.length },
      borders: {
        records: this.borders.appended,
        total: this.borders.records.length,
      },
      cellXfs: {
        records: this.formats.appended,
        total: this.formats.records.length,
      },
      dxfs: { records: this.dxfs.appended, total: this.dxfs.records.length },
    };
    const edits: Edit[] = [];
    if (this.defaultFontChanged) {
      const node = this.defaultFontNode!;
      edits.push({
        start: node.open.start,
        end: node.close.end,
        text: this.serializer(serializeFont)(
          this.fonts.records[0]!,
          this.fonts.attributes[0]!,
        ),
      });
    }
    for (const [section, { records, total }] of Object.entries(additions) as [
      Section,
      { records: string[]; total: number },
    ][]) {
      if (records.length === 0) continue;
      const node = this.sections.get(section);
      if (node) {
        edits.push(
          ...appendToSection(this.source, node, records.join(''), total),
        );
      } else {
        const tag = q(section);
        edits.push({
          start: this.insertionPoint(section),
          end: this.insertionPoint(section),
          text: `<${tag} count="${total}">${records.join('')}</${tag}>`,
        });
      }
    }
    return splice(this.source, edits);
  }

  /** Where a missing section goes: before the first later section that exists, else before `</styleSheet>`. */
  private insertionPoint(section: Section): number {
    const later = SECTION_ORDER.slice(SECTION_ORDER.indexOf(section) + 1);
    for (const name of later) {
      const node = this.sections.get(name);
      if (node) return node.open.start;
    }
    return this.root.close.start;
  }
}

/** Edits that append `records` to a section element and set its `count`. */
export function appendToSection(
  text: string,
  node: OutlineNode,
  records: string,
  total: number,
  countAttribute = 'count',
): Edit[] {
  const openTag = text.slice(node.open.start, node.open.end);
  const selfClosing = node.open === node.close;
  let updated = setAttribute(openTag, countAttribute, String(total));
  if (selfClosing) {
    updated = opened(updated);
    return [
      {
        start: node.open.start,
        end: node.open.end,
        text: `${updated}${records}</${node.name}>`,
      },
    ];
  }
  return [
    { start: node.open.start, end: node.open.end, text: updated },
    { start: node.close.start, end: node.close.start, text: records },
  ];
}

/** Edits that append markup as the last children of an element (expanding `<x/>` if needed). */
export function appendChildren(
  text: string,
  node: OutlineNode,
  children: string,
): Edit[] {
  if (node.open !== node.close)
    return [{ start: node.close.start, end: node.close.start, text: children }];
  const tag = opened(text.slice(node.open.start, node.open.end));
  return [
    {
      start: node.open.start,
      end: node.open.end,
      text: `${tag}${children}</${node.name}>`,
    },
  ];
}

/** Sets an attribute in a start tag's markup, replacing an existing value or adding it. */
export function setAttribute(tag: string, name: string, value: string): string {
  return editTag(tag, [[name, value]]);
}
