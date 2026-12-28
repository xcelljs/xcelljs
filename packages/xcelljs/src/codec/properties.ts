import type { Edit } from '../xml';

import { WriteError } from '../util/errors';
import { XML_DECLARATION, escapeAttribute, escapeText } from '../xml';
import { splice } from '../xml';
import { commentsIn, textOf } from './fragment';
import { type Located, children, enter, localIn } from './names';
import { outline } from './outline';
import { editTag } from './tag';

/**
 * What a workbook says about itself: who wrote it, what it is called, when
 * it was made, and the company and manager behind it. Excel shows them in
 * File ▸ Properties. Two parts hold them — `docProps/core.xml`, which every
 * Open XML document carries (ECMA-376 Part 2 §11.3, Dublin Core), and
 * `docProps/app.xml`, which also holds things no code here models (the
 * application that wrote the file, the sheet names, the counters).
 *
 * Both are edited element by element: anything else they hold — fields
 * xcelljs does not model (`cp:version`, `Application`, `TitlesOfParts`,
 * …), prefixes spelled another way, comments — stays as it was written,
 * and an untouched part is not rewritten at all.
 */

export const CORE_PROPERTIES_RELATIONSHIP =
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
export const CORE_PROPERTIES_CONTENT_TYPE =
  'application/vnd.openxmlformats-package.core-properties+xml';

export const EXTENDED_PROPERTIES_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';
export const EXTENDED_PROPERTIES_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.extended-properties+xml';

const NS_CP =
  'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const NS_DC = 'http://purl.org/dc/elements/1.1/';
const NS_DCTERMS = 'http://purl.org/dc/terms/';
const NS_XSI = 'http://www.w3.org/2001/XMLSchema-instance';
const NS_EXTENDED =
  'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const NS_VT =
  'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';

/** What a workbook says about itself. */
export interface DocumentProperties {
  /** Who wrote it (`dc:creator`). */
  readonly creator?: string;
  /** Who saved it last (`cp:lastModifiedBy`). */
  readonly lastModifiedBy?: string;
  readonly title?: string;
  readonly subject?: string;
  /** Space-separated words, as Excel's own box writes them. */
  readonly keywords?: string;
  readonly category?: string;
  readonly description?: string;
  /** What language it is written in (`dc:language`), as a tag like `ko-KR`. */
  readonly language?: string;
  /**
   * How many times it has been revised (`cp:revision`). Excel writes a
   * number, and the part's type is text, so it is kept as written.
   */
  readonly revision?: string;
  /** Where it stands (`cp:contentStatus`): "Draft", "Final", … */
  readonly contentStatus?: string;
  readonly created?: Date;
  readonly modified?: Date;
  readonly lastPrinted?: Date;
  /** The company behind the file (`docProps/app.xml`). */
  readonly company?: string;
  /** Who is in charge of it (`docProps/app.xml`). */
  readonly manager?: string;
}

/** Fields to change: `null` takes one out, `undefined` leaves it alone. */
export type PropertiesPatch = {
  readonly [K in keyof DocumentProperties]?:
    DocumentProperties[K] | null | undefined;
};

/** One field of a properties part, and how that part spells it. */
interface Field<N extends keyof DocumentProperties> {
  readonly name: N;
  readonly uri: string;
  /**
   * The prefix Excel spells it with, for a field the part does not hold
   * yet; `''` is the default namespace, which is how app.xml is written.
   */
  readonly prefix: string;
  readonly local: string;
  readonly date: boolean;
  /** Whether Excel marks the date with `xsi:type` (the dcterms fields). */
  readonly typed: boolean;
}

function field<N extends keyof DocumentProperties>(
  name: N,
  uri: string,
  prefix: string,
  local: string,
  date = false,
  typed = false,
): Field<N> {
  return { name, uri, prefix, local, date, typed };
}

/** A part this file reads and writes: its root, its fields, its name. */
interface PartSpec<N extends keyof DocumentProperties> {
  readonly partName: string;
  readonly rootUri: string;
  readonly rootLocal: string;
  readonly fields: readonly Field<N>[];
}

/** A field set, waiting to be written; `null` takes it out. */
type Taken<N extends keyof DocumentProperties> = readonly [
  N,
  string | Date | null,
];

/** Whether two lists of names say the same thing in the same order. */
function same(one: readonly string[], other: readonly string[]): boolean {
  return (
    one.length === other.length && one.every((name, at) => name === other[at])
  );
}

/**
 * A date as W3CDTF to the second, which is what Excel writes and what the
 * `xsi:type` says. A file may hold more than that, and reading keeps it.
 */
function formatDate(date: Date): string {
  return `${date.toISOString().slice(0, 19)}Z`;
}

/**
 * A part holding fields as the text of elements under its root, edited
 * where they stand.
 */
abstract class PropertiesPart<N extends keyof DocumentProperties> {
  private root: Located | undefined;
  /** Fields set since the part was read; `null` takes one out. */
  private readonly changes = new Map<N, string | Date | null>();
  private created = false;

  protected constructor(
    private readonly spec: PartSpec<N>,
    private readonly text: string,
  ) {
    // Bytes that could not be read as text come in as nothing at all, and
    // so are left unread: the part keeps what it had.
    if (text === '') return;
    try {
      const root = enter(new Map(), outline(text, 3));
      if (localIn(root, spec.rootUri) === spec.rootLocal) this.root = root;
    } catch {
      // Left unread, and so unwritten: the part keeps its bytes.
    }
  }

  /** Marks a part this file made rather than read. */
  protected madeHere(): void {
    this.created = true;
  }

  /** Whether the part could be read, and so can be changed. */
  get editable(): boolean {
    return this.root !== undefined;
  }

  get isModified(): boolean {
    return this.changes.size > 0;
  }

  /** Whether this part is one xcelljs made rather than read. */
  get isNew(): boolean {
    return this.created;
  }

  /** What one field says: what was set, else what the part holds. */
  protected held(name: N): string | Date | undefined {
    const change = this.changes.get(name);
    if (change !== undefined) return change ?? undefined;
    return this.valueOf(this.fieldOf(name));
  }

  private fieldOf(name: N): Field<N> {
    return this.spec.fields.find((spec) => spec.name === name)!;
  }

  /** What the part says for a text field, with anything set since. */
  protected heldText(name: N): string | undefined {
    const value = this.held(name);
    return typeof value === 'string' ? value : undefined;
  }

  /** What the part says for a date field, with anything set since. */
  protected heldDate(name: N): Date | undefined {
    const value = this.held(name);
    if (value instanceof Date) return value;
    if (typeof value !== 'string') return undefined;
    const read = new Date(value);
    return Number.isNaN(read.getTime()) ? undefined : read;
  }

  /** The text of the element holding this field, as the part has it. */
  private valueOf(spec: Field<N>): string | undefined {
    const element = this.elementOf(spec);
    return element && textOf(this.text, element.node);
  }

  private elementOf(spec: Field<N>): Located | undefined {
    if (!this.root) return undefined;
    return children(this.root).find(
      (child) => localIn(child, spec.uri) === spec.local,
    );
  }

  /**
   * Reads the whole patch, giving back what this part is to change, and
   * changes nothing. A field it cannot take stops the lot, so a patch
   * spanning both parts leaves neither half written.
   */
  check(patch: PropertiesPatch): Taken<N>[] {
    const taken: Taken<N>[] = [];
    for (const spec of this.spec.fields) {
      const value = patch[spec.name];
      if (value === undefined) continue;
      if (!this.root)
        throw new WriteError(
          `cannot set the workbook's properties: ${this.spec.partName} cannot be read`,
        );
      if (value === null) {
        taken.push([spec.name, null]);
        continue;
      }
      if (spec.date) {
        if (!(value instanceof Date) || Number.isNaN(value.getTime()))
          throw new WriteError(`${spec.name} must be a valid Date`);
        taken.push([spec.name, value]);
      } else {
        if (typeof value !== 'string')
          throw new WriteError(`${spec.name} must be text`);
        // Throws before anything is changed where XML cannot carry it.
        escapeText(value);
        taken.push([spec.name, value]);
      }
    }
    return taken;
  }

  /** Records what {@link check} read. */
  apply(taken: readonly Taken<N>[]): void {
    for (const [name, value] of taken) {
      // Taking out what the part does not hold asks nothing of it, so a
      // workbook told to clear a field it never had writes no part.
      if (value === null && this.elementOf(this.fieldOf(name)) === undefined)
        this.changes.delete(name);
      else this.changes.set(name, value);
    }
  }

  /**
   * Sets the fields named; the rest stay as they are. The whole patch is
   * read before anything is changed, so one field it cannot take leaves
   * the others where they were.
   */
  set(patch: PropertiesPatch): void {
    this.apply(this.check(patch));
  }

  /** The part with the fields set written into it. */
  serialize(): string {
    const edits: Edit[] = [];
    /** Elements the part does not hold yet, which all go in at the end. */
    const added: string[] = [];
    for (const spec of this.spec.fields) {
      if (!this.changes.has(spec.name)) continue;
      const value = this.changes.get(spec.name)!;
      const element = this.elementOf(spec);
      if (value === null) {
        // Only a field the part holds is recorded as taken out, so the
        // element is there to take out (see {@link apply}).
        edits.push({
          start: element!.node.open.start,
          end: element!.node.close.end,
          text: '',
        });
        continue;
      }
      const text = escapeText(
        value instanceof Date ? formatDate(value) : value,
      );
      if (element && element.node.open !== element.node.close) {
        // Only the text between the tags changes, so a prefix spelled
        // another way and any attributes the file gives it stay. The
        // comments written in there stay too, each on the side of the
        // value it was written on, as a defined name's do.
        const { before, after } = commentsIn(
          this.text.slice(element.node.open.end, element.node.close.start),
        );
        edits.push({
          start: element.node.open.end,
          end: element.node.close.start,
          text: `${before}${text}${after}`,
        });
        continue;
      }
      if (element) {
        // `<dc:title/>`: the start tag is kept whole — its attributes and
        // the prefix it is spelled with are the file's.
        const tag = this.text.slice(
          element.node.open.start,
          element.node.open.end,
        );
        edits.push({
          start: element.node.open.start,
          end: element.node.close.end,
          text: `${tag.slice(0, tag.lastIndexOf('/'))}>${text}</${element.node.name}>`,
        });
        continue;
      }
      const prefix = this.prefixFor(spec);
      const name = prefix === '' ? spec.local : `${prefix}:${spec.local}`;
      const typed = spec.typed ? ` ${this.xsiType(spec)}` : '';
      added.push(
        `<${name}${this.declarationFor(spec)}${typed}>${text}</${name}>`,
      );
    }
    if (added.length > 0) edits.push(this.insert(added.join('')));
    return splice(this.text, [...edits, ...this.moreEdits()]);
  }

  /** What a part holding more than fields has to write besides them. */
  protected moreEdits(): Edit[] {
    return [];
  }

  /** The part's text, for a subclass reading what it holds. */
  protected get source(): string {
    return this.text;
  }

  /** The root with the namespaces in effect at it, once it could be read. */
  protected get rootElement(): Located | undefined {
    return this.root;
  }

  /**
   * Where new elements go: inside the root, before its close tag. A part
   * written as one tag (`<cp:coreProperties/>`) has nothing inside it, so
   * it is opened to take them.
   */
  private insert(markup: string): Edit {
    const root = this.root!.node;
    if (root.open !== root.close)
      return { start: root.close.start, end: root.close.start, text: markup };
    const tag = this.text.slice(root.open.start, root.open.end);
    return {
      start: root.open.start,
      end: root.open.end,
      text: `${tag.slice(0, tag.lastIndexOf('/'))}>${markup}</${root.name}>`,
    };
  }

  /** The prefix bound to the field's namespace here, or Excel's own. */
  private prefixFor(spec: Field<N>): string {
    // What the field is usually spelled with, where the part binds it so
    // (`''` for the default namespace: app.xml writes its fields in it).
    if (this.root!.bindings.get(spec.prefix) === spec.uri) return spec.prefix;
    for (const [prefix, uri] of this.root!.bindings)
      if (uri === spec.uri && prefix !== '') return prefix;
    return spec.prefix;
  }

  /** The `xmlns` a new element needs where the part binds no prefix to it. */
  private declarationFor(spec: Field<N>): string {
    const prefix = this.prefixFor(spec);
    const bound = this.root!.bindings.get(prefix) === spec.uri;
    return bound ? '' : ` xmlns:${prefix}="${escapeAttribute(spec.uri)}"`;
  }

  /** `xsi:type="dcterms:W3CDTF"`, as Excel marks the two dcterms dates. */
  private xsiType(spec: Field<N>): string {
    const prefixes = [...this.root!.bindings]
      .filter(([, uri]) => uri === NS_XSI)
      .map(([prefix]) => prefix);
    const xsi = prefixes.find((prefix) => prefix !== '') ?? 'xsi';
    const bound = this.root!.bindings.get(xsi) === NS_XSI;
    const declaration = bound ? '' : ` xmlns:${xsi}="${NS_XSI}"`;
    return `${xsi}:type="${this.prefixFor(spec)}:W3CDTF"${declaration}`;
  }
}

/** The fields `docProps/core.xml` holds, in the order Excel writes them. */
const CORE_FIELDS = [
  field('creator', NS_DC, 'dc', 'creator'),
  field('title', NS_DC, 'dc', 'title'),
  field('subject', NS_DC, 'dc', 'subject'),
  field('description', NS_DC, 'dc', 'description'),
  field('language', NS_DC, 'dc', 'language'),
  field('keywords', NS_CP, 'cp', 'keywords'),
  field('category', NS_CP, 'cp', 'category'),
  field('lastModifiedBy', NS_CP, 'cp', 'lastModifiedBy'),
  field('lastPrinted', NS_CP, 'cp', 'lastPrinted', true),
  field('revision', NS_CP, 'cp', 'revision'),
  field('contentStatus', NS_CP, 'cp', 'contentStatus'),
  field('created', NS_DCTERMS, 'dcterms', 'created', true, true),
  field('modified', NS_DCTERMS, 'dcterms', 'modified', true, true),
] as const;

type CoreField = (typeof CORE_FIELDS)[number]['name'];

const CORE_SPEC: PartSpec<CoreField> = {
  partName: 'docProps/core.xml',
  rootUri: NS_CP,
  rootLocal: 'coreProperties',
  fields: CORE_FIELDS,
};

/**
 * The document properties part (`docProps/core.xml`): who wrote the file,
 * what it is called, and when it was made, changed and printed.
 */
export class CorePropertiesPart extends PropertiesPart<CoreField> {
  private constructor(text: string) {
    super(CORE_SPEC, text);
  }

  /** Reads the part; one that cannot be read says nothing and is not changed. */
  static parse(text: string): CorePropertiesPart {
    return new CorePropertiesPart(text);
  }

  /**
   * A part whose bytes could not even be read as text (the standard
   * allows UTF-16, which xcelljs does not read yet): it says nothing and
   * is never written, so the file keeps it as it is.
   */
  static unreadable(): CorePropertiesPart {
    return new CorePropertiesPart('');
  }

  /** A part holding nothing yet, spelled as Excel spells it. */
  static create(): CorePropertiesPart {
    const part = new CorePropertiesPart(
      `${XML_DECLARATION}<cp:coreProperties xmlns:cp="${NS_CP}" ` +
        `xmlns:dc="${NS_DC}" xmlns:dcterms="${NS_DCTERMS}" ` +
        `xmlns:dcmitype="http://purl.org/dc/dcmitype/" ` +
        `xmlns:xsi="${NS_XSI}"></cp:coreProperties>`,
    );
    part.madeHere();
    return part;
  }

  /** What the part says, with everything set since it was read. */
  read(): DocumentProperties {
    const held: {
      -readonly [K in CoreField]?: DocumentProperties[K];
    } = {};
    const text = (
      name:
        | 'creator'
        | 'lastModifiedBy'
        | 'title'
        | 'subject'
        | 'keywords'
        | 'category'
        | 'description'
        | 'language'
        | 'revision'
        | 'contentStatus',
    ) => {
      const value = this.heldText(name);
      if (value !== undefined) held[name] = value;
    };
    const date = (name: 'created' | 'modified' | 'lastPrinted') => {
      const value = this.heldDate(name);
      if (value !== undefined) held[name] = value;
    };
    text('creator');
    text('lastModifiedBy');
    text('title');
    text('subject');
    text('keywords');
    text('category');
    text('description');
    text('language');
    text('revision');
    text('contentStatus');
    date('created');
    date('modified');
    date('lastPrinted');
    return held;
  }
}

/** The fields that live in `docProps/core.xml`. */
export const CORE_PROPERTY_NAMES: readonly CoreField[] = CORE_FIELDS.map(
  (spec) => spec.name,
);

/** The fields `docProps/app.xml` holds, in the order Excel writes them. */
const EXTENDED_FIELDS = [
  field('company', NS_EXTENDED, '', 'Company'),
  field('manager', NS_EXTENDED, '', 'Manager'),
] as const;

type ExtendedField = (typeof EXTENDED_FIELDS)[number]['name'];

/** The fields that live in `docProps/app.xml` rather than `core.xml`. */
export const EXTENDED_PROPERTY_NAMES: readonly ExtendedField[] =
  EXTENDED_FIELDS.map((spec) => spec.name);

/**
 * What a caller said, read once each. A patch may be a class, a proxy
 * or anything else that answers when it is asked, and the two parts are
 * asked twice over (which part is touched, then what it takes), so the
 * words are taken down here first: a patch answering something new the
 * second time cannot make the file and the reading disagree.
 */
export function toldProperties(patch: PropertiesPatch): PropertiesPatch {
  const told: Record<string, unknown> = {};
  for (const spec of [...CORE_FIELDS, ...EXTENDED_FIELDS]) {
    const value = patch[spec.name];
    if (value !== undefined) told[spec.name] = value;
  }
  return told as PropertiesPatch;
}

const EXTENDED_SPEC: PartSpec<ExtendedField> = {
  partName: 'docProps/app.xml',
  rootUri: NS_EXTENDED,
  rootLocal: 'Properties',
  fields: EXTENDED_FIELDS,
};

/**
 * The extended properties part (`docProps/app.xml`). Of what it holds,
 * only the company and the manager are the workbook's to say: the rest
 * is the writing application's own (`Application`, `AppVersion`), or a
 * copy of what the workbook already says (`TitlesOfParts` lists the
 * sheets), and is left exactly as the file has it.
 */
export class ExtendedPropertiesPart extends PropertiesPart<ExtendedField> {
  private constructor(text: string) {
    super(EXTENDED_SPEC, text);
  }

  static parse(text: string): ExtendedPropertiesPart {
    return new ExtendedPropertiesPart(text);
  }

  /** Bytes that could not be read as text: see {@link CorePropertiesPart.unreadable}. */
  static unreadable(): ExtendedPropertiesPart {
    return new ExtendedPropertiesPart('');
  }

  /**
   * A part holding nothing yet. Only what the code sets goes in it: the
   * counters and the sheet list Excel writes are no business of ours, and
   * a wrong one is worse than none (openpyxl writes as little).
   */
  static create(): ExtendedPropertiesPart {
    const part = new ExtendedPropertiesPart(
      `${XML_DECLARATION}<Properties xmlns="${NS_EXTENDED}"></Properties>`,
    );
    part.madeHere();
    return part;
  }

  read(): DocumentProperties {
    const held: { -readonly [K in ExtendedField]?: string } = {};
    for (const spec of EXTENDED_FIELDS) {
      const value = this.heldText(spec.name);
      if (value !== undefined) held[spec.name] = value;
    }
    return held;
  }

  override get isModified(): boolean {
    return super.isModified || this.titles !== undefined;
  }

  /** The sheet names to write into the list, where they are not its own. */
  private titles: readonly string[] | undefined;
  /** The sheets the file had, which say which group of the list is theirs. */
  private had: readonly string[] = [];

  /**
   * Keeps the sheet list (`<TitlesOfParts>`, with its count in
   * `<HeadingPairs>`) in step with the workbook's worksheets: `had` are
   * the ones the file came with, `now` the ones it has. Excel writes
   * the names of every sheet there and shows them in File ▸ Properties;
   * a file whose list is stale still opens unrepaired and shows every
   * sheet (16.115 measured, 2026-12-01), so this is kept but nothing is
   * made for it. **A list is only ever brought into step with sheets
   * added or copied here**: one that was already stale is the file's,
   * and so is a part with no list (openpyxl writes none) or one whose
   * groups cannot be read.
   *
   * Only the sheets' own part of the list is written. A file may list
   * other things beside them — Excel puts the defined names in a second
   * group and the chart sheets in another — and those are the file's.
   */
  setSheetTitles(had: readonly string[], now: readonly string[]): void {
    this.titles = undefined;
    // Nothing was added or copied, so there is nothing to bring into
    // step: a list that does not say what the file holds says what the
    // file said, and that is not ours to correct.
    if (same(had, now)) return;
    this.had = had;
    const list = this.sheetList();
    if (list !== undefined && !same(list.names, now)) this.titles = [...now];
  }

  protected override moreEdits(): Edit[] {
    const wanted = this.titles;
    if (wanted === undefined) return [];
    // What the list says is read again here, against the text the edits
    // are made of: `setSheetTitles` only decided that it differs.
    const list = this.sheetList()!;
    const edits: Edit[] = [];
    const held = list.entries.slice(list.from, list.from + list.count);
    // An entry that stays is written where it stands, so its attributes
    // (`xml:space`), the prefix it is spelled with and the comments in
    // it are the file's, as a property's are.
    held.slice(0, wanted.length).forEach((entry, at) => {
      const text = escapeText(wanted[at]!);
      if (entry.node.open === entry.node.close) {
        const tag = this.source.slice(
          entry.node.open.start,
          entry.node.open.end,
        );
        edits.push({
          start: entry.node.open.start,
          end: entry.node.close.end,
          text: `${tag.slice(0, tag.lastIndexOf('/'))}>${text}</${entry.node.name}>`,
        });
        return;
      }
      const { before, after } = commentsIn(
        this.source.slice(entry.node.open.end, entry.node.close.start),
      );
      edits.push({
        start: entry.node.open.end,
        end: entry.node.close.start,
        text: `${before}${text}${after}`,
      });
    });
    for (const entry of held.slice(wanted.length))
      edits.push({
        start: entry.node.open.start,
        end: entry.node.close.end,
        text: '',
      });
    // The names the list has no entry for yet go in after the last one
    // of the group, spelled as the list itself is.
    const added = wanted
      .slice(held.length)
      .map((name) => `<${list.spelling}>${escapeText(name)}</${list.spelling}>`)
      .join('');
    if (added) edits.push({ start: list.at, end: list.at, text: added });
    // The vector says how many entries it holds, and the heading pair
    // how many of them are sheets.
    const tag = this.source.slice(
      list.vector.node.open.start,
      list.vector.node.open.end,
    );
    edits.push({
      start: list.vector.node.open.start,
      end: list.vector.node.open.end,
      text: editTag(tag, [
        ['size', String(list.entries.length - list.count + wanted.length)],
      ]),
    });
    const { before, after } = commentsIn(
      this.source.slice(
        list.countNode.node.open.end,
        list.countNode.node.close.start,
      ),
    );
    edits.push({
      start: list.countNode.node.open.end,
      end: list.countNode.node.close.start,
      text: `${before}${wanted.length}${after}`,
    });
    return edits;
  }

  /**
   * The sheets' part of `<TitlesOfParts>`: the entries it holds, where
   * the sheets' own start, how many there are and where their count is
   * written. Nothing where the part has no list, where the groups and
   * the entries do not add up, or where no group is the sheets'.
   */
  private sheetList():
    | {
        vector: Located;
        entries: Located[];
        names: string[];
        from: number;
        count: number;
        countNode: Located;
        /** The name an entry of the list is written with (`vt:lpstr`). */
        spelling: string;
        /** Where the sheets' entries go. */
        at: number;
      }
    | undefined {
    const root = this.rootElement;
    // The part was read once already (that is what `root` says), so
    // reading it again, deep enough for the vectors, cannot fail.
    if (!root) return undefined;
    const kids = children(enter(new Map(), outline(this.source, 5)));
    const vector = (name: string): Located | undefined => {
      const held = kids.find((kid) => localIn(kid, NS_EXTENDED) === name);
      return (
        held && children(held).find((kid) => localIn(kid, NS_VT) === 'vector')
      );
    };
    const titles = vector('TitlesOfParts');
    const pairs = vector('HeadingPairs');
    if (!titles || !pairs) return undefined;
    const entries = children(titles);
    if (entries.some((entry) => localIn(entry, NS_VT) !== 'lpstr'))
      return undefined;
    const variants = children(pairs);
    if (variants.length === 0 || variants.length % 2 !== 0) return undefined;
    const groups: { label: string; count: number; countNode: Located }[] = [];
    for (let at = 0; at < variants.length; at += 2) {
      const label = children(variants[at]!).find(
        (kid) => localIn(kid, NS_VT) === 'lpstr',
      );
      const countNode = children(variants[at + 1]!).find(
        (kid) => localIn(kid, NS_VT) === 'i4',
      );
      if (!label || !countNode) return undefined;
      const count = Number(textOf(this.source, countNode.node));
      if (!Number.isInteger(count) || count < 0) return undefined;
      groups.push({
        label: textOf(this.source, label.node).trim().toLowerCase(),
        count,
        countNode,
      });
    }
    if (groups.reduce((all, group) => all + group.count, 0) !== entries.length)
      return undefined;
    /** Where each group's entries start. */
    const starts = groups.map((_, at) =>
      groups.slice(0, at).reduce((all, group) => all + group.count, 0),
    );
    const says = (at: number) =>
      entries
        .slice(starts[at]!, starts[at]! + groups[at]!.count)
        .map((entry) => textOf(this.source, entry.node));
    // The sheets' group is the one Excel calls "Worksheets", or — for a
    // file whose Excel said it in another language — the one holding
    // exactly the sheets the file came with.
    const which = groups.some((group) => group.label === 'worksheets')
      ? groups.findIndex((group) => group.label === 'worksheets')
      : groups.findIndex((_, at) => same(says(at), this.had));
    if (which === -1) return undefined;
    const from = starts[which]!;
    const { count, countNode } = groups[which]!;
    const last = entries[from + count - 1];
    const before = entries[from - 1];
    // A vector written as one tag (`<vt:vector/>`) has nowhere to put
    // them, and a workbook always has a sheet, so there is nothing to
    // keep in step there.
    if (!last && !before && titles.node.open === titles.node.close)
      return undefined;
    return {
      vector: titles,
      entries,
      names: entries
        .slice(from, from + count)
        .map((entry) => textOf(this.source, entry.node)),
      from,
      count,
      countNode,
      // Spelled as the list itself is: an entry of the file's may have
      // declared its own prefix on itself, which a new one would not
      // carry (its namespace would then be nobody's).
      spelling: this.lpstrName(titles),
      at: last
        ? last.node.close.end
        : (before?.node.close.end ?? titles.node.open.end),
    };
  }

  /**
   * `vt:lpstr` as this part spells it, for a list with no entry to copy
   * — with the prefix of the list itself, which is in that namespace.
   */
  private lpstrName(vector: Located): string {
    const colon = vector.node.name.indexOf(':');
    return colon === -1 ? 'lpstr' : `${vector.node.name.slice(0, colon)}:lpstr`;
  }
}
