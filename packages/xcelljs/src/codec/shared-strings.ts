import type { Font } from '../model/style';
import type { RichTextRun } from '../model/value';
import type { TagSpan, XmlAttribute } from '../xml';
import type { OutlineNode } from './outline';

import { SpreadsheetError } from '../util/errors';
import { SaxParser, XML_DECLARATION, escapeText } from '../xml';
import { splice } from '../xml';
import { NS_MAIN, Spelling, bind } from './namespace';
import { markup, outline } from './outline';
import { parseFont, serializeFont } from './style-xml';
import { appendToSection, setAttribute } from './styles';
import { decodeXstring, encodeXstring } from './xstring';

/** Nothing more to bind: the scope in hand already holds it. */
const EMPTY: readonly XmlAttribute[] = [];

export type SharedString =
  | { readonly kind: 'string'; readonly value: string }
  | { readonly kind: 'richText'; readonly runs: readonly RichTextRun[] };

/**
 * How an entry is held:
 * - plain text as the bare string where no caller can hold the entry object
 *   (a read-only table, appended strings): millions of `{ kind, value }`
 *   wrappers would outweigh the text itself;
 * - appended rich text as its markup, serialized when it was added, so later
 *   changes to the caller's object cannot change what was already written;
 * - entries read from the file as the table's own objects.
 */
type Stored = SharedString | string | AppendedRich;

interface AppendedRich {
  readonly kind: 'appended';
  readonly xml: string;
}

/** What only writing needs: the original part, spliced on serialize. */
interface Source {
  readonly text: string;
  readonly ns: Spelling;
  readonly root: OutlineNode;
  readonly originalCount: number | undefined;
}

/**
 * The shared string table (`xl/sharedStrings.xml`). Existing `<si>` entries
 * are never rewritten, so phonetic runs and anything else unmodelled survive;
 * new strings are appended.
 */
export class SharedStringsPart {
  private readonly items: Stored[];
  /** Entries read from the file; later ones were appended. */
  private readonly originalLength: number;
  /**
   * Lookups for {@link indexOf}, built on first use: a table that is only
   * read (the streaming reader, a workbook that adds no strings) never pays
   * for them. Tables can hold millions of strings.
   */
  private lookup:
    | {
        readonly plain: Map<string, number>;
        /** Appended rich text by its markup → its index. */
        readonly rich: Map<string, number>;
        /** Entry objects read from the file → their index. */
        readonly identity: WeakMap<SharedString, number>;
      }
    | undefined;
  private references: number | undefined;

  private constructor(
    /** `undefined` for a read-only table, which must not be written. */
    private readonly source: Source | undefined,
    items: Stored[],
  ) {
    this.items = items;
    this.originalLength = items.length;
  }

  /**
   * Parses a table. A `readOnly` table keeps nothing of the original part,
   * which only writing needs: no text, no root, and no strings that point
   * into the text. It hands out a fresh object per get(), and must not be
   * added to or serialized.
   */
  static parse(
    text: string,
    options: { readonly readOnly?: boolean } = {},
  ): SharedStringsPart {
    const { root, ns, entries } = readStringTable(text, !!options.readOnly);
    if (options.readOnly) return new SharedStringsPart(undefined, entries);
    const count = root.attributes.find((a) => a.name === 'count')?.value;
    return new SharedStringsPart(
      {
        text,
        ns,
        root,
        originalCount: count === undefined ? undefined : Number(count),
      },
      entries,
    );
  }

  static create(): SharedStringsPart {
    return SharedStringsPart.parse(
      `${XML_DECLARATION}<sst xmlns="${NS_MAIN}" count="0" uniqueCount="0"/>`,
    );
  }

  get isModified(): boolean {
    return (
      this.items.length > this.originalLength || this.references !== undefined
    );
  }

  get(index: number): SharedString | undefined {
    return this.entryOf(this.items[index]);
  }

  /** Index of an entry with this content, appending one if needed. */
  indexOf(value: SharedString): number {
    // A value read from this table maps back to its own entry, even when another
    // entry has the same text (they may differ in phonetic runs).
    const lookup = this.lookups();
    const found = lookup.identity.get(value);
    if (found !== undefined) return found;
    if (value.kind === 'string') {
      const plain = lookup.plain.get(value.value);
      if (plain !== undefined) return plain;
    }
    // Serialize first: a value that cannot be written must not leave an entry
    // (and an index) behind, or later indexes would point past the markup.
    // Plain text keeps no markup (serialize() writes it again): held for every
    // new string it would cost more memory than the strings.
    const xml = serializeStringItem(value, this.source!.ns);
    let stored: Stored;
    if (value.kind === 'string') {
      stored = value.value;
    } else {
      const rich = lookup.rich.get(xml);
      if (rich !== undefined) return rich;
      stored = { kind: 'appended', xml };
    }
    const index = this.items.length;
    this.items.push(stored);
    this.remember(lookup, stored, index);
    return index;
  }

  /** Records how many cells refer to the table, for the `count` attribute. */
  setReferenceCount(count: number): void {
    // `count` is optional: never add it, only keep an existing one correct.
    const original = this.source!.originalCount;
    this.references =
      original === undefined || count === original ? undefined : count;
  }

  serialize(): string | undefined {
    if (!this.isModified) return undefined;
    // A read-only table is never modified: only indexOf() appends, and the
    // streaming reader that asks for one never writes.
    const { text, ns, root } = this.source!;
    let appended = '';
    for (let i = this.originalLength; i < this.items.length; i++) {
      const item = this.items[i]!;
      appended +=
        typeof item === 'string'
          ? serializeStringItem({ kind: 'string', value: item }, ns)
          : (item as AppendedRich).xml;
    }
    const edits = appendToSection(
      text,
      root,
      appended,
      this.items.length,
      'uniqueCount',
    );
    if (this.references !== undefined) {
      const open = edits[0]!;
      const tagEnd = open.text.indexOf('>') + 1;
      edits[0] = {
        ...open,
        text:
          setAttribute(
            open.text.slice(0, tagEnd),
            'count',
            String(this.references),
          ) + open.text.slice(tagEnd),
      };
    }
    return splice(text, edits);
  }

  private lookups(): NonNullable<SharedStringsPart['lookup']> {
    if (!this.lookup) {
      const lookup = {
        plain: new Map(),
        rich: new Map(),
        identity: new WeakMap(),
      };
      this.items.forEach((entry, i) => this.remember(lookup, entry, i));
      this.lookup = lookup;
    }
    return this.lookup;
  }

  private remember(
    lookup: NonNullable<SharedStringsPart['lookup']>,
    entry: Stored,
    index: number,
  ): void {
    if (typeof entry === 'string') {
      // Bare strings in a writable table were appended, which happens only
      // when `plain` has no entry for that text yet.
      lookup.plain.set(entry, index);
    } else if (entry.kind === 'appended') {
      lookup.rich.set(entry.xml, index);
    } else {
      // The table's own objects, read from the file: each is remembered once.
      lookup.identity.set(entry, index);
      if (entry.kind === 'string' && !lookup.plain.has(entry.value))
        lookup.plain.set(entry.value, index);
    }
  }

  private entryOf(stored: Stored | undefined): SharedString | undefined {
    if (typeof stored === 'string') return { kind: 'string', value: stored };
    if (stored?.kind === 'appended')
      return parseStringItem(stored.xml, this.source!.ns);
    return stored;
  }

  /** Number of entries, appended ones included. */
  get length(): number {
    return this.items.length;
  }
}

/**
 * Reads a whole shared string table in one SAX pass. Tables can hold millions
 * of strings, so each `<si>` is decoded as it streams past instead of being
 * sliced out and parsed again.
 */
function readStringTable(
  text: string,
  bare: boolean,
): {
  root: OutlineNode;
  ns: Spelling;
  entries: Stored[];
} {
  let root:
    | { name: string; attributes: readonly XmlAttribute[]; open: TagSpan }
    | undefined;
  let ns: Spelling | undefined;
  let close: TagSpan | undefined;
  const entries: Stored[] = [];
  let depth = 0;
  let item: { text: string; runs: RichTextRun[] } | undefined;
  let run: { text: string; font?: Font } | undefined;
  /** Where text goes: the item's own <t>, a run's <t>, or nowhere (rPh). */
  let target: 'item' | 'run' | undefined;
  let collected = '';
  let rPrStart: number | undefined;
  let skip = 0; // depth of a subtree whose text is not part of the value (rPh)
  /**
   * The declarations in effect at the element being opened, one entry
   * per element still open. A file may bind SpreadsheetML to more than
   * one prefix: reading `<si>` by the root's prefix alone would drop
   * the others, and every entry after a dropped one moves up, so a
   * cell pointing at an index quietly gets another entry's text.
   */
  let bindings: ReadonlyMap<string, string> = new Map<string, string>();
  /** Only the elements that declared something: almost none does. */
  const scopes: { depth: number; outer: ReadonlyMap<string, string> }[] = [];
  /**
   * Whether anything below the root declared a namespace. The root's
   * own declarations are already in the Spelling, so without this a
   * part pays a lookup per entry for what almost no file does.
   */
  let rebound = false;
  const localIn = (name: string, here: ReadonlyMap<string, string>) =>
    rebound ? ns!.localBound(name, here, EMPTY) : ns!.local(name);

  const parser = new SaxParser({
    openTag(name, attributes, _selfClosing, span) {
      depth++;
      // What is in scope inside this element, its own declarations
      // included, so nothing below binds them a second time.
      const outer = bindings;
      const here = bind(outer, attributes);
      if (here !== outer) {
        scopes.push({ depth, outer });
        bindings = here;
        if (depth > 1) rebound = true;
      }
      if (depth === 1) {
        root = { name, attributes, open: span };
        ns = Spelling.fromRoot(name, attributes);
        if (!ns.is(name, 'sst'))
          throw new SpreadsheetError(
            `shared strings root is <${name}>, expected <sst>`,
          );
        return;
      }
      if (skip) return;
      const local = localIn(name, here);
      if (depth === 2) {
        if (local === 'si') item = { text: '', runs: [] };
        return;
      }
      if (!item) return;
      if (depth === 3 && local === 't') {
        target = 'item';
        collected = '';
      } else if (depth === 3 && local === 'r') {
        run = { text: '' };
      } else if (depth === 3 && local === 'rPh') {
        skip = depth;
      } else if (depth === 4 && run && local === 'rPr') {
        rPrStart = span.start;
      } else if (depth === 4 && run && local === 't') {
        target = 'run';
        collected = '';
      }
    },
    closeTag(name, span) {
      const at = depth--;
      // What was in scope inside the element now closing: its own
      // declarations are already here, so none is passed again.
      const inner = bindings;
      if (scopes[scopes.length - 1]?.depth === at)
        bindings = scopes.pop()!.outer;
      if (skip) {
        if (at === skip) skip = 0;
        return;
      }
      if (at === 1) {
        close = span;
        return;
      }
      if (!item) return;
      if (at === 2) {
        const entry: SharedString | string =
          item.runs.length === 0
            ? bare
              ? item.text
              : { kind: 'string', value: item.text }
            : {
                kind: 'richText',
                runs: item.text
                  ? [{ text: item.text }, ...item.runs]
                  : item.runs,
              };
        entries.push(bare ? detach(entry) : entry);
        item = undefined;
      } else if (
        target &&
        (at === 3 || at === 4) &&
        localIn(name, inner) === 't'
      ) {
        const value = decodeXstring(collected);
        if (target === 'item') item.text += value;
        else run!.text += value;
        target = undefined;
      } else if (at === 4 && rPrStart !== undefined) {
        run!.font = parseFont(text.slice(rPrStart, span.end), ns!);
        rPrStart = undefined;
      } else if (at === 3 && run) {
        item.runs.push(
          run.font ? { text: run.text, font: run.font } : { text: run.text },
        );
        run = undefined;
      }
    },
    text(value) {
      if (target) collected += value;
    },
    cdata(value) {
      if (target) collected += value;
    },
  });
  parser.write(text);
  parser.end();
  // The SAX parser rejects a document without a root element.
  return {
    root: { ...root!, close: close!, children: [] },
    ns: ns!,
    entries,
  };
}

/**
 * A copy that shares no memory with the part's text. V8 keeps substrings of
 * 13 or more characters as views of their parent, so one kept value would
 * keep the whole (possibly huge) part alive. Rich text is rare and holds
 * nested strings (fonts too), so it is copied whole.
 */
function detach<T extends SharedString | string>(entry: T): T {
  if (typeof entry !== 'string') return JSON.parse(JSON.stringify(entry)) as T;
  // Concatenating and slicing again makes V8 copy the characters into a new
  // string of their own.
  return (entry.length < 13 ? entry : (' ' + entry).slice(1)) as T;
}

/** Parses an `<si>` or `<is>` (inline string) element. */
export function parseStringItem(xml: string, ns: Spelling): SharedString {
  const root = outline(xml, 2);
  let text = '';
  const runs: RichTextRun[] = [];
  for (const child of root.children) {
    const local = ns.local(child.name);
    if (local === 't') {
      text += textOf(xml, child);
    } else if (local === 'r') {
      const t = child.children.find((c) => ns.is(c.name, 't'));
      const rPr = child.children.find((c) => ns.is(c.name, 'rPr'));
      const runText = t ? textOf(xml, t) : '';
      runs.push(
        rPr
          ? { text: runText, font: parseFont(markup(xml, rPr), ns) }
          : { text: runText },
      );
    }
    // rPh (phonetic runs) and phoneticPr are not part of the value.
  }
  if (runs.length === 0) return { kind: 'string', value: text };
  if (text) runs.unshift({ text });
  return { kind: 'richText', runs };
}

/** Decoded character data of a `<t>` element. */
function textOf(xml: string, node: OutlineNode): string {
  if (node.open === node.close) return '';
  let text = '';
  const parser = new SaxParser({
    text: (value) => (text += value),
    cdata: (value) => (text += value),
  });
  parser.write(markup(xml, node));
  parser.end();
  return decodeXstring(text);
}

/** ` xml:space="preserve"` when the text has whitespace a parser could drop, else nothing. */
export function xmlSpace(text: string): string {
  return /^\s|\s$|\n/.test(text) ? ' xml:space="preserve"' : '';
}

export function serializeStringItem(
  value: SharedString,
  ns: Spelling,
  tag = 'si',
): string {
  const q = (local: string) => ns.qualify(local);
  return `<${q(tag)}>${serializeStringBody(value, ns)}</${q(tag)}>`;
}

/** The children of an `<si>` (or `<is>`, `<text>`): `<t>`, or runs. */
export function serializeStringBody(value: SharedString, ns: Spelling): string {
  const q = (local: string) => ns.qualify(local);
  const t = (text: string) => {
    const space = xmlSpace(text);
    return `<${q('t')}${space}>${escapeText(encodeXstring(text))}</${q('t')}>`;
  };
  return value.kind === 'string'
    ? t(value.value)
    : value.runs
        .map(
          (run) =>
            `<${q('r')}>${run.font ? serializeFont(run.font, ns, 'run') : ''}${t(run.text)}</${q('r')}>`,
        )
        .join('');
}
