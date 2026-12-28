import type { AxisEdit } from '../model/shift';
import type { SharedString } from './shared-strings';

import { formatAddress, parseAddress } from '../model/address';
import { shiftIndex } from '../model/shift';
import { XML_DECLARATION, escapeAttribute, escapeText } from '../xml';
import { type Edit, splice } from '../xml';
import { getAttribute } from './attributes';
import { element, textOf } from './fragment';
import { NS_MAIN, Spelling } from './namespace';
import { type OutlineNode, outline } from './outline';
import { Scope } from './scope';
import { parseStringItem, serializeStringBody } from './shared-strings';
import { editTag, opened } from './tag';

export const COMMENTS_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
export const COMMENTS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';

/** A note's content as stored in the comments part. */
export interface StoredNote {
  readonly text: SharedString;
  /** `undefined` when the author id points at no author. */
  readonly author: string | undefined;
}

interface Item {
  readonly row: number;
  readonly col: number;
  /** Original markup, while the comment is unchanged. */
  readonly xml: string | undefined;
  /** The comment as read, rewritten in place when its text or author changes. */
  readonly source: Source | undefined;
  readonly authorId: number;
  readonly text: SharedString;
}

/**
 * A comment read from the file. A change replaces only its `<text>` (or
 * puts one first) and its `authorId`, so its other attributes (`xr:uid`,
 * `shapeId`) and children stay.
 */
interface Source {
  readonly xml: string;
  /** End of the start tag within `xml`. */
  readonly openEnd: number;
  /** The `<text>` element within `xml`; equal for an insertion point. */
  readonly textStart: number;
  readonly textEnd: number;
  /** The comment's qualified name, for a self-closing one opened up. */
  readonly name: string;
  readonly selfClosing: boolean;
  /** The bindings inside the comment, where its new `<text>` goes. */
  readonly scope: Scope;
  /** The names of its revision ids (`xr:uid`), which a copy drops. */
  readonly revisionIds: readonly string[];
}

const key = (row: number, col: number) => `${row}:${col}`;

/**
 * A comment at another cell: its `ref` rewritten, the rest as it was; a
 * copy (`copy`) also drops the revision ids.
 */
function moved(item: Item, row: number, col: number, copy = false): Item {
  const source = item.source;
  if (!source) return { ...item, row, col };
  const tag = editTag(source.xml.slice(0, source.openEnd), [
    ['ref', formatAddress({ row, col })],
    ...(copy ? source.revisionIds : []).map(
      (name) => [name, undefined] as const,
    ),
  ]);
  const delta = tag.length - source.openEnd;
  const xml = tag + source.xml.slice(source.openEnd);
  return {
    ...item,
    row,
    col,
    // Unchanged otherwise, it is written as it now reads.
    xml: item.xml === undefined ? undefined : xml,
    source: {
      ...source,
      xml,
      openEnd: tag.length,
      textStart: source.textStart + delta,
      textEnd: source.textEnd + delta,
    },
  };
}

/**
 * A `<text>` element's value, its elements judged by namespace: the markup
 * is first spelled with one prefix (the `<text>`'s own) for every
 * SpreadsheetML element in it, since the string reader goes by prefix.
 * Another element that has that prefix gets one of its own, declared on it
 * and used nowhere else in the markup.
 */
function readText(markup: string, scope: Scope, ns: Spelling): SharedString {
  const root = outline(markup, 3);
  const prefix = prefixOf(root.name);
  // A prefix for foreign elements that the markup does not use anywhere.
  let other = 'xcelljs-other';
  for (let n = 2; markup.includes(other); n++) other = `xcelljs-other${n}`;
  const edits: Edit[] = [];
  const rename = (node: OutlineNode, name: string) => {
    edits.push({
      start: node.open.start + 1,
      end: node.open.start + 1 + node.name.length,
      text: name,
    });
    if (node.close !== node.open)
      edits.push({
        start: node.close.start + 2,
        end: node.close.start + 2 + node.name.length,
        text: name.split(' ')[0]!,
      });
  };
  const visit = (node: OutlineNode, outer: Scope) => {
    const inner = outer.enter(node.attributes);
    const local = inner.local(node.name);
    const own = prefixOf(node.name);
    if (local !== undefined && own !== prefix)
      rename(node, prefix ? `${prefix}:${local}` : local);
    else if (local === undefined && own === prefix) {
      const colon = node.name.indexOf(':');
      const uri = inner.uri(own);
      const name = `${other}:${node.name.slice(colon + 1)}`;
      // An element in no namespace stays undeclared: it is only read past.
      rename(
        node,
        uri ? `${name} xmlns:${other}="${escapeAttribute(uri)}"` : name,
      );
    }
    for (const child of node.children) visit(child, inner);
  };
  visit(root, scope);
  return parseStringItem(splice(markup, edits), spellingOf(root.name, ns));
}

function prefixOf(name: string): string {
  const colon = name.indexOf(':');
  return colon === -1 ? '' : name.slice(0, colon);
}

/** A spelling for SpreadsheetML elements written with the prefix of `name`. */
function spellingOf(name: string, ns: Spelling): Spelling {
  const colon = name.indexOf(':');
  const prefix = colon === -1 ? '' : name.slice(0, colon);
  if (prefix === ns.prefix) return ns;
  // The markup has just been rewritten to spell every SpreadsheetML
  // element with this prefix, so bind it: names are read by what a
  // prefix stands for, and this one stands for SpreadsheetML here.
  // Whichever spelling of the namespace the part uses is the one its
  // own prefix is already bound to.
  const main = ns.bindings.get(ns.prefix)!;
  return new Spelling(
    prefix,
    ns.strict,
    ns.relationshipsPrefix,
    new Map(ns.bindings).set(prefix, main),
  );
}

/**
 * A sheet's comments part (the notes' text and authors). Comments left
 * alone keep their markup; a changed one keeps all but its text; new authors
 * are appended and unused ones stay, since ids index the list. Children of
 * the root other than the two lists are copied as they are.
 */
export class CommentsPart {
  private readonly items: (Item | string)[] = [];
  private readonly byCell = new Map<string, Item>();
  private readonly authors: string[] = [];
  /** Original `<author>` markup, kept as written. */
  private readonly authorXml: string[] = [];
  private readAuthors = 0;
  /** Author ids by name (the first of duplicates). */
  private readonly authorIds = new Map<string, number>();
  /** The furthest cell (row-major) of any note, for appending without a search. */
  private last = { row: 0, col: 0 };
  private modified = false;

  private constructor(
    private readonly text: string,
    private readonly root: OutlineNode,
    private readonly ns: Spelling,
  ) {}

  /** Reads a comments part; `undefined` when it is not one xcelljs can model. */
  static parse(text: string): CommentsPart | undefined {
    let root: OutlineNode;
    let ns: Spelling;
    try {
      root = outline(text, 3);
      ns = Spelling.fromRoot(root.name, root.attributes);
    } catch {
      return undefined;
    }
    const scope = Scope.of(ns).enter(root.attributes);
    if (
      !ns.is(root.name, 'comments') ||
      !root.children.some(
        (c) => scope.enter(c.attributes).local(c.name) === 'commentList',
      )
    )
      return undefined;
    const part = new CommentsPart(text, root, ns);
    part.read();
    return part;
  }

  static create(): CommentsPart {
    return CommentsPart.parse(
      `${XML_DECLARATION}<comments xmlns="${NS_MAIN}"><authors/><commentList/></comments>`,
    )!;
  }

  private read(): void {
    const { text, ns } = this;
    const scope = Scope.of(ns).enter(this.root.attributes);
    for (const child of this.root.children) {
      const inner = scope.enter(child.attributes);
      const local = inner.local(child.name);
      if (local === 'authors') {
        for (const author of child.children) {
          // Other elements stay in place but are no author.
          if (inner.enter(author.attributes).local(author.name) === 'author') {
            const name = textOf(text, author);
            if (!this.authorIds.has(name))
              this.authorIds.set(name, this.authors.length);
            this.authors.push(name);
          }
          this.authorXml.push(text.slice(author.open.start, author.close.end));
        }
        this.readAuthors = this.authors.length;
      } else if (local === 'commentList') {
        for (const comment of child.children) this.readComment(comment, inner);
      }
    }
  }

  private readComment(comment: OutlineNode, list: Scope): void {
    const { text, ns } = this;
    const start = comment.open.start;
    const xml = text.slice(start, comment.close.end);
    const scope = list.enter(comment.attributes);
    const cell = parseAddress(getAttribute(comment.attributes, 'ref') ?? '');
    if (
      scope.local(comment.name) !== 'comment' ||
      !cell ||
      this.byCell.has(key(cell.row, cell.col))
    ) {
      this.items.push(xml);
      return;
    }
    const body = comment.children.find(
      (c) => scope.enter(c.attributes).local(c.name) === 'text',
    );
    const selfClosing = comment.open === comment.close;
    const openEnd = comment.open.end - start;
    const source: Source = {
      xml,
      openEnd,
      textStart: body ? body.open.start - start : openEnd,
      textEnd: body ? body.close.end - start : openEnd,
      name: comment.name,
      selfClosing,
      scope,
      revisionIds: scope.revisionIds(comment.attributes),
    };
    const item: Item = {
      row: cell.row,
      col: cell.col,
      xml,
      source,
      authorId: Number(getAttribute(comment.attributes, 'authorId')),
      text: body
        ? readText(text.slice(body.open.start, body.close.end), scope, ns)
        : { kind: 'string', value: '' },
    };
    this.items.push(item);
    this.byCell.set(key(cell.row, cell.col), item);
    if (
      cell.row > this.last.row ||
      (cell.row === this.last.row && cell.col > this.last.col)
    )
      this.last = cell;
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Number of notes xcelljs can read (one per cell). */
  get size(): number {
    return this.byCell.size;
  }

  /** Whether no comment is left, read or not. */
  get isEmpty(): boolean {
    return this.items.length === 0;
  }

  get(row: number, col: number): StoredNote | undefined {
    const item = this.byCell.get(key(row, col));
    return item && this.toNote(item);
  }

  /** Every note with its cell, in file order. */
  entries(): [number, number, StoredNote][] {
    const entries: [number, number, StoredNote][] = [];
    for (const item of this.items)
      if (typeof item !== 'string')
        entries.push([item.row, item.col, this.toNote(item)]);
    return entries;
  }

  private toNote(item: Item): StoredNote {
    return { text: item.text, author: this.authors[item.authorId] };
  }

  /**
   * Sets a cell's note. A note that exists keeps its author unless one is
   * given; a new one without an author gets the empty author.
   */
  set(
    row: number,
    col: number,
    text: SharedString,
    author: string | undefined,
  ): void {
    const existing = this.byCell.get(key(row, col));
    const authorId =
      author === undefined && existing
        ? existing.authorId
        : this.authorId(author ?? '');
    const item: Item = {
      row,
      col,
      xml: undefined,
      source: existing?.source,
      authorId,
      text,
    };
    if (existing) {
      this.items[this.items.indexOf(existing)] = item;
      this.byCell.set(key(row, col), item);
      this.modified = true;
    } else this.place(item);
  }

  /**
   * Copies the note of cell `from` to cell `to`, which has none: same
   * text and author. A comment read from the file keeps its markup, its
   * `ref` rewritten and its revision ids dropped.
   */
  copy(
    from: { row: number; col: number },
    to: { row: number; col: number },
  ): void {
    this.place(
      moved(this.byCell.get(key(from.row, from.col))!, to.row, to.col, true),
    );
  }

  /**
   * The part's text (with the changes made) for a copy of its sheet: the
   * same notes, less their revision ids (see {@link copy}).
   */
  copiedText(): string {
    const copy = CommentsPart.parse(this.serialize())!;
    for (const [i, item] of copy.items.entries())
      if (typeof item !== 'string')
        copy.items[i] = moved(item, item.row, item.col, true);
    copy.modified = true;
    return copy.serialize();
  }

  /** Puts a note on a cell without one, in row-major order. */
  private place(item: Item): void {
    const { row, col } = item;
    if (row > this.last.row || (row === this.last.row && col > this.last.col)) {
      // After every note (rows written in order): no search.
      this.items.push(item);
      this.last = { row, col };
    } else {
      // In row-major order among the notes before it.
      const at = this.items.findIndex(
        (i) =>
          typeof i !== 'string' &&
          (i.row > row || (i.row === row && i.col > col)),
      );
      this.items.splice(at === -1 ? this.items.length : at, 0, item);
    }
    this.byCell.set(key(row, col), item);
    this.modified = true;
  }

  /**
   * Says why a row or column edit cannot move the comments, or `undefined`:
   * comments it cannot read cannot move, and a note pushed off the sheet
   * would be lost. Nothing is changed.
   */
  checkShift(edit: AxisEdit): string | undefined {
    for (const item of this.items) {
      if (typeof item === 'string')
        return 'its comments part holds comments xcelljs cannot read';
      const at = edit.axis === 'row' ? item.row : item.col;
      if (edit.count > 0 && shiftIndex(at, edit) === undefined)
        return `it would push the note on ${formatAddress(item)} off the sheet`;
    }
    return undefined;
  }

  /**
   * Moves the notes with their cells; a note whose cell is deleted goes. A
   * comment read from the file changes only its `ref`. Returns how each
   * note moved: its cell before and after (`undefined` when it went).
   */
  shift(edit: AxisEdit): {
    from: { row: number; col: number };
    to: { row: number; col: number } | undefined;
  }[] {
    const moves = [];
    const items: Item[] = [];
    // Comments it cannot read are refused by checkShift: all are items.
    for (const item of this.items as Item[]) {
      const row = edit.axis === 'row' ? shiftIndex(item.row, edit) : item.row;
      const col = edit.axis === 'col' ? shiftIndex(item.col, edit) : item.col;
      const from = { row: item.row, col: item.col };
      if (row === undefined || col === undefined) {
        moves.push({ from, to: undefined });
        continue;
      }
      if (row === item.row && col === item.col) {
        items.push(item);
        continue;
      }
      moves.push({ from, to: { row, col } });
      items.push(moved(item, row, col));
    }
    if (moves.length === 0) return moves;
    // Not `push(...items)`: a call takes only so many arguments.
    this.items.length = 0;
    for (const item of items) this.items.push(item);
    this.byCell.clear();
    this.last = { row: 0, col: 0 };
    for (const item of items) {
      this.byCell.set(key(item.row, item.col), item);
      if (
        item.row > this.last.row ||
        (item.row === this.last.row && item.col > this.last.col)
      )
        this.last = { row: item.row, col: item.col };
    }
    this.modified = true;
    return moves;
  }

  /** Removes a cell's note; returns whether it had one. */
  remove(row: number, col: number): boolean {
    const item = this.byCell.get(key(row, col));
    if (!item) return false;
    this.items.splice(this.items.indexOf(item), 1);
    this.byCell.delete(key(row, col));
    this.modified = true;
    return true;
  }

  private authorId(author: string): number {
    let id = this.authorIds.get(author);
    if (id === undefined) {
      id = this.authors.push(author) - 1;
      this.authorIds.set(author, id);
    }
    return id;
  }

  /** The part's text, with the changes made. */
  serialize(): string {
    if (!this.modified) return this.text;
    const { text, root, ns } = this;
    // New elements are written with the bindings in effect where they go.
    const authors = (inner: Scope) =>
      this.authorXml.join('') +
      this.authors
        .slice(this.readAuthors)
        .map((a) => element(inner, 'author', '', () => escapeText(a)))
        .join('');
    const comments = (inner: Scope) => {
      let xml = '';
      for (const item of this.items) {
        if (typeof item === 'string') xml += item;
        else if (item.xml !== undefined) xml += item.xml;
        else xml += this.writeComment(item, inner);
      }
      return xml;
    };
    const scope = Scope.of(ns).enter(root.attributes);
    let xml = text.slice(0, root.open.end);
    let pos = root.open.end;
    let hasAuthors = false;
    for (const child of root.children) {
      const inner = scope.enter(child.attributes);
      const local = inner.local(child.name);
      const isAuthors = local === 'authors';
      if (!isAuthors && local !== 'commentList') continue;
      const open = opened(text.slice(child.open.start, child.open.end));
      const name = open.slice(1).split(/[\s/>]/)[0]!;
      xml += text.slice(pos, child.open.start);
      if (!isAuthors && !hasAuthors)
        xml += element(scope, 'authors', '', authors);
      xml += `${open}${isAuthors ? authors(inner) : comments(inner)}</${name}>`;
      hasAuthors ||= isAuthors;
      pos = child.close.end;
    }
    return xml + text.slice(pos);
  }

  /** A changed comment: rewritten in place when read, else new in `list`. */
  private writeComment(item: Item, list: Scope): string {
    const id = String(item.authorId);
    const source = item.source;
    if (!source)
      return element(
        list,
        'comment',
        ` ref="${formatAddress(item)}" authorId="${id}"`,
        (inner) => this.textElement(inner, item.text),
      );
    const { xml, openEnd, textStart, textEnd } = source;
    const body = this.textElement(source.scope, item.text);
    const open = editTag(xml.slice(0, openEnd), [
      ['ref', formatAddress(item)],
      ['authorId', id],
    ]);
    if (source.selfClosing) return `${opened(open)}${body}</${source.name}>`;
    return `${open}${xml.slice(openEnd, textStart)}${body}${xml.slice(textEnd)}`;
  }

  /** A `<text>` written where `scope` is in effect, its runs under the prefix it binds. */
  private textElement(scope: Scope, value: SharedString): string {
    return element(scope, 'text', '', (inner) =>
      serializeStringBody(value, spellingOf(inner.element('t').name, this.ns)),
    );
  }
}
