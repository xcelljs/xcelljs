import { XmlError } from '../util/errors';

/** An attribute in document order. */
export interface XmlAttribute {
  readonly name: string;
  readonly value: string;
}

/**
 * Where a tag sits in the whole document, in UTF-16 code units: `start` is the
 * `<`, `end` is one past the `>`. Lets callers splice regions of the original
 * text without re-serializing what they did not parse.
 */
export interface TagSpan {
  readonly start: number;
  readonly end: number;
}

export interface SaxHandler {
  openTag?(
    name: string,
    attributes: readonly XmlAttribute[],
    selfClosing: boolean,
    span: TagSpan,
  ): void;
  /** For a self-closing tag the span is the same as its `openTag` span. */
  closeTag?(name: string, span: TagSpan): void;
  text?(text: string): void;
  cdata?(text: string): void;
  comment?(text: string): void;
  processingInstruction?(target: string, data: string): void;
}

/** Upper bound of the name cache; OOXML parts use far fewer names. */
export const MAX_CACHED_NAMES = 1024;

/**
 * How deep elements may nest. Nothing in the corpus goes past ten, and a
 * reader that walks a tree by calling itself runs out of stack somewhere
 * past a few thousand, sooner where the caller is deep already.
 */
export const MAX_DEPTH = 256;

/**
 * How many namespace prefixes may be declared at once, the default one
 * among them. A real part declares a few dozen at most. An element that
 * declares one again puts its own in the place of the one above, so that
 * counts once. Whoever needs them all puts them together for an element,
 * so without a bound a small file could ask for the square of its size.
 */
export const MAX_NAMESPACES = 256;

/** From how many attributes on a set tells a duplicate sooner than a scan. */
const MANY_ATTRIBUTES = 32;

const PREDEFINED_ENTITIES = new Map([
  ['lt', '<'],
  ['gt', '>'],
  ['amp', '&'],
  ['quot', '"'],
  ['apos', "'"],
]);

/**
 * Incremental, non-validating SAX parser for the XML subset used by OOXML.
 *
 * - Feed text with {@link write} in chunks of any size, then call {@link end}.
 * - Checks well-formedness: matching tags, a single root, unique attributes,
 *   valid entity and character references.
 * - Bounds how deep elements nest ({@link MAX_DEPTH}) and how many
 *   namespaces are in effect at once ({@link MAX_NAMESPACES}).
 * - Refuses DOCTYPE outright. OOXML never uses it, and refusing it rules out
 *   entity-expansion and external-entity (XXE) attacks.
 * - Namespaces are not resolved; names are reported as written (`r:id`).
 */
export class SaxParser {
  private buffer = '';
  /** Offset of `buffer[0]` in the whole document, for error messages. */
  private consumed = 0;
  private readonly stack: string[] = [];
  /**
   * What ends the text or the markup the buffer stops in the middle of,
   * once that much of it is there to tell. Until it comes the pieces are
   * only put together: searching all of them again with each new one took
   * 1.4 s over 16 MB of space (2026-12-23). It is looked for in each new
   * piece alone, so what has arrived whole is never held back.
   */
  private waitsFor: '<' | '-->' | ']]>' | '?>' | 'tag end' | undefined;
  /** The last two characters held, where an end may be cut in two. */
  private last = '';
  /** In a tag that waits: the quote of the value it stops inside, or 0. */
  private quote = 0;
  /** The open elements that declare namespaces, and the names they do it by. */
  private readonly declaring: { depth: number; names: string[] }[] = [];
  /** Those names, each with how many open elements declare it. */
  private readonly inEffect = new Map<string, number>();
  private seenRoot = false;
  private ended = false;
  /**
   * Names already checked: documents reuse a small vocabulary of names. The
   * cache is capped, so a document with endless distinct names (one unknown
   * attribute per row) cannot grow it; names past the cap are checked each time.
   */
  private readonly validNames = new Set<string>();

  constructor(private readonly handler: SaxHandler) {}

  write(chunk: string): this {
    if (this.ended) throw new XmlError('write after end');
    const goesOn = this.brings(chunk);
    this.buffer += chunk;
    if (goesOn) this.process(false);
    return this;
  }

  end(): void {
    if (this.ended) return;
    this.process(true);
    this.ended = true;
    if (this.stack.length > 0) {
      throw new XmlError(
        `unclosed element <${this.stack[this.stack.length - 1]}>`,
        this.consumed,
      );
    }
    if (!this.seenRoot)
      throw new XmlError('document has no root element', this.consumed);
  }

  /** Whether this piece has the end of what the buffer stops in. */
  private brings(chunk: string): boolean {
    const end = this.waitsFor;
    if (end === undefined) return true;
    if (end === 'tag end') {
      const found = findTagEnd(chunk, 0, this.quote);
      this.quote = found.quote;
      return found.at !== -1;
    }
    if (chunk.includes(end) || (this.last + chunk.slice(0, 2)).includes(end))
      return true;
    this.last = (this.last + chunk.slice(-2)).slice(-2);
    return false;
  }

  /** Notes what the markup at `pos`, which has no end yet, waits for. */
  private waitFor(buf: string, pos: number): void {
    this.last = buf.slice(Math.max(pos, buf.length - 2));
    if (buf.startsWith('<!--', pos)) this.waitsFor = '-->';
    else if (buf.startsWith('<![CDATA[', pos)) this.waitsFor = ']]>';
    else if (buf.startsWith('<?', pos)) this.waitsFor = '?>';
    // A "<" alone, or a "<!" cut short, may still become any of them.
    else if (pos + 1 < buf.length && buf[pos + 1] !== '!') {
      this.waitsFor = 'tag end';
      this.quote = findTagEnd(buf, pos + 1).quote;
    }
  }

  private process(final: boolean): void {
    const buf = this.buffer;
    let pos = 0;
    this.waitsFor = undefined;
    while (pos < buf.length) {
      const lt = buf.indexOf('<', pos);
      if (lt === -1) {
        if (!final) {
          this.waitsFor = '<';
          this.last = '';
          break;
        }
        this.emitText(buf.slice(pos), pos);
        pos = buf.length;
        break;
      }
      if (lt > pos) this.emitText(buf.slice(pos, lt), pos);
      pos = lt;
      const next = this.parseMarkup(buf, pos);
      if (next === -1) {
        if (final)
          throw new XmlError('unterminated markup', this.consumed + pos);
        this.waitFor(buf, pos);
        break;
      }
      pos = next;
    }
    this.buffer = buf.slice(pos);
    this.consumed += pos;
  }

  /** Parses the markup starting at `buf[pos] === '<'`. Returns the end position, or -1 if incomplete. */
  private parseMarkup(buf: string, pos: number): number {
    const kind = buf.charCodeAt(pos + 1);
    // Element tags are almost all of a document: test for them first.
    if (kind !== 0x21 /* ! */ && kind !== 0x3f /* ? */) {
      if (kind === 0x2f /* / */) {
        // A close tag holds no quotes, so its end is the next ">"; one that
        // does goes through the quote-aware search, which reports it.
        const gt = buf.indexOf('>', pos + 2);
        if (gt !== -1) {
          const name = buf.slice(pos + 2, gt);
          if (!name.includes('"') && !name.includes("'")) {
            this.closeTag(name.trim(), pos, gt + 1);
            return gt + 1;
          }
        }
      } else {
        const next = this.scanOpenTag(buf, pos);
        if (next !== -1) return next;
      }
      // Incomplete or irregular: find the end first, then parse strictly.
      const end = findTagEnd(buf, pos + 1).at;
      if (end === -1) return -1;
      if (kind === 0x2f /* / */) {
        this.closeTag(buf.slice(pos + 2, end).trim(), pos, end + 1);
      } else {
        this.openTag(buf, pos + 1, end, pos);
      }
      return end + 1;
    }
    if (buf.startsWith('<!--', pos)) {
      const end = buf.indexOf('-->', pos + 4);
      if (end === -1) return -1;
      this.handler.comment?.(buf.slice(pos + 4, end));
      return end + 3;
    }
    if (buf.startsWith('<![CDATA[', pos)) {
      const end = buf.indexOf(']]>', pos + 9);
      if (end === -1) return -1;
      this.requireOpenElement('CDATA section', pos);
      this.handler.cdata?.(normalizeNewlines(buf.slice(pos + 9, end)));
      return end + 3;
    }
    if (buf.startsWith('<?', pos)) {
      const end = buf.indexOf('?>', pos + 2);
      if (end === -1) return -1;
      const body = buf.slice(pos + 2, end);
      const space = body.search(/\s/);
      const target = space === -1 ? body : body.slice(0, space);
      if (!target)
        throw new XmlError(
          'processing instruction without a target',
          this.consumed + pos,
        );
      this.handler.processingInstruction?.(
        target,
        space === -1 ? '' : body.slice(space).trim(),
      );
      return end + 2;
    }
    // Any other "<!": a declaration (DOCTYPE, ENTITY, …) or an incomplete
    // comment or CDATA start, which needs more text to tell apart.
    if (buf.length - pos < 9 && !buf.includes('>', pos)) return -1;
    if (buf.startsWith('<!DOCTYPE', pos)) {
      throw new XmlError('DOCTYPE is not allowed', this.consumed + pos);
    }
    throw new XmlError('unsupported markup declaration', this.consumed + pos);
  }

  private checkName(name: string, what: string, at: number): void {
    if (this.validNames.has(name)) return;
    if (!isName(name))
      throw new XmlError(`invalid ${what} name "${name}"`, this.consumed + at);
    if (this.validNames.size < MAX_CACHED_NAMES) this.validNames.add(name);
  }

  /**
   * Reads a regular open tag in one pass and returns the position after it:
   * names already seen, quoted values without references, newlines or "<".
   * Returns -1 for anything else, including a tag that is not complete yet;
   * {@link openTag} then parses it strictly, so results and errors are the
   * same either way. Almost every tag of a sheet takes this path.
   */
  private scanOpenTag(buf: string, pos: number): number {
    const n = buf.length;
    let i = pos + 1;
    while (i < n) {
      const c = buf.charCodeAt(i);
      if (c === 0x3e /* > */ || c === 0x2f /* / */ || isSpace(c)) break;
      i++;
    }
    const name = buf.slice(pos + 1, i);
    if (!this.validNames.has(name)) return -1;
    const attributes: XmlAttribute[] = [];
    for (;;) {
      while (i < n && isSpace(buf.charCodeAt(i))) i++;
      if (i >= n) return -1;
      const c = buf.charCodeAt(i);
      if (c === 0x3e /* > */)
        return this.emitOpen(name, attributes, false, pos, i);
      if (c === 0x2f /* / */)
        return buf.charCodeAt(i + 1) === 0x3e
          ? this.emitOpen(name, attributes, true, pos, i + 1)
          : -1;
      const eq = buf.indexOf('=', i);
      if (eq === -1) return -1;
      const attrName = buf.slice(i, eq);
      // Known names have no spaces, quotes or ">", so this also stops a
      // search that ran past the tag.
      if (!this.validNames.has(attrName)) return -1;
      const quote = buf.charCodeAt(eq + 1);
      if (quote !== 0x22 /* " */ && quote !== 0x27 /* ' */) return -1;
      const close = buf.indexOf(quote === 0x22 ? '"' : "'", eq + 2);
      if (close === -1) return -1;
      // A set tells a duplicate among very many; only openTag() makes one.
      if (attributes.length === MANY_ATTRIBUTES) return -1;
      for (const a of attributes) if (a.name === attrName) return -1;
      const value = buf.slice(eq + 2, close);
      if (!isPlainValue(value)) return -1;
      attributes.push({ name: attrName, value });
      i = close + 1;
      if (i < n) {
        const after = buf.charCodeAt(i);
        if (after !== 0x3e && after !== 0x2f && !isSpace(after)) return -1;
      }
    }
  }

  /** Reports an open tag that ends with the `>` at `end`; returns the position after it. */
  private emitOpen(
    name: string,
    attributes: XmlAttribute[],
    selfClosing: boolean,
    tagPos: number,
    end: number,
  ): number {
    if (this.stack.length === 0) {
      if (this.seenRoot)
        throw new XmlError('multiple root elements', this.consumed + tagPos);
      this.seenRoot = true;
    }
    if (this.stack.length >= MAX_DEPTH)
      throw new XmlError(
        `elements nested more than ${MAX_DEPTH} deep`,
        this.consumed + tagPos,
      );
    this.declare(attributes, selfClosing, tagPos);
    const span = {
      start: this.consumed + tagPos,
      end: this.consumed + end + 1,
    };
    this.handler.openTag?.(name, attributes, selfClosing, span);
    if (selfClosing) {
      this.handler.closeTag?.(name, span);
    } else {
      this.stack.push(name);
    }
    return end + 1;
  }

  /** Notes the namespaces this tag declares, and that they are not too many. */
  private declare(
    attributes: readonly XmlAttribute[],
    selfClosing: boolean,
    tagPos: number,
  ): void {
    // Made only for a tag that declares one: this runs for every tag.
    let names: string[] | undefined;
    let added = 0;
    for (const { name } of attributes) {
      if (!name.startsWith('xmlns')) continue;
      if (name.length !== 5 && name[5] !== ':') continue;
      (names ??= []).push(name);
      if (!this.inEffect.has(name)) added++;
    }
    if (names === undefined) return;
    if (this.inEffect.size + added > MAX_NAMESPACES)
      throw new XmlError(
        `more than ${MAX_NAMESPACES} namespace declarations in effect`,
        this.consumed + tagPos,
      );
    if (selfClosing) return;
    for (const name of names)
      this.inEffect.set(name, (this.inEffect.get(name) ?? 0) + 1);
    this.declaring.push({ depth: this.stack.length, names });
  }

  private openTag(
    buf: string,
    start: number,
    end: number,
    tagPos: number,
  ): void {
    let stop = end;
    const selfClosing = buf[end - 1] === '/';
    if (selfClosing) stop = end - 1;

    let i = start;
    while (i < stop && !isSpace(buf.charCodeAt(i))) i++;
    const name = buf.slice(start, i);
    this.checkName(name, 'element', tagPos);
    // Reported before attribute errors; emitOpen() records the root.
    if (this.stack.length === 0 && this.seenRoot)
      throw new XmlError('multiple root elements', this.consumed + tagPos);

    const attributes: XmlAttribute[] = [];
    let names: Set<string> | undefined;
    while (i < stop) {
      while (i < stop && isSpace(buf.charCodeAt(i))) i++;
      if (i >= stop) break;
      const eq = buf.indexOf('=', i);
      if (eq === -1 || eq >= stop) {
        throw new XmlError(
          `attribute without value in <${name}>`,
          this.consumed + i,
        );
      }
      const attrName = buf.slice(i, eq).trim();
      this.checkName(attrName, 'attribute', i);
      let q = eq + 1;
      while (q < stop && isSpace(buf.charCodeAt(q))) q++;
      const quote = buf[q];
      if (quote !== '"' && quote !== "'") {
        throw new XmlError(
          `unquoted value for attribute "${attrName}"`,
          this.consumed + q,
        );
      }
      // findTagEnd() paired this quote inside the tag: names cannot contain
      // quotes, so the closing quote is always found before `stop`.
      const close = buf.indexOf(quote, q + 1);
      // Elements have few attributes: a scan beats building a set per tag.
      if (attributes.length === MANY_ATTRIBUTES)
        names = new Set(attributes.map((a) => a.name));
      if (
        names
          ? names.has(attrName)
          : attributes.some((a) => a.name === attrName)
      )
        throw new XmlError(
          `duplicate attribute "${attrName}"`,
          this.consumed + i,
        );
      names?.add(attrName);
      const raw = buf.slice(q + 1, close);
      attributes.push({
        name: attrName,
        value: decodeAttribute(raw, this.consumed + q, attrName),
      });
      i = close + 1;
      if (i < stop && !isSpace(buf.charCodeAt(i))) {
        throw new XmlError(
          `missing whitespace after attribute "${attrName}"`,
          this.consumed + i,
        );
      }
    }

    this.emitOpen(name, attributes, selfClosing, tagPos, end);
  }

  private closeTag(name: string, tagPos: number, tagEnd: number): void {
    const open = this.stack.pop();
    if (open !== name) {
      throw new XmlError(
        open === undefined
          ? `unexpected </${name}>`
          : `</${name}> does not match <${open}>`,
        this.consumed + tagPos,
      );
    }
    const last = this.declaring[this.declaring.length - 1];
    if (last?.depth === this.stack.length) {
      for (const each of last.names) {
        const left = this.inEffect.get(each)! - 1;
        if (left > 0) this.inEffect.set(each, left);
        else this.inEffect.delete(each);
      }
      this.declaring.pop();
    }
    this.handler.closeTag?.(name, {
      start: this.consumed + tagPos,
      end: this.consumed + tagEnd,
    });
  }

  private emitText(raw: string, pos: number): void {
    if (this.stack.length === 0) {
      if (raw.trim())
        throw new XmlError(
          'text outside the root element',
          this.consumed + pos,
        );
      return;
    }
    this.handler.text?.(
      decodeEntities(normalizeNewlines(raw), false, this.consumed + pos),
    );
  }

  private requireOpenElement(what: string, pos: number): void {
    if (this.stack.length === 0)
      throw new XmlError(
        `${what} outside the root element`,
        this.consumed + pos,
      );
  }
}

/**
 * Finds the `>` that ends a tag, skipping quoted attribute values. `quote`
 * is that of the value `from` is inside, or 0; without an end (-1) the
 * answer says the same of where the text stops.
 */
function findTagEnd(
  buf: string,
  from: number,
  quote = 0,
): { at: number; quote: number } {
  for (let i = from; i < buf.length; i++) {
    const ch = buf.charCodeAt(i);
    if (quote !== 0) {
      if (ch === quote) quote = 0;
    } else if (ch === 0x22 /* " */ || ch === 0x27 /* ' */) {
      quote = ch;
    } else if (ch === 0x3e /* > */) {
      return { at: i, quote };
    }
  }
  return { at: -1, quote };
}

/** A value that needs no decoding: no references, no whitespace to normalize, no `<`. */
function isPlainValue(raw: string): boolean {
  for (let i = 0; i < raw.length; i++) {
    const c = raw.charCodeAt(i);
    if (c === 0x26 || c === 0x3c || c === 0x09 || c === 0x0a || c === 0x0d)
      return false;
  }
  return true;
}

/**
 * An attribute value: `<` is refused, whitespace normalized and references
 * decoded. Most values (`A1`, `1`, `s`) have none of these, so one scan
 * decides, and the common case returns the slice as is.
 */
function decodeAttribute(raw: string, offset: number, name: string): string {
  for (let i = 0; i < raw.length; i++) {
    const c = raw.charCodeAt(i);
    if (c === 0x3c /* < */)
      throw new XmlError(`"<" in attribute "${name}"`, offset);
    if (c === 0x26 /* & */ || c === 0x09 || c === 0x0a || c === 0x0d)
      return decodeEntities(raw, true, offset, name);
  }
  return raw;
}

function decodeEntities(
  raw: string,
  attribute: boolean,
  offset: number,
  name?: string,
): string {
  let text = raw;
  if (attribute) {
    if (text.includes('<'))
      throw new XmlError(`"<" in attribute "${name}"`, offset);
    text = text.replace(/[\t\n\r]/g, ' ');
  }
  if (!text.includes('&')) return text;
  return text.replace(/&([^;&]*);?/g, (match, ref: string) => {
    if (!match.endsWith(';'))
      throw new XmlError(`unterminated reference "${match}"`, offset);
    if (ref.startsWith('#')) {
      const code =
        ref[1] === 'x'
          ? parseInt(ref.slice(2), 16)
          : parseInt(ref.slice(1), 10);
      if (
        !Number.isInteger(code) ||
        !isXmlChar(code) ||
        !/^#(x[0-9a-fA-F]+|[0-9]+)$/.test(ref)
      ) {
        throw new XmlError(`invalid character reference "${match}"`, offset);
      }
      return String.fromCodePoint(code);
    }
    const value = PREDEFINED_ENTITIES.get(ref);
    if (value === undefined)
      throw new XmlError(`undefined entity "${match}"`, offset);
    return value;
  });
}

function normalizeNewlines(text: string): string {
  return text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text;
}

function isSpace(code: number): boolean {
  return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d;
}

function isName(name: string): boolean {
  return name.length > 0 && !/[\s"'<>=/&]/.test(name) && !/^[-.0-9]/.test(name);
}

function isXmlChar(code: number): boolean {
  return (
    code === 0x9 ||
    code === 0xa ||
    code === 0xd ||
    (code >= 0x20 && code <= 0xd7ff) ||
    (code >= 0xe000 && code <= 0xfffd) ||
    (code >= 0x10000 && code <= 0x10ffff)
  );
}
