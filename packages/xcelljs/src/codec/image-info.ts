import { WriteError } from '../util/errors';

/** An image format xcelljs can add. */
export type ImageType = 'png' | 'jpeg' | 'gif' | 'bmp';

export interface ImageInfo {
  readonly type: ImageType;
  /** Pixels, from the file's header. */
  readonly width: number;
  readonly height: number;
}

/** The part-name extension and content type of each format. */
export const IMAGE_FORMATS: Readonly<
  Record<ImageType, { extension: string; contentType: string }>
> = {
  png: { extension: 'png', contentType: 'image/png' },
  jpeg: { extension: 'jpeg', contentType: 'image/jpeg' },
  gif: { extension: 'gif', contentType: 'image/gif' },
  bmp: { extension: 'bmp', contentType: 'image/bmp' },
};

/** The SVG part an image's vector twin is written to. */
export const SVG_FORMAT = { extension: 'svg', contentType: 'image/svg+xml' };

/**
 * The text of an XML document. The encoding comes from the byte-order mark,
 * which XML requires of UTF-16 documents (XML 1.0 §4.3.3); anything else is
 * read as UTF-8, which still gives the ASCII prolog and tags of a document
 * that declares a single-byte encoding. TextDecoder drops the mark itself.
 */
function xmlText(data: Uint8Array): string {
  const utf16 =
    data[0] === 0xff && data[1] === 0xfe
      ? 'utf-16le'
      : data[0] === 0xfe && data[1] === 0xff
        ? 'utf-16be'
        : undefined;
  return new TextDecoder(utf16 ?? 'utf-8').decode(data);
}

/** Whitespace, comments and processing instructions, which may come either side of the root. */
const MISC = /\s+|<!--[\s\S]*?-->|<\?[\s\S]*?\?>/y;

/** Past the misc at `i`. An unterminated comment stops the scan, so it is refused. */
function skipMisc(text: string, i: number): number {
  MISC.lastIndex = i;
  while (MISC.exec(text)) i = MISC.lastIndex;
  return i;
}

/** Past everything a root element may follow: misc and one doctype. */
function skipProlog(text: string): number {
  const i = skipMisc(text, 0);
  if (!text.startsWith('<!DOCTYPE', i)) return i;
  // The internal subset holds its own `>`, and entity values quoted text
  // with `>` or `]` in it, so the quotes and the brackets are counted.
  let depth = 0;
  for (let j = i + '<!DOCTYPE'.length; j < text.length; j++) {
    const c = text[j]!;
    if (text.startsWith('<!--', j)) {
      // A comment in the subset may hold a quote, a bracket or a `>`.
      const end = text.indexOf('-->', j + 4);
      if (end < 0) return text.length;
      j = end + 2;
    } else if (c === '"' || c === "'") {
      const quoted = text.indexOf(c, j + 1);
      if (quoted < 0) return text.length;
      j = quoted;
    } else if (c === '[') depth++;
    else if (c === ']') depth--;
    else if (c === '>' && depth <= 0) return skipMisc(text, j + 1);
  }
  return text.length;
}

/** What an element's namespace must be for the document to be an SVG. */
const NS_SVG = 'http://www.w3.org/2000/svg';

interface StartTag {
  /** As written, prefix and all. */
  readonly name: string;
  /** The attributes, as written. */
  readonly attributes: string;
  /** Whether the tag stands alone (`<g/>`). */
  readonly empty: boolean;
  /** Just past the `>`. */
  readonly end: number;
}

/** The start tag at `i`, or undefined if there is none that ends. */
function startTag(text: string, i: number): StartTag | undefined {
  const name = /<([^\s/>!?]+)/y;
  name.lastIndex = i;
  const match = name.exec(text);
  if (!match) return undefined;
  // Quoted values are taken whole, so a `>` inside one does not end the tag.
  for (let j = name.lastIndex; j < text.length; j++) {
    const c = text[j]!;
    if (c === '"' || c === "'") {
      const quoted = text.indexOf(c, j + 1);
      if (quoted < 0) return undefined;
      j = quoted;
    } else if (c === '>') {
      const empty = text[j - 1] === '/';
      return {
        name: match[1]!,
        attributes: text.slice(name.lastIndex, empty ? j - 1 : j),
        empty,
        end: j + 1,
      };
    }
  }
  return undefined;
}

/** The five entities every parser knows, which never name a namespace. */
const PREDEFINED = new Map([
  ['lt', '<'],
  ['gt', '>'],
  ['amp', '&'],
  ['quot', '"'],
  ['apos', "'"],
]);

/**
 * An attribute value with the references a parser resolves on its own put
 * back: character references and the five predefined entities. A reference to
 * a code point that is no character at all gives undefined — a parser refuses
 * the document, and leaving it out would splice the value back together
 * (`sv&#x110000;g` would read as `svg`).
 */
function resolveReferences(value: string): string | undefined {
  let refused = false;
  const text = value.replace(
    // XML is case-sensitive: `&#X67;` and `&AMP;` are not references.
    /&#(\d+);|&#x([0-9a-fA-F]+);|&(lt|gt|amp|quot|apos);/g,
    (_, decimal?: string, hex?: string, named?: string) => {
      if (named !== undefined) return PREDEFINED.get(named)!;
      const code = Number.parseInt(
        decimal ?? hex!,
        hex === undefined ? 10 : 16,
      );
      // Outside Unicode, or a surrogate, which XML names no character.
      if (code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) {
        refused = true;
        return '';
      }
      return String.fromCodePoint(code);
    },
  );
  return refused ? undefined : text;
}

/** Whether the whole value is one general entity reference (`&ns_svg;`). */
function isEntityReference(value: string): boolean {
  const match = /^&([A-Za-z_][\w.-]*);$/.exec(value);
  return match !== null && !PREDEFINED.has(match[1]!);
}

/**
 * Whether the tag's own namespace is the SVG one. The root of an SVG binds it
 * itself, there being no element around it to inherit from. References a
 * parser would resolve are resolved first; a value that is nothing but one
 * entity reference of the document's own is taken on trust, since the doctype
 * that declares it is not read here and that is how Illustrator writes it.
 */
function isSvgElement(tag: StartTag): boolean {
  const colon = tag.name.indexOf(':');
  if (tag.name.slice(colon + 1) !== 'svg') return false;
  const wanted = colon < 0 ? 'xmlns' : `xmlns:${tag.name.slice(0, colon)}`;
  const attribute = /\s+([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/y;
  attribute.lastIndex = 0;
  for (
    let match = attribute.exec(tag.attributes);
    match;
    match = attribute.exec(tag.attributes)
  ) {
    if (match[1] !== wanted) continue;
    const value = match[2] ?? match[3]!;
    return resolveReferences(value) === NS_SVG || isEntityReference(value);
  }
  return false;
}

/**
 * Past the content of an element whose start tag ended at `i`, to just past
 * its end tag, or -1 if the element never closes or a tag does not match.
 * Only the markup is walked: text, which may hold entity references this
 * cannot resolve, is skipped between tags.
 */
function skipElement(text: string, i: number, name: string): number {
  const open = [name];
  const close = /<\/([^\s/>]+)\s*>/y;
  while (open.length > 0) {
    const at = text.indexOf('<', i);
    if (at < 0) return -1;
    i = at;
    const skip = (opening: string, closing: string) => {
      const end = text.indexOf(closing, i + opening.length);
      return end < 0 ? -1 : end + closing.length;
    };
    if (text.startsWith('<!--', i)) i = skip('<!--', '-->');
    else if (text.startsWith('<![CDATA[', i)) i = skip('<![CDATA[', ']]>');
    else if (text.startsWith('<?', i)) i = skip('<?', '?>');
    else if (text.startsWith('</', i)) {
      close.lastIndex = i;
      const match = close.exec(text);
      if (!match || match[1] !== open.pop()) return -1;
      i = close.lastIndex;
    } else {
      const tag = startTag(text, i);
      if (!tag) return -1;
      if (!tag.empty) open.push(tag.name);
      i = tag.end;
    }
    if (i < 0) return -1;
  }
  return i;
}

/**
 * Whether the bytes are an SVG: an XML document whose root element is `<svg>`
 * in the SVG namespace, under any prefix. The prolog (a mark, a declaration,
 * a doctype with its internal subset, comments) is walked rather than
 * searched, and the root is walked to its end tag, so a document that merely
 * holds an `<svg>` somewhere is refused. Only the markup is checked: the
 * entities an SVG may declare in its doctype are not resolved, which is why
 * the parser used for OOXML parts — which refuses a doctype outright — is no
 * use here.
 */
export function looksLikeSvg(data: Uint8Array): boolean {
  const text = xmlText(data);
  const root = startTag(text, skipProlog(text));
  if (!root || !isSvgElement(root)) return false;
  const end = root.empty ? root.end : skipElement(text, root.end, root.name);
  return end >= 0 && skipMisc(text, end) === text.length;
}

/**
 * The format and pixel size of an image, read from its header. Throws for
 * a format Excel shows that xcelljs does not add, or for data too short to
 * hold the size: guessing would write a picture of the wrong shape.
 */
export function imageInfo(data: Uint8Array): ImageInfo {
  const at = (i: number) => data[i] ?? -1;
  const u16be = (i: number) => (at(i) << 8) | at(i + 1);
  const u16le = (i: number) => at(i) | (at(i + 1) << 8);
  const u32be = (i: number) => (u16be(i) * 0x10000 + u16be(i + 2)) >>> 0;
  const i32le = (i: number) => u16le(i) | (u16le(i + 2) << 16);
  const need = (length: number, format: string) => {
    if (data.length < length)
      throw new WriteError(`the ${format} image is truncated`);
  };
  // PNG: the signature, then the IHDR chunk with width and height.
  if (at(0) === 0x89 && at(1) === 0x50 && at(2) === 0x4e && at(3) === 0x47) {
    need(24, 'PNG');
    return checked('png', u32be(16), u32be(20));
  }
  // GIF: the logical screen size.
  if (at(0) === 0x47 && at(1) === 0x49 && at(2) === 0x46 && at(3) === 0x38) {
    need(10, 'GIF');
    return checked('gif', u16le(6), u16le(8));
  }
  // BMP: the size field of the header that follows the file header tells
  // its kind. BITMAPCOREHEADER (12 bytes) has 16-bit sizes; BITMAPINFOHEADER
  // (40) and later ones 32-bit, where a negative height means top-down.
  if (at(0) === 0x42 && at(1) === 0x4d) {
    need(18, 'BMP');
    const header = i32le(14);
    if (header === 12) {
      need(22, 'BMP');
      return checked('bmp', u16le(18), u16le(20));
    }
    if (header >= 40) {
      need(26, 'BMP');
      return checked('bmp', Math.abs(i32le(18)), Math.abs(i32le(22)));
    }
    throw new WriteError(
      `unsupported BMP header (${header} bytes): give a Windows bitmap`,
    );
  }
  // JPEG: segments up to a start-of-frame marker, which holds the size.
  if (at(0) === 0xff && at(1) === 0xd8) {
    let i = 2;
    while (i + 4 <= data.length) {
      if (at(i) !== 0xff) break;
      const marker = at(i + 1);
      if (marker === 0xff) {
        i++; // fill byte
        continue;
      }
      // Markers without a length: TEM and RSTn.
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        i += 2;
        continue;
      }
      if (marker === 0xda || marker === 0xd9) break; // SOS, EOI: no frame header
      const isFrame =
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc;
      if (isFrame) {
        need(i + 9, 'JPEG');
        return checked('jpeg', u16be(i + 7), u16be(i + 5));
      }
      i += 2 + u16be(i + 2);
    }
    throw new WriteError('the JPEG image has no frame header');
  }
  throw new WriteError(
    'unsupported image format: give PNG, JPEG, GIF or BMP data',
  );
}

function checked(type: ImageType, width: number, height: number): ImageInfo {
  if (width <= 0 || height <= 0)
    throw new WriteError(`the ${type.toUpperCase()} image has no size`);
  return { type, width, height };
}
