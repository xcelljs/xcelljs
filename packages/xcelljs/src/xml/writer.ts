import type { XmlAttribute } from './sax';

import { XmlError } from '../util/errors';

export const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/**
 * Characters XML 1.0 cannot carry at all (not even as references), plus lone
 * surrogates, which cannot be encoded as UTF-8. Writing one would produce a
 * file no parser accepts, so it is refused (P3).
 */
const NOT_XML = new RegExp(
  // eslint-disable-next-line no-control-regex -- matching control characters is the point
  '[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uFFFE\\uFFFF]|[\\uD800-\\uDBFF](?![\\uDC00-\\uDFFF])|(?<![\\uD800-\\uDBFF])[\\uDC00-\\uDFFF]',
);

/** Throws if `value` contains a character XML cannot represent. */
export function assertXmlText(value: string): void {
  const match = NOT_XML.exec(value);
  if (match) {
    const code = match[0]
      .charCodeAt(0)
      .toString(16)
      .toUpperCase()
      .padStart(4, '0');
    throw new XmlError(`U+${code} cannot be written to XML`);
  }
}

/** Escapes character data. `>` is escaped so `]]>` can never appear. */
export function escapeText(value: string): string {
  assertXmlText(value);
  return value.replace(/[&<>\r]/g, (ch) => TEXT_ESCAPES[ch]!);
}

/**
 * Escapes an attribute value. Tabs and newlines become character references
 * so that attribute-value normalization does not turn them into spaces.
 */
export function escapeAttribute(value: string): string {
  assertXmlText(value);
  return value.replace(/[&<>"\t\n\r]/g, (ch) => ATTRIBUTE_ESCAPES[ch]!);
}

const TEXT_ESCAPES: Record<string, string> = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '\r': '&#13;',
};
const ATTRIBUTE_ESCAPES: Record<string, string> = {
  ...TEXT_ESCAPES,
  '"': '&quot;',
  '\t': '&#9;',
  '\n': '&#10;',
};

type Attributes =
  | readonly XmlAttribute[]
  | Readonly<Record<string, string | number | boolean | undefined>>;

/**
 * Minimal streaming-friendly XML writer. Attributes are written in the order
 * given; `undefined` values are skipped.
 */
export class XmlWriter {
  private readonly parts: string[] = [];
  private readonly stack: string[] = [];
  private pendingOpen = false;

  declaration(): this {
    this.parts.push(XML_DECLARATION);
    return this;
  }

  open(name: string, attributes?: Attributes): this {
    this.flushOpen();
    this.parts.push(`<${name}${formatAttributes(attributes)}`);
    this.stack.push(name);
    this.pendingOpen = true;
    return this;
  }

  /** Writes `<name .../>`. */
  leaf(name: string, attributes?: Attributes): this {
    this.flushOpen();
    this.parts.push(`<${name}${formatAttributes(attributes)}/>`);
    return this;
  }

  text(value: string): this {
    if (!value) return this;
    this.flushOpen();
    this.parts.push(escapeText(value));
    return this;
  }

  /** Writes pre-serialized markup as-is. The caller guarantees it is well-formed. */
  raw(markup: string): this {
    this.flushOpen();
    this.parts.push(markup);
    return this;
  }

  close(): this {
    const name = this.stack.pop();
    if (name === undefined)
      throw new Error('XmlWriter.close() without an open element');
    if (this.pendingOpen) {
      this.parts.push('/>');
      this.pendingOpen = false;
    } else {
      this.parts.push(`</${name}>`);
    }
    return this;
  }

  toString(): string {
    if (this.stack.length > 0)
      throw new Error(`XmlWriter has unclosed element <${this.stack.at(-1)}>`);
    return this.parts.join('');
  }

  private flushOpen(): void {
    if (this.pendingOpen) {
      this.parts.push('>');
      this.pendingOpen = false;
    }
  }
}

function formatAttributes(attributes: Attributes | undefined): string {
  if (!attributes) return '';
  const entries: [string, unknown][] = Array.isArray(attributes)
    ? (attributes as readonly XmlAttribute[]).map((a) => [a.name, a.value])
    : Object.entries(attributes);
  let out = '';
  for (const [name, value] of entries) {
    if (value === undefined) continue;
    out += ` ${name}="${escapeAttribute(String(value))}"`;
  }
  return out;
}
