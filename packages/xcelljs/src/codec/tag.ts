import type { Edit } from '../xml';
import type { OutlineNode } from './outline';

import { escapeAttribute } from '../xml';

/**
 * Edits the attributes of one start tag's markup in place. Attributes are
 * found by scanning the tag (names, `=`, quoted values), never by searching
 * its text, so a value that happens to contain `name="…"` or `>` is left
 * alone.
 */

interface AttributeSpan {
  readonly name: string;
  /** From the whitespace before the name… */
  readonly start: number;
  /** …to just after the closing quote. */
  readonly end: number;
  /** The quoted value, quotes included. */
  readonly valueStart: number;
}

/** The attributes of a start tag (`<a x="1" y='2'/>`), and where its name ends. */
function scan(tag: string): { spans: AttributeSpan[]; nameEnd: number } {
  const nameEnd = /^<[^\s/>]*/.exec(tag)![0].length;
  const spans: AttributeSpan[] = [];
  // One attribute at a time from where the last one ended: a value is
  // consumed whole, so nothing inside it is taken for an attribute.
  const attribute = /(\s*)([^\s=/>]+)\s*=\s*("[^"]*"|'[^']*')/y;
  attribute.lastIndex = nameEnd;
  for (let match = attribute.exec(tag); match; match = attribute.exec(tag)) {
    const end = attribute.lastIndex;
    spans.push({
      name: match[2]!,
      start: match.index,
      end,
      valueStart: end - match[3]!.length,
    });
  }
  return { spans, nameEnd };
}

/** The names of a start tag's attributes. */
export function attributeNames(tag: string): Set<string> {
  return new Set(scan(tag).spans.map((one) => one.name));
}

/**
 * A self-closing tag as the start tag of an element with something in it;
 * any other tag as it is. Not `/\s*\/>$/`: that starts over at every
 * space of a run, and a file may hold a very long one.
 */
export function opened(tag: string): string {
  return tag.endsWith('/>') ? `${tag.slice(0, -2).trimEnd()}>` : tag;
}

/**
 * The start tag with each attribute set (replacing its value, or added
 * after the last attribute) or removed for `undefined`; other attributes
 * stay as written.
 */
export function editTag(
  tag: string,
  values: Iterable<readonly [string, string | undefined]>,
): string {
  for (const [name, value] of values) {
    const { spans, nameEnd } = scan(tag);
    const span = spans.find((s) => s.name === name);
    if (value === undefined) {
      if (span) tag = tag.slice(0, span.start) + tag.slice(span.end);
    } else if (span) {
      tag = `${tag.slice(0, span.valueStart)}"${escapeAttribute(value)}"${tag.slice(span.end)}`;
    } else {
      const at = spans.length > 0 ? spans[spans.length - 1]!.end : nameEnd;
      tag = `${tag.slice(0, at)} ${name}="${escapeAttribute(value)}"${tag.slice(at)}`;
    }
  }
  return tag;
}

/** Where the start tag at the beginning of `markup` ends (after its `>`). */
export function startTagEnd(markup: string): number {
  const { spans, nameEnd } = scan(markup);
  const from = spans.length > 0 ? spans[spans.length - 1]!.end : nameEnd;
  return markup.indexOf('>', from) + 1;
}

/** The edit setting attributes on an element's start tag. */
export function tagEdit(
  text: string,
  node: OutlineNode,
  values: readonly (readonly [string, string])[],
): Edit {
  return {
    start: node.open.start,
    end: node.open.end,
    text: editTag(text.slice(node.open.start, node.open.end), values),
  };
}
