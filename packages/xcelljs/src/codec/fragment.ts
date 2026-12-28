import type { Spelling } from './namespace';
import type { OutlineNode } from './outline';

import { SaxParser, escapeAttribute, parseXml } from '../xml';
import { outline } from './outline';
import { Scope } from './scope';
import { editTag, opened } from './tag';

/**
 * Helpers for editing the markup of one top-level worksheet element in
 * place: elements are found by namespace (not prefix), new elements are
 * written with the bindings in effect where they go, and start tags keep
 * the attributes xcelljs does not model.
 */

/** An element of a fragment with the namespace bindings in effect at it. */
export interface Located {
  readonly node: OutlineNode;
  readonly scope: Scope;
}

/** The fragment's root element, outlined `depth` levels down. */
export function rootOf(markup: string, depth: number, ns: Spelling): Located {
  const node = outline(markup, depth);
  return { node, scope: Scope.of(ns).enter(node.attributes) };
}

export function childrenOf(parent: Located): Located[] {
  return parent.node.children.map((node) => ({
    node,
    scope: parent.scope.enter(node.attributes),
  }));
}

/** Whether the element is the SpreadsheetML element `local` (by namespace, not prefix). */
export function is(element: Located, local: string): boolean {
  return element.scope.local(element.node.name) === local;
}

export function firstChild(
  parent: Located,
  local: string,
): Located | undefined {
  return childrenOf(parent).find((c) => is(c, local));
}

/**
 * A new SpreadsheetML element written where `scope` is in effect, with
 * `attributes` (each with its leading space) and optional children.
 */
export function element(
  scope: Scope,
  local: string,
  attributes: string,
  children?: (inner: Scope) => string,
): string {
  const { open, name, inner } = scope.element(local);
  return children
    ? `<${open}${attributes}>${children(inner)}</${name}>`
    : `<${open}${attributes}/>`;
}

/** ` name="value"` for each defined value, escaped. */
export function attributeList(
  values: Iterable<readonly [string, string | undefined]>,
): string {
  let xml = '';
  for (const [name, value] of values)
    if (value !== undefined) xml += ` ${name}="${escapeAttribute(value)}"`;
  return xml;
}

/**
 * A start tag with each attribute set, or removed for `undefined`; other
 * attributes stay as written.
 */
export const editStartTag = editTag;

/**
 * Inserts markup as the first (`atStart`) or last children of `node`, which
 * is the whole of `markup`; a self-closing node is opened up.
 */
export function insertChildren(
  markup: string,
  node: OutlineNode,
  xml: string,
  atStart = false,
): string {
  if (!xml) return markup;
  if (node.open === node.close) {
    // Self-closing: `node` is the whole markup.
    const name = markup.slice(1).split(/[\s/>]/)[0]!;
    return `${opened(markup)}${xml}</${name}>`;
  }
  const at = atStart ? node.open.end : node.close.start;
  return markup.slice(0, at) + xml + markup.slice(at);
}

/** The decoded text content of an element of `markup`. */
export function textOf(markup: string, node: OutlineNode): string {
  if (node.open === node.close) return '';
  let text = '';
  for (const child of parseXml(markup.slice(node.open.start, node.close.end))
    .children)
    if (typeof child === 'string') text += child;
  return text;
}

/**
 * The comments written inside an element, split by the side of the
 * value they are on: the ones before any text come back in `before` and
 * the rest in `after`, so an element whose value is rewritten can be
 * written back with every comment on the side it was written on.
 */
export function commentsIn(body: string): { before: string; after: string } {
  if (!body.includes('<!--')) return { before: '', after: '' };
  let before = '';
  let after = '';
  // Text before a comment puts it after the value. The parser says
  // which `<!--` opens one: `<!--` inside CDATA is text of its own.
  let text = false;
  const seen = (value: string) => {
    if (value.trim() !== '') text = true;
  };
  const parser = new SaxParser({
    openTag: () => {},
    closeTag: () => {},
    text: seen,
    cdata: seen,
    comment: (value) => {
      if (text) after += `<!--${value}-->`;
      else before += `<!--${value}-->`;
    },
  });
  // The body alone is no document: a tag of our own stands in for one.
  parser.write(`<body>${body}</body>`);
  parser.end();
  return { before, after };
}
