import type { Spelling } from './namespace';

import { escapeText } from '../xml';
import {
  attributeList,
  childrenOf,
  editStartTag,
  element,
  is,
  rootOf,
  textOf,
} from './fragment';
import { outline } from './outline';
import { Scope } from './scope';
import { opened } from './tag';

/**
 * Print settings: the attribute-only elements `<printOptions>`,
 * `<pageMargins>` and `<pageSetup>`, and `<headerFooter>`. Each edit changes
 * only the attributes and texts xcelljs models; the rest (the printer
 * settings `r:id`, DPI, extension attributes, unknown children) stays as
 * written.
 */

/** Attribute values to set, or `undefined` to remove. */
export type AttributeChanges = ReadonlyMap<string, string | undefined>;

/** The attributes of an element (the root of `markup`), by name. */
export function readAttributes(
  markup: string | undefined,
): ReadonlyMap<string, string> {
  if (!markup) return new Map();
  return new Map(outline(markup, 0).attributes.map((a) => [a.name, a.value]));
}

/**
 * The element `local` with its attributes changed. A missing element is
 * created, with `defaults` (required attributes) filled in under the
 * changes; one left with no attributes and no children is removed (`''`).
 */
export function writeAttributes(
  markup: string | undefined,
  ns: Spelling,
  local: string,
  changes: AttributeChanges,
  defaults: AttributeChanges = new Map(),
): string {
  if (!markup) {
    const values = new Map(defaults);
    for (const [name, value] of changes) values.set(name, value);
    const attributes = attributeList(values);
    return attributes ? element(Scope.of(ns), local, attributes) : '';
  }
  const root = outline(markup, 0);
  const tag = editStartTag(
    markup.slice(root.open.start, root.open.end),
    changes,
  );
  if (root.open === root.close && !hasAttributes(tag)) return '';
  return tag + markup.slice(root.open.end);
}

/** `<headerFooter>` texts, in schema order (CT_HeaderFooter). */
export const HEADER_FOOTER_TEXTS = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
] as const;
export type HeaderFooterText = (typeof HEADER_FOOTER_TEXTS)[number];

/** The texts of `<headerFooter>` (the first of each kind). */
export function readHeaderFooterTexts(
  markup: string | undefined,
  ns: Spelling,
): Map<HeaderFooterText, string> {
  const texts = new Map<HeaderFooterText, string>();
  if (!markup) return texts;
  for (const child of childrenOf(rootOf(markup, 1, ns)))
    for (const local of HEADER_FOOTER_TEXTS)
      if (is(child, local) && !texts.has(local))
        texts.set(local, textOf(markup, child.node));
  return texts;
}

/**
 * `<headerFooter>` with attributes and texts changed (a text of `undefined`
 * is removed). Texts are written in schema order, with the bindings in
 * effect inside the element; other children stay after them. An element
 * left with nothing is removed.
 */
export function writeHeaderFooter(
  markup: string | undefined,
  ns: Spelling,
  attributes: AttributeChanges,
  texts: ReadonlyMap<HeaderFooterText, string | undefined>,
): string {
  if (markup && attributes.size === 0 && texts.size === 0) return markup;
  const root = markup ? rootOf(markup, 1, ns) : undefined;
  const children = root ? childrenOf(root) : [];
  const body = (scope: Scope) => {
    let xml = '';
    for (const local of HEADER_FOOTER_TEXTS) {
      if (texts.has(local)) {
        const text = texts.get(local);
        if (text !== undefined)
          xml += element(scope, local, '', () => escapeText(text));
        continue;
      }
      // An unchanged text keeps its markup.
      const node = children.find((c) => is(c, local))?.node;
      if (node) xml += markup!.slice(node.open.start, node.close.end);
    }
    for (const child of children)
      if (!HEADER_FOOTER_TEXTS.some((local) => is(child, local)))
        xml += markup!.slice(child.node.open.start, child.node.close.end);
    return xml;
  };
  if (!root) {
    const list = attributeList(attributes);
    const content = body(Scope.of(ns));
    if (!list && !content) return '';
    return element(Scope.of(ns), 'headerFooter', list, () => content);
  }
  const { node, scope } = root;
  const tag = opened(
    editStartTag(markup!.slice(node.open.start, node.open.end), attributes),
  );
  const content = body(scope);
  if (content) return `${tag}${content}</${node.name}>`;
  return hasAttributes(tag) ? tag.replace(/>$/, '/>') : '';
}

/** Whether a start tag has any attribute (namespace declarations included). */
function hasAttributes(tag: string): boolean {
  return /^<[^\s/>]+\s+[^\s/>]/.test(tag);
}
