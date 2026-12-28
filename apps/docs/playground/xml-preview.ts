import type { XmlAttribute } from './core';

import { SaxParser } from './core';
import { h } from './dom';

const MAX_SOURCE_CHARS = 200_000;
const MAX_LINES = 3_000;

class LinesFull extends Error {}

/**
 * Indents XML for display using the core's own SAX parser. Elements that hold
 * only text stay on one line (`<v>42</v>`). Output is built from DOM nodes, so
 * workbook content is never interpreted as HTML.
 */
export function renderXml(text: string): { node: Node; truncated: boolean } {
  const pre = h('pre');
  let lines = 0;
  let depth = 0;
  /** An open tag not yet written, waiting to see whether it holds only text. */
  let pending:
    { name: string; attributes: readonly XmlAttribute[] } | undefined;
  let pendingText = '';

  const line = (...parts: Node[]) => {
    if (lines >= MAX_LINES) throw new LinesFull();
    lines++;
    pre.append('  '.repeat(depth), ...parts, '\n');
  };
  const tag = (value: string) => h('span', { class: 'xml-tag' }, value);
  const openTag = (
    name: string,
    attributes: readonly XmlAttribute[],
    end: string,
  ): Node[] =>
    [
      tag(`<${name}`),
      ...attributes.flatMap((a) => [
        ' ',
        h('span', { class: 'xml-attr' }, a.name),
        `="${a.value}"`,
      ]),
      tag(end),
    ].map((part) =>
      typeof part === 'string' ? document.createTextNode(part) : part,
    );

  const flushPending = () => {
    if (!pending) return;
    line(...openTag(pending.name, pending.attributes, '>'));
    depth++;
    pending = undefined;
    if (pendingText.trim()) line(document.createTextNode(pendingText.trim()));
    pendingText = '';
  };

  const parser = new SaxParser({
    processingInstruction(target, data) {
      line(tag(`<?${target} ${data}?>`));
    },
    comment(value) {
      flushPending();
      line(h('span', { class: 'muted' }, `<!--${value}-->`));
    },
    openTag(name, attributes, selfClosing) {
      flushPending();
      if (selfClosing) {
        line(...openTag(name, attributes, '/>'));
        // The parser reports a matching closeTag next; skip it.
        skipClose = true;
      } else {
        pending = { name, attributes };
      }
    },
    closeTag(name) {
      if (skipClose) {
        skipClose = false;
        return;
      }
      if (pending) {
        line(
          ...openTag(pending.name, pending.attributes, '>'),
          document.createTextNode(pendingText),
          tag(`</${name}>`),
        );
        pending = undefined;
        pendingText = '';
        return;
      }
      depth--;
      line(tag(`</${name}>`));
    },
    text(value) {
      if (pending) pendingText += value;
      else if (value.trim()) line(document.createTextNode(value.trim()));
    },
    cdata(value) {
      if (pending) pendingText += value;
      else line(document.createTextNode(`<![CDATA[${value}]]>`));
    },
  });
  let skipClose = false;

  const truncatedSource = text.length > MAX_SOURCE_CHARS;
  try {
    parser.write(truncatedSource ? text.slice(0, MAX_SOURCE_CHARS) : text);
    if (!truncatedSource) parser.end();
    return { node: pre, truncated: truncatedSource };
  } catch (error) {
    if (error instanceof LinesFull) return { node: pre, truncated: true };
    throw error;
  }
}
