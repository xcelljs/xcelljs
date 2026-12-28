import type { TagSpan, XmlAttribute } from '../xml';

import { SpreadsheetError } from '../util/errors';
import { SaxParser } from '../xml';

/** An element located in a document, with its original markup available by span. */
export interface OutlineNode {
  readonly name: string;
  readonly attributes: readonly XmlAttribute[];
  /** The start tag (the whole tag when self-closing). */
  readonly open: TagSpan;
  /** The end tag; equal to `open` when self-closing. */
  readonly close: TagSpan;
  readonly children: OutlineNode[];
}

/**
 * Scans a document down to `depth` levels below the root and records where
 * each element starts and ends. Deeper content is skipped (but still checked
 * for well-formedness); slice `text.slice(node.open.start, node.close.end)` to
 * get a node's markup.
 */
export function outline(text: string, depth: number): OutlineNode {
  const stack: OutlineNode[] = [];
  let root: OutlineNode | undefined;
  const parser = new SaxParser({
    // The parser reports a closeTag for self-closing tags too, so every open pushes.
    openTag(name, attributes, _selfClosing, span) {
      if (stack.length > depth) {
        stack.push(SKIPPED);
        return;
      }
      const node: OutlineNode = {
        name,
        attributes,
        open: span,
        close: span,
        children: [],
      };
      // A SKIPPED parent cannot occur here: below one, every tag is skipped above.
      const parent = stack[stack.length - 1];
      if (parent) parent.children.push(node);
      else root = node;
      stack.push(node);
    },
    closeTag(_name, span) {
      // The parser only reports balanced tags, so there is always a node to pop.
      // For a self-closing tag `span` is the `open` span, which `close` already is.
      const node = stack.pop()!;
      if (node !== SKIPPED) (node as { close: TagSpan }).close = span;
    },
  });
  parser.write(text);
  parser.end();
  if (!root) throw new SpreadsheetError('empty document');
  return root;
}

const SKIPPED: OutlineNode = {
  name: '',
  attributes: [],
  open: { start: 0, end: 0 },
  close: { start: 0, end: 0 },
  children: [],
};

export function markup(text: string, node: OutlineNode): string {
  return text.slice(node.open.start, node.close.end);
}
