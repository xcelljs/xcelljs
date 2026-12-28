import type { XmlAttribute } from './sax';

import { SaxParser } from './sax';

/**
 * A small element tree for parts that are read whole (content types,
 * relationships). Large parts such as worksheets are handled with the SAX
 * parser directly.
 */
export interface XmlElement {
  readonly name: string;
  readonly attributes: readonly XmlAttribute[];
  readonly children: readonly XmlNode[];
}

export type XmlNode = XmlElement | string;

export function parseXml(text: string): XmlElement {
  const stack: {
    name: string;
    attributes: readonly XmlAttribute[];
    children: XmlNode[];
  }[] = [];
  let root: XmlElement | undefined;
  const appendText = (value: string) => {
    // The SAX parser only reports text and CDATA inside the root element.
    const top = stack[stack.length - 1]!;
    const last = top.children[top.children.length - 1];
    if (typeof last === 'string')
      top.children[top.children.length - 1] = last + value;
    else top.children.push(value);
  };
  const parser = new SaxParser({
    openTag(name, attributes) {
      stack.push({ name, attributes, children: [] });
    },
    closeTag() {
      const element = stack.pop()!;
      const parent = stack[stack.length - 1];
      if (parent) parent.children.push(element);
      else root = element;
    },
    text: appendText,
    cdata: appendText,
  });
  parser.write(text);
  parser.end();
  return root!;
}

export function attr(element: XmlElement, name: string): string | undefined {
  return element.attributes.find((a) => a.name === name)?.value;
}

export function childElements(element: XmlElement): XmlElement[] {
  return element.children.filter((c): c is XmlElement => typeof c !== 'string');
}

/** The part of a qualified name after the prefix: `r:id` → `id`. */
export function localName(name: string): string {
  const colon = name.indexOf(':');
  return colon === -1 ? name : name.slice(colon + 1);
}
