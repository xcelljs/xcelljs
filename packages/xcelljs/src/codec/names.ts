import type { OutlineNode } from './outline';

import { SaxParser } from '../xml';
import { bind } from './bindings';

/**
 * Names resolved by namespace, for parts outside SpreadsheetML (VML,
 * DrawingML) whose writers spell prefixes as they like and declare them on
 * any element: an element's prefix is looked up in the bindings in effect
 * at it, following `xmlns` declarations down from the root.
 */

/** An element with the namespace bindings in effect at it. */
export interface Located {
  readonly node: OutlineNode;
  readonly bindings: ReadonlyMap<string, string>;
}

/** The element, with its own declarations added to `bindings`. */
export function enter(
  bindings: ReadonlyMap<string, string>,
  node: OutlineNode,
): Located {
  return { node, bindings: bind(bindings, node.attributes) };
}

/** The element's local name when it is in namespace `uri`. */
export function localIn(element: Located, uri: string): string | undefined {
  const name = element.node.name;
  const colon = name.indexOf(':');
  const prefix = colon === -1 ? '' : name.slice(0, colon);
  return element.bindings.get(prefix) === uri
    ? name.slice(colon + 1)
    : undefined;
}

/** The value of an attribute in namespace `uri` (attributes take no default namespace). */
export function attributeIn(
  element: Located,
  uri: string,
  local: string,
): string | undefined {
  for (const { name, value } of element.node.attributes) {
    const colon = name.indexOf(':');
    if (colon === -1 || name.slice(colon + 1) !== local) continue;
    if (element.bindings.get(name.slice(0, colon)) === uri) return value;
  }
  return undefined;
}

export function children(parent: Located): Located[] {
  return parent.node.children.map((node) => enter(parent.bindings, node));
}

/**
 * The text with numeric character references (`&#49;`, `&#x31;`) decoded,
 * so values written with them are found too. Named entities cannot spell
 * digits, and the result is only searched, never written.
 */
export function decodeNumericReferences(text: string): string {
  return text.replace(/&#(x[0-9a-f]+|\d+);/gi, (reference, code: string) => {
    const point =
      code[0] === 'x' || code[0] === 'X'
        ? parseInt(code.slice(1), 16)
        : Number(code);
    return point <= 0x10ffff ? String.fromCodePoint(point) : reference;
  });
}

/**
 * XML text with every character and entity reference decoded in one pass
 * (`&#38;amp;` is `&amp;`, not `&`), for searching.
 */
export function decodeReferences(text: string): string {
  const named: Readonly<Record<string, string>> = {
    amp: '&',
    lt: '<',
    gt: '>',
    quot: '"',
    apos: "'",
  };
  return text.replace(
    /&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi,
    (reference, name: string) => {
      if (name[0] !== '#') return named[name] ?? reference;
      const point =
        name[1] === 'x' || name[1] === 'X'
          ? parseInt(name.slice(2), 16)
          : Number(name.slice(1));
      return point <= 0x10ffff ? String.fromCodePoint(point) : reference;
    },
  );
}

/** What a part says, to find references to a sheet (lower-cased). */
export interface Mentions {
  /** Its text and attribute values, decoded, one per line. */
  readonly text: string;
  /**
   * Sheets a pivot cache takes its data from: one range
   * (`<worksheetSource sheet>`) or several it consolidates
   * (`<rangeSet sheet>`).
   */
  readonly sheets: readonly string[];
  /**
   * Tables and named ranges a pivot cache takes its data from
   * (`<worksheetSource name>`). A part that is not well-formed gives
   * every `name` attribute in it instead.
   */
  readonly sources: readonly string[];
  /**
   * The text of every `<f>` element, decoded: the formulas a chart reads
   * its data with, apart from the names and cached values beside them.
   * A part that is not well-formed gives its whole text instead, so that
   * nothing a search of these would miss passes unseen.
   */
  readonly formulas: readonly string[];
}

/**
 * Reads a part (a chart, a pivot cache, a sheet's `<extLst>`) for the
 * sheets it mentions: values as the parser decodes them (each reference
 * once). Text and CDATA run together until the next tag, past comments and
 * processing instructions, as one value: `Da<![CDATA[ta!]]>` is `Data!`.
 * Markup that is not well-formed is searched as text, decoded, with any
 * `sheet` attribute in it.
 */
export function readMentions(xml: string): Mentions {
  const values: string[] = [];
  const sheets: string[] = [];
  const sources: string[] = [];
  const formulas: string[] = [];
  let run = '';
  const flush = () => {
    if (run) values.push(run);
    run = '';
  };
  try {
    const parser = new SaxParser({
      openTag: (name, attributes) => {
        flush();
        const local = name.slice(name.indexOf(':') + 1);
        for (const { name: attribute, value } of attributes) {
          values.push(value);
          if (
            (local === 'worksheetSource' || local === 'rangeSet') &&
            attribute === 'sheet'
          )
            sheets.push(value.toLowerCase());
          if (local === 'worksheetSource' && attribute === 'name')
            sources.push(value.toLowerCase());
        }
      },
      closeTag: (name) => {
        if (run && name.slice(name.indexOf(':') + 1) === 'f')
          formulas.push(run.toLowerCase());
        flush();
      },
      text: (text) => (run += text),
      cdata: (text) => (run += text),
    });
    parser.write(xml);
    parser.end();
    flush();
  } catch {
    const text = decodeReferences(xml);
    return {
      text: text.toLowerCase(),
      sheets: [...text.matchAll(/\bsheet\s*=\s*(["'])(.*?)\1/g)].map((m) =>
        m[2]!.toLowerCase(),
      ),
      sources: [...text.matchAll(/\bname\s*=\s*(["'])(.*?)\1/g)].map((m) =>
        m[2]!.toLowerCase(),
      ),
      formulas: [text.toLowerCase()],
    };
  }
  return {
    text: values.join('\n').toLowerCase(),
    sheets,
    sources,
    formulas,
  };
}

/**
 * A name without the number it ends in. Not `/\d+$/`: that starts over at
 * every digit of a run that something follows.
 */
export function withoutNumber(name: string): string {
  let end = name.length;
  while (end > 0 && name[end - 1]! >= '0' && name[end - 1]! <= '9') end--;
  return name.slice(0, end);
}
