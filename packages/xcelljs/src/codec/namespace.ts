import type { XmlAttribute } from '../xml';

import { SpreadsheetError } from '../util/errors';
import { bind } from './bindings';

export const NS_MAIN =
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/**
 * Excel 2009's spreadsheet additions, which hold `dyDescent` — how far
 * below the baseline a row's font reaches.
 */
export const NS_X14AC =
  'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';

/** The prefix Excel binds it to, used where a file binds none. */
export const X14AC_PREFIX = 'x14ac';
export const NS_MAIN_STRICT = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
export const NS_RELATIONSHIPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_RELATIONSHIPS_STRICT =
  'http://purl.oclc.org/ooxml/officeDocument/relationships';
export const NS_MARKUP_COMPATIBILITY =
  'http://schemas.openxmlformats.org/markup-compatibility/2006';

/**
 * How a part spells the SpreadsheetML namespace. Most producers make it the
 * default namespace; the .NET OpenXML SDK binds it to a prefix (`x:row`).
 * Markup xcelljs writes into a part uses the same spelling.
 */
export class Spelling {
  constructor(
    /** `''` when SpreadsheetML is the default namespace, else e.g. `'x'`. */
    readonly prefix: string,
    readonly strict: boolean,
    /** Prefix bound to the relationships namespace (`r` almost always). */
    readonly relationshipsPrefix: string | undefined,
    /**
     * Every namespace the root binds, by prefix (`''` for the default), so
     * markup inside the part may use any alias the root declares.
     */
    readonly bindings: ReadonlyMap<string, string> = bindingsOf(
      prefix,
      strict,
      relationshipsPrefix,
    ),
  ) {}

  static readonly DEFAULT = new Spelling('', false, 'r');

  /** Reads the namespace declarations on a part's root element. */
  static fromRoot(name: string, attributes: readonly XmlAttribute[]): Spelling {
    let prefix: string | undefined;
    let strict = false;
    let relationshipsPrefix: string | undefined;
    const bindings = new Map<string, string>();
    for (const { name: attr, value } of attributes) {
      if (attr !== 'xmlns' && !attr.startsWith('xmlns:')) continue;
      const bound = attr === 'xmlns' ? '' : attr.slice(6);
      bindings.set(bound, value);
      if (value === NS_MAIN || value === NS_MAIN_STRICT) {
        // Prefer the prefix the root element itself uses.
        if (
          prefix === undefined ||
          name.startsWith(`${bound}:`) ||
          (bound === '' && !name.includes(':'))
        )
          prefix = bound;
        strict ||= value === NS_MAIN_STRICT;
      } else if (
        value === NS_RELATIONSHIPS ||
        value === NS_RELATIONSHIPS_STRICT
      ) {
        relationshipsPrefix ??= bound;
      }
    }
    if (prefix === undefined) {
      throw new SpreadsheetError(
        `<${name}> is not in the SpreadsheetML namespace`,
      );
    }
    return new Spelling(prefix, strict, relationshipsPrefix, bindings);
  }

  /** The qualified name to write for a SpreadsheetML element. */
  qualify(local: string): string {
    return this.prefix ? `${this.prefix}:${local}` : local;
  }

  /**
   * The SpreadsheetML local name of `name`, or `undefined` when it is
   * in another namespace.
   *
   * By the namespace the prefix is bound to, not by the prefix the
   * root happened to pick: a file may bind SpreadsheetML to more than
   * one prefix, and reading only one of them drops the rest. Where a
   * record is read by position — a shared string, a cell format —
   * dropping one moves every later one up, so a cell quietly takes
   * another's text or another's format. Bindings made part way down
   * the tree are not in here; a reader that must see those keeps its
   * own scope and asks {@link localBound}.
   */
  local(name: string): string | undefined {
    const colon = name.indexOf(':');
    // The spelling the part mostly uses, settled without a lookup or
    // a slice: this runs for every element of every cell.
    if (colon === -1) {
      if (this.prefix === '') return name;
      const bound = this.bindings.get('');
      return bound === NS_MAIN || bound === NS_MAIN_STRICT ? name : undefined;
    }
    const prefix = name.slice(0, colon);
    if (prefix === this.prefix) return name.slice(colon + 1);
    const uri = this.bindings.get(prefix);
    return uri === NS_MAIN || uri === NS_MAIN_STRICT
      ? name.slice(colon + 1)
      : undefined;
  }

  is(name: string, local: string): boolean {
    return this.local(name) === local;
  }

  /**
   * The same spelling, reading names against `bindings` instead of the
   * root's. For a reader that hands a piece of markup to another
   * parser: the piece is cut out of the part, so the declarations
   * standing over it come with the scope, not with the fragment.
   */
  within(bindings: ReadonlyMap<string, string>): Spelling {
    return bindings === this.bindings
      ? this
      : new Spelling(
          this.prefix,
          this.strict,
          this.relationshipsPrefix,
          bindings,
        );
  }

  /**
   * Whether `name` is the SpreadsheetML element `local` once the namespace
   * declarations in scope are applied: `bindings` (from {@link bind}) and the
   * element's own `attributes`, which may rebind its prefix.
   */
  /**
   * The SpreadsheetML local name of an element whose prefix may be
   * declared on the element itself, or `undefined` where it is in
   * another namespace.
   */
  localBound(
    name: string,
    bindings: ReadonlyMap<string, string>,
    attributes: readonly XmlAttribute[],
  ): string | undefined {
    const colon = name.indexOf(':');
    const local = colon === -1 ? name : name.slice(colon + 1);
    return this.isBound(name, local, bindings, attributes) ? local : undefined;
  }

  isBound(
    name: string,
    local: string,
    bindings: ReadonlyMap<string, string>,
    attributes: readonly XmlAttribute[],
  ): boolean {
    const colon = name.indexOf(':');
    if ((colon === -1 ? name : name.slice(colon + 1)) !== local) return false;
    const uri = bind(bindings, attributes).get(
      colon === -1 ? '' : name.slice(0, colon),
    );
    return uri === (this.strict ? NS_MAIN_STRICT : NS_MAIN);
  }
}

/** The namespace an attribute is in: none unless it carries a prefix. */
function attributeUri(
  scope: ReadonlyMap<string, string>,
  name: string,
): string | undefined {
  const colon = name.indexOf(':');
  if (colon === -1 || name.startsWith('xmlns:') || name === 'xmlns')
    return undefined;
  return scope.get(name.slice(0, colon));
}

/**
 * Whether Markup Compatibility asks a reader to act on this element: it is
 * one of MC's own (`mc:AlternateContent`, which may be spelled with MC as
 * the default namespace), or it carries an MC attribute. Excel does act on
 * them — given an `mc:AlternateContent` inside `<cols>` whose `mc:Choice`
 * required an ignorable namespace, it drew the `mc:Fallback`'s width
 * (16.115, 2026-11-25) — so what is inside one is not inert markup.
 */
export function isCompatibilityMarkup(
  name: string,
  bindings: ReadonlyMap<string, string>,
  attributes: readonly XmlAttribute[],
): boolean {
  const scope = bind(bindings, attributes);
  const colon = name.indexOf(':');
  const uri = scope.get(colon === -1 ? '' : name.slice(0, colon));
  if (uri === NS_MARKUP_COMPATIBILITY) return true;
  return attributes.some(
    (a) => attributeUri(scope, a.name) === NS_MARKUP_COMPATIBILITY,
  );
}

/**
 * Whether these attributes carry `mc:ProcessContent`, which tells a reader
 * to read the children of elements it would otherwise skip. It names those
 * elements, but any of them inside `<cols>` could hold a `<col>` the model
 * never sees, so xcelljs treats the whole element as beyond it.
 */
export function hasProcessContent(
  bindings: ReadonlyMap<string, string>,
  attributes: readonly XmlAttribute[],
): boolean {
  const scope = bind(bindings, attributes);
  return attributes.some(
    (a) =>
      attributeUri(scope, a.name) === NS_MARKUP_COMPATIBILITY &&
      a.name.slice(a.name.indexOf(':') + 1) === 'ProcessContent',
  );
}

export { bind };

function bindingsOf(
  prefix: string,
  strict: boolean,
  relationshipsPrefix: string | undefined,
): Map<string, string> {
  const bindings = new Map([[prefix, strict ? NS_MAIN_STRICT : NS_MAIN]]);
  if (relationshipsPrefix !== undefined)
    bindings.set(
      relationshipsPrefix,
      strict ? NS_RELATIONSHIPS_STRICT : NS_RELATIONSHIPS,
    );
  return bindings;
}
