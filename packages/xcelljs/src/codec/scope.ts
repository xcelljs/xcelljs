import type { XmlAttribute } from '../xml';
import type { Spelling } from './namespace';

import { bind } from './bindings';
import {
  NS_MAIN,
  NS_MAIN_STRICT,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
} from './namespace';

/** Excel's revision namespaces (`…/2014/revision`, `…/2016/revision3` and so on). */
const REVISION =
  /^http:\/\/schemas\.microsoft\.com\/office\/spreadsheetml\/\d{4}\/revision\d*$/;

/** Whether a namespace is one of Excel's revision namespaces. */
export function isRevisionNamespace(uri: string | undefined): boolean {
  return uri !== undefined && REVISION.test(uri);
}

/** How to write a new SpreadsheetML element at some point of a part. */
export interface NewElement {
  /** Start-tag text after `<`: the qualified name plus any declaration it needs. */
  readonly open: string;
  /** The qualified name, for the end tag. */
  readonly name: string;
  /** The bindings inside the new element, for its children. */
  readonly inner: Scope;
}

/**
 * Namespace bindings in effect inside the markup of one top-level element
 * of a part. It starts from every binding the part's root declares and
 * follows `xmlns` declarations down the element. Names are then judged by
 * the namespace they are actually in, so `z:hyperlink` is not taken for a
 * hyperlink, and an `r:id` whose prefix is declared on the element itself is
 * still found. New markup is written with the bindings in effect where it
 * goes, declaring the namespace itself where a redeclaration hides it.
 */
export class Scope {
  private constructor(
    private readonly bindings: ReadonlyMap<string, string>,
    private readonly ns: Spelling,
  ) {}

  static of(ns: Spelling): Scope {
    return new Scope(ns.bindings, ns);
  }

  /** The scope inside (and of) an element with these attributes. */
  enter(attributes: readonly XmlAttribute[]): Scope {
    const bindings = bind(this.bindings, attributes);
    return bindings === this.bindings ? this : new Scope(bindings, this.ns);
  }

  /** Every binding in effect here, for a reader that resolves names itself. */
  get prefixes(): ReadonlyMap<string, string> {
    return this.bindings;
  }

  /** The namespace a prefix (`''` for the default) is bound to here. */
  uri(prefix: string): string | undefined {
    return this.bindings.get(prefix);
  }

  /** The SpreadsheetML local name of an element, or `undefined` for another namespace. */
  local(name: string): string | undefined {
    const colon = name.indexOf(':');
    const uri = this.bindings.get(colon === -1 ? '' : name.slice(0, colon));
    return uri === NS_MAIN || uri === NS_MAIN_STRICT
      ? name.slice(colon + 1)
      : undefined;
  }

  /** The value of a relationships-namespace attribute (`r:id`), if present. */
  relationshipAttribute(
    attributes: readonly XmlAttribute[],
    local: string,
  ): string | undefined {
    return this.relationshipAttributeOf(attributes, local)?.value;
  }

  /** The attribute {@link relationshipAttribute} reads, with its name as written. */
  relationshipAttributeOf(
    attributes: readonly XmlAttribute[],
    local: string,
  ): XmlAttribute | undefined {
    for (const attribute of attributes) {
      const { name } = attribute;
      const colon = name.indexOf(':');
      if (colon === -1 || name.slice(colon + 1) !== local) continue;
      const uri = this.bindings.get(name.slice(0, colon));
      if (uri === NS_RELATIONSHIPS || uri === NS_RELATIONSHIPS_STRICT)
        return attribute;
    }
    return undefined;
  }

  /**
   * The names, as written, of the revision ids among `attributes`: `uid`
   * attributes in one of Excel's revision namespaces (`xr:uid`, `xr3:uid`),
   * which a copy of the element may not share. A `uid` in another namespace
   * is content and stays.
   */
  revisionIds(attributes: readonly XmlAttribute[]): string[] {
    return attributes
      .filter(({ name }) => {
        const colon = name.indexOf(':');
        if (colon === -1 || name.slice(colon + 1) !== 'uid') return false;
        return isRevisionNamespace(this.bindings.get(name.slice(0, colon)));
      })
      .map((a) => a.name);
  }

  /**
   * A new SpreadsheetML element written here: under a prefix bound to the
   * part's own SpreadsheetML namespace (Transitional or Strict, never the
   * other; the part's prefix first), or, when every such binding is hidden,
   * with the namespace declared as the element's default.
   */
  element(local: string): NewElement {
    const uri = this.ns.strict ? NS_MAIN_STRICT : NS_MAIN;
    const prefix = this.prefixFor(this.ns.prefix, true, uri);
    if (prefix !== undefined) {
      const name = prefix ? `${prefix}:${local}` : local;
      return { open: name, name, inner: this };
    }
    return {
      open: `${local} xmlns="${uri}"`,
      name: local,
      inner: this.enter([{ name: 'xmlns', value: uri }]),
    };
  }

  /**
   * A relationships-namespace attribute (`r:id="…"`) written on `element`,
   * a new element from {@link element}, with a declaration of its prefix when
   * none is in effect. A declared prefix never takes the element's own
   * prefix, which would move the element out of SpreadsheetML.
   */
  relationshipAttributeMarkup(
    element: NewElement,
    local: string,
    value: string,
  ): string {
    const scope = element.inner;
    const uri = this.ns.strict ? NS_RELATIONSHIPS_STRICT : NS_RELATIONSHIPS;
    // Attributes take no default namespace, so only a real prefix will do.
    const prefix = scope.prefixFor(this.ns.relationshipsPrefix, false, uri);
    if (prefix !== undefined) return ` ${prefix}:${local}="${value}"`;
    const colon = element.name.indexOf(':');
    const taken = colon === -1 ? '' : element.name.slice(0, colon);
    let declared = 'r';
    for (let n = 1; declared === taken; n++) declared = `r${n}`;
    return ` xmlns:${declared}="${uri}" ${declared}:${local}="${value}"`;
  }

  /** A prefix bound here to `uri`, `preferred` first. */
  private prefixFor(
    preferred: string | undefined,
    allowDefault: boolean,
    uri: string,
  ): string | undefined {
    const bound = (prefix: string) =>
      (allowDefault || prefix !== '') && this.bindings.get(prefix) === uri;
    if (preferred !== undefined && bound(preferred)) return preferred;
    for (const prefix of this.bindings.keys()) if (bound(prefix)) return prefix;
    return undefined;
  }
}
