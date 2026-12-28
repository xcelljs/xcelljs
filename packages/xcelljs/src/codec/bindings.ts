import type { XmlAttribute } from '../xml';

/**
 * Namespace declarations over those of the elements above. They are laid
 * over them, not copied together: every element of a file may declare one,
 * and a copy of a hundred each time took a second for every megabyte
 * (2026-12-23). A parser keeps the layers few (see `MAX_NAMESPACES`).
 */
class Layer implements ReadonlyMap<string, string> {
  private whole: Map<string, string> | undefined;

  constructor(
    private readonly outer: ReadonlyMap<string, string>,
    private readonly own: ReadonlyMap<string, string>,
  ) {}

  get(prefix: string): string | undefined {
    // Not by asking `outer` to ask its own: layers may be many.
    let uri = this.own.get(prefix);
    let above = this.outer;
    while (uri === undefined && above instanceof Layer) {
      uri = above.own.get(prefix);
      above = above.outer;
    }
    return uri ?? above.get(prefix);
  }

  has(prefix: string): boolean {
    return this.get(prefix) !== undefined;
  }

  get size(): number {
    return this.all().size;
  }

  forEach(
    tell: (
      uri: string,
      prefix: string,
      map: ReadonlyMap<string, string>,
    ) => void,
  ): void {
    for (const [prefix, uri] of this) tell(uri, prefix, this);
  }

  entries() {
    return this.all().entries();
  }

  keys() {
    return this.all().keys();
  }

  values() {
    return this.all().values();
  }

  [Symbol.iterator]() {
    return this.entries();
  }

  /** Put together only for a caller that goes through every one of them. */
  private all(): Map<string, string> {
    if (!this.whole) {
      this.whole = new Map(this.outer);
      for (const [prefix, uri] of this.own) this.whole.set(prefix, uri);
    }
    return this.whole;
  }
}

/** `bindings` with the namespace declarations among `attributes` applied. */
export function bind(
  bindings: ReadonlyMap<string, string>,
  attributes: readonly XmlAttribute[],
): ReadonlyMap<string, string> {
  let own: Map<string, string> | undefined;
  for (const { name, value } of attributes) {
    if (name !== 'xmlns' && !name.startsWith('xmlns:')) continue;
    own ??= new Map();
    own.set(name === 'xmlns' ? '' : name.slice(6), value);
  }
  return own ? new Layer(bindings, own) : bindings;
}
