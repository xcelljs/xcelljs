import { SaxParser } from '../xml';

/**
 * Parses `xml` and throws if any element or attribute uses a namespace prefix
 * that is not declared in scope. The core SAX parser does not resolve
 * namespaces, so well-formedness alone would miss an "unbound prefix" — which
 * every namespace-aware reader (Excel included) rejects.
 */
export function assertNamespacesBound(xml: string): string {
  const scopes: Set<string>[] = [new Set(['xml', 'xmlns'])];
  const check = (name: string, scope: Set<string>) => {
    const colon = name.indexOf(':');
    if (colon === -1) return;
    const prefix = name.slice(0, colon);
    if (!scope.has(prefix))
      throw new Error(`unbound prefix "${prefix}" in ${name}`);
  };
  const parser = new SaxParser({
    openTag(name, attributes) {
      const scope = new Set(scopes[scopes.length - 1]);
      for (const a of attributes)
        if (a.name.startsWith('xmlns:')) scope.add(a.name.slice(6));
      check(name, scope);
      for (const a of attributes)
        if (!a.name.startsWith('xmlns')) check(a.name, scope);
      scopes.push(scope);
    },
    closeTag() {
      scopes.pop();
    },
  });
  parser.write(xml);
  parser.end();
  return xml;
}
