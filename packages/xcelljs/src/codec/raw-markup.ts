import type { XmlAttribute } from '../xml';

import { WriteError } from '../util/errors';
import { SaxParser } from '../xml';
import { bind } from './bindings';

/**
 * Checks markup that is written into a part as it was given: whole elements
 * one after another and nothing else, so that it can neither end the element
 * it goes into nor leave one open. With `bindings`, those of the place it
 * goes to, every prefix has to be bound as well: markup read from one
 * workbook may use one that another does not have.
 */
export function checkRawMarkup(
  markup: string,
  bindings?: ReadonlyMap<string, string>,
): void {
  const scopes: ReadonlyMap<string, string>[] = [bindings ?? new Map()];
  const bound = (name: string) => {
    const colon = name.indexOf(':');
    const prefix = name.slice(0, Math.max(colon, 0));
    if (colon === -1 || prefix === 'xml' || prefix === 'xmlns') return;
    if (!scopes[scopes.length - 1]!.has(prefix))
      throw new WriteError(`no namespace is bound to "${prefix}" in ${name}`);
  };
  const between = (text: string) => {
    if (scopes.length === 2 && text.trim() !== '')
      throw new WriteError('there is text between the elements');
  };
  const parser = new SaxParser({
    openTag: (name: string, attributes: readonly XmlAttribute[]) => {
      const scope = bind(scopes[scopes.length - 1]!, attributes);
      scopes.push(scope);
      if (!bindings) return;
      bound(name);
      for (const attribute of attributes) bound(attribute.name);
    },
    closeTag: () => scopes.pop(),
    text: between,
    cdata: between,
  });
  parser.write(`<markup>${markup}</markup>`).end();
}
