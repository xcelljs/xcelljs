import type { StylesPart } from '../codec/styles';
import type { StyleInput } from './input';

import { applyStyle } from './input';

/** How many changes a workbook, or one object given to it, remembers before starting over. */
export const MAX_REMEMBERED = 4096;

/** Deeper than any style goes, so that an object holding itself ends. */
const MAX_DEPTH = 6;

/**
 * Whether every property is one that `Object.keys` tells of, on a plain
 * object: what a class or a hidden property adds, the key would not say.
 */
function isPlain(value: object): boolean {
  return (
    Object.getPrototypeOf(value) === Object.prototype &&
    Object.getOwnPropertyNames(value).length === Object.keys(value).length
  );
}

/**
 * What a style input says, as text: the same for two inputs only when they
 * say the same. A field set to `undefined` (which removes that property)
 * differs from one left out (which keeps it), and a value differs from its
 * text. Text goes with its length, so nothing in it passes for more fields.
 *
 * `undefined` for an input it cannot vouch for, which is then not remembered.
 */
export function changeKey(value: unknown, depth = 0): string | undefined {
  switch (typeof value) {
    case 'string':
      return `s${value.length}:${value}`;
    case 'number':
      return `n${value};`;
    case 'boolean':
      return value ? 't' : 'f';
    case 'undefined':
      return 'u';
    case 'object':
      break;
    default:
      return undefined;
  }
  if (value === null || depth === MAX_DEPTH) return undefined;
  const list = Array.isArray(value);
  if (!list && !isPlain(value)) return undefined;
  let key = list ? `[${value.length}:` : '{';
  const names = list ? value.keys() : Object.keys(value);
  for (const name of names) {
    const said = changeKey((value as Record<string, unknown>)[name], depth + 1);
    if (said === undefined) return undefined;
    key += list ? said : `${String(name).length}:${name}${said}`;
  }
  return `${key}}`;
}

/**
 * A plain copy of an input {@link changeKey} vouched for, read once. Made of
 * entries, as assigning to a name like `__proto__` does not add a property.
 */
function copyOf<T>(value: T): T {
  if (typeof value !== 'object' || value === null) return value;
  if (Array.isArray(value)) return value.map(copyOf) as T;
  return Object.fromEntries(
    Object.entries(value).map(([name, held]) => [name, copyOf(held)]),
  ) as T;
}

/**
 * Whether an input still says what its copy holds. Much cheaper than
 * {@link changeKey}: nothing is built.
 */
function saysStill(value: unknown, copy: unknown): boolean {
  if (typeof value !== 'object' || value === null) return value === copy;
  if (typeof copy !== 'object' || copy === null) return false;
  if (Array.isArray(value) !== Array.isArray(copy)) return false;
  if (Array.isArray(value) && Array.isArray(copy))
    return (
      value.length === copy.length &&
      copy.every((held, at) => saysStill(value[at], held))
    );
  const names = Object.keys(value);
  return (
    isPlain(value) &&
    names.length === Object.keys(copy).length &&
    names.every(
      (name) =>
        Object.hasOwn(copy, name) &&
        saysStill(
          (value as Record<string, unknown>)[name],
          (copy as Record<string, unknown>)[name],
        ),
    )
  );
}

/**
 * The cell format that `base` becomes when `input` is applied to it, added
 * to the workbook when it is new.
 *
 * Working that out means checking the input and spelling out a font, a fill,
 * a border and a format to look for ones like them, and most cells of a
 * sheet are given one of a few styles. So the answers are remembered, by
 * what the input says. The object it is only tells where to look first: it
 * may have changed since, and is compared with what it said then.
 */
export function changeStyle(
  styles: StylesPart,
  base: number,
  input: StyleInput,
): number {
  const { changes } = styles;
  const seen = changes.inputs.get(input);
  const same = seen !== undefined && saysStill(input, seen.copy);
  const before = same ? seen.formats.get(base) : undefined;
  if (before !== undefined) return before;

  const change = (given: StyleInput): number =>
    styles.intern(applyStyle(styles.resolve(base), given), base);
  if (typeof input !== 'object' || changeKey(input) === undefined)
    return change(input);
  // From a copy, which is what is remembered: a getter may say something
  // else the second time.
  const copy = copyOf(input);
  const said = changeKey(copy);
  if (said === undefined) return change(copy);
  const key = `${base}${said}`;
  let index = changes.texts.get(key);
  if (index === undefined) {
    index = change(copy);
    if (changes.texts.size >= MAX_REMEMBERED) changes.texts.clear();
    changes.texts.set(key, index);
  }
  if (same) {
    if (seen.formats.size >= MAX_REMEMBERED) seen.formats.clear();
    seen.formats.set(base, index);
  } else changes.inputs.set(input, { copy, formats: new Map([[base, index]]) });
  return index;
}
