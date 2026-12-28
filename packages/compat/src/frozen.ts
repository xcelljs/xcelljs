/**
 * A value read out of the core is a copy, and compat hands it over frozen:
 * ExcelJS lets code change what it gives back and writes the change to the
 * file, while compat would only have changed a copy. A change that did
 * nothing in silence is worse than one that says so, so these say so at
 * `tsc` ({@link DeepReadonly}) and when they run ({@link deepFreeze}).
 */

/** Read-only all the way down, arrays and their elements included. */
export type DeepReadonly<T> = T extends object
  ? { readonly [K in keyof T]: DeepReadonly<T[K]> }
  : T;

/**
 * Freezes an object and everything it holds. A property that is read by a
 * getter is left alone: it is not read here, since the whole point of one
 * is that reading it does something — throw, for a part compat cannot
 * carry — and freezing must not set that off.
 */
export function deepFreeze<T>(value: T): DeepReadonly<T> {
  if (typeof value === 'object' && value !== null)
    for (const name of Object.getOwnPropertyNames(value)) {
      const held = Object.getOwnPropertyDescriptor(value, name)!;
      if ('value' in held) deepFreeze(held.value);
    }
  return Object.freeze(value) as DeepReadonly<T>;
}

/**
 * Puts a property on an object that is read where it is read: the value
 * is worked out on the first read and not before, so a part compat
 * cannot carry — or one too big to lay out — says so only when somebody
 * asks for that part, and never for the ones beside it.
 */
export function lazy(
  on: Record<string, unknown>,
  name: string,
  read: () => unknown,
): void {
  Object.defineProperty(on, name, {
    get: read,
    enumerable: true,
    configurable: false,
  });
}
