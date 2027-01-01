import { XcellError } from '@xcelljs/core';

/**
 * ExcelJS members compat does not carry yet.
 *
 * Leaving them off would be worse than refusing them: `cell.font = {bold:
 * true}` would quietly put a property on a throwaway handle, the file would
 * come out with no formatting in it, and nothing would have said so. So
 * every one of them is defined to throw, on reading as well as on writing,
 * and `apps/docs/migration.md` says what the state of each is.
 */
export function definePending(
  prototype: object,
  names: readonly string[],
): void {
  for (const name of names)
    Object.defineProperty(prototype, name, {
      configurable: true,
      get(): never {
        throw notYet(name);
      },
      set(): never {
        throw notYet(name);
      },
    });
}

function notYet(name: string): XcellError {
  return new XcellError(
    `@xcelljs/compat does not support \`${name}\` yet; see https://xcelljs.github.io/xcelljs/migration`,
  );
}

/** Refuses an option there is no support for, rather than drop it unsaid. */
export function refuse(
  options: object | undefined,
  carried: readonly string[],
  what: string,
): void {
  for (const [key, value] of Object.entries(options ?? {})) {
    if (value === undefined || value === null) continue;
    if (!carried.includes(key))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in ${what} yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
  }
}
