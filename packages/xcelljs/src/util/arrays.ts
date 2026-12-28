/**
 * Adds every item to the end of `into`. `into.push(...items)` hands each
 * of them over as an argument, and a call takes only so many: a sheet of
 * 200,000 findings ran out of stack that way.
 */
export function pushAll<T>(into: T[], items: Iterable<T>): void {
  for (const item of items) into.push(item);
}
