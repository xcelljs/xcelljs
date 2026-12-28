/** Shared fixtures for ZIP tests. Not part of the library. */

/** Enough entries to need a ZIP64 end of central directory record. */
export const U16_ENTRIES = 0xffff;

export function manyEntries(count: number): [string, Uint8Array][] {
  return Array.from({ length: count }, (_, i) => [`e${i}`, new Uint8Array(0)]);
}
