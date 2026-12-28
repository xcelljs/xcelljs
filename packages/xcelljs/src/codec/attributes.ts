import type { XmlAttribute } from '../xml';

/** Helpers for raw attribute lists, which keep unknown attributes and their order. */

export function getAttribute(
  attributes: readonly XmlAttribute[],
  name: string,
): string | undefined {
  return attributes.find((a) => a.name === name)?.value;
}

/**
 * Returns a copy with `name` set to `value` (in place if present, appended if
 * not) or removed when `value` is `undefined`.
 */
export function withAttribute(
  attributes: readonly XmlAttribute[],
  name: string,
  value: string | undefined,
): XmlAttribute[] {
  const index = attributes.findIndex((a) => a.name === name);
  const out = [...attributes];
  if (value === undefined) {
    if (index !== -1) out.splice(index, 1);
  } else if (index === -1) {
    out.push({ name, value });
  } else {
    out[index] = { name, value };
  }
  return out;
}

/**
 * Whether an `xsd:boolean` attribute is true: exactly `1` or `true`.
 * Anything else, an absent attribute included, is false.
 *
 * The schema would collapse the whitespace around a value first, making
 * `" true "` the same as `"true"`. Excel never acts on one written that way
 * (16.115, 2026-11-25). In a sheet it reads on and passes the value over:
 * given columns whose `hidden` read `"1"`, `"true"`, `" 1 "`, `" true "`,
 * `"1 "` and `"&#32;1"`, it hid the first two and showed the rest, and it
 * treats numbers the same — a `width` of `" 20 "` drew a column zero-wide,
 * an `outlineLevel` of `" 1 "` was no level at all. Elsewhere it does not
 * open the workbook at all: not with a group whose `flipH` read `" true "`
 * or whose `flipV` read `" 1 "`, nor with a `metadataType` whose `copy` or
 * `pasteAll` read `" 1 "`. Written unpadded, the same files opened — the
 * group's picture drawn mirrored, the metadata one merely opening, since
 * what its flags do to a copy is not reachable from this Excel.
 *
 * So false is what Excel does where it does anything, and it is what a
 * padded value reads as here. Where Excel stops, xcelljs reads on: one
 * attribute written that way should not cost the whole file.
 */
export function isTrue(value: string | undefined): boolean {
  return value === '1' || value === 'true';
}

/** The largest number `xsd:unsignedInt` holds. */
const MAX_UNSIGNED_INT = 4294967295;

/**
 * A number as the schema spells one (`xsd:unsignedInt`), or `undefined`
 * where it is written in a way xcelljs cannot read. `Number` alone takes
 * `1e5`, `16383.5`, `Infinity` and numbers past the type's last one, and
 * reading those as what they look like would let a value nobody can read
 * stand for one the file never said. Space around the number is not part
 * of it: the type collapses its whitespace, so `max=" 16838 "` says what
 * `max="16838"` says. XML calls four characters whitespace and no more,
 * so a no-break space is a character of the number, which then spells
 * nothing; `trim` would drop it.
 *
 * Excel does not read a padded number this way — a `width` of `" 20 "`
 * drew a column zero-wide (see {@link isTrue}, which follows Excel
 * instead, and holds what was measured). xcelljs follows the schema for
 * these because one reader is the point: these numbers decide whether an
 * edit may run, and a value one place took and another refused is how a
 * break reaching part of a sheet came to pass for one reaching all of
 * it (2026-12-05).
 */
export function unsignedIntOf(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const said = value.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
  if (!/^\+?[0-9]+$/.test(said)) return undefined;
  const held = Number(said);
  return held <= MAX_UNSIGNED_INT ? held : undefined;
}
