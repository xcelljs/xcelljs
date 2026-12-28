import { OpcError } from '../util/errors';

/**
 * OPC part names (ECMA-376 Part 2 §9.1) are absolute, `/`-separated and
 * case-insensitive. ZIP item names are the same path without the leading `/`.
 */

export const CONTENT_TYPES_ZIP_NAME = '[Content_Types].xml';
/** Pseudo part name for the package itself, the source of `/_rels/.rels`. */
export const PACKAGE_ROOT = '/';

/**
 * The part an archive's item is, or `undefined` for one whose name would
 * lead somewhere else as a path: `../x`, `/x`, `C:\\x`. No relationship can
 * reach such an item, and whoever unpacks a workbook by its part names
 * would write outside the folder they chose.
 */
export function zipNameToPartName(zipName: string): string | undefined {
  const segments = zipName.split(/[\\/]/);
  if (segments.some((s) => s === '' || s === '.' || s === '..'))
    return undefined;
  return /^[a-z]:/i.test(zipName) ? undefined : '/' + zipName;
}

export function partNameToZipName(partName: string): string {
  if (!partName.startsWith('/'))
    throw new OpcError(`part name must start with "/": ${partName}`);
  const segments = partName.slice(1).split('/');
  if (segments.some((s) => s === '' || s === '.' || s === '..'))
    throw new OpcError(`invalid part name: ${partName}`);
  return partName.slice(1);
}

/** Key for case-insensitive comparison of part names. */
export function partKey(partName: string): string {
  return partName.toLowerCase();
}

export function isRelationshipsPart(partName: string): boolean {
  return /(^|\/)_rels\/[^/]*\.rels$/i.test(partName);
}

/** The relationships part that holds a source part's relationships. */
export function relationshipsPartFor(source: string): string {
  if (source === PACKAGE_ROOT) return '/_rels/.rels';
  const slash = source.lastIndexOf('/');
  return `${source.slice(0, slash)}/_rels/${source.slice(slash + 1)}.rels`;
}

/** Inverse of {@link relationshipsPartFor}. */
export function sourceOfRelationshipsPart(relsPart: string): string {
  const match = /^(.*)\/_rels\/([^/]*)\.rels$/i.exec(relsPart);
  if (!match) throw new OpcError(`not a relationships part: ${relsPart}`);
  const [, dir, file] = match;
  return dir === '' && file === '' ? PACKAGE_ROOT : `${dir}/${file}`;
}

/**
 * Resolves a relationship target against its source part.
 * `/xl/workbook.xml` + `worksheets/sheet1.xml` → `/xl/worksheets/sheet1.xml`.
 */
export function resolveTarget(source: string, target: string): string {
  const path = target.split('#')[0]!;
  const base =
    source === PACKAGE_ROOT
      ? '/'
      : source.slice(0, source.lastIndexOf('/') + 1);
  const joined = path.startsWith('/') ? path : base + path;
  const out: string[] = [];
  for (const segment of joined.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') out.pop();
    else out.push(segment);
  }
  return '/' + out.join('/');
}

/** Lower-cased extension of a part name, without the dot. */
export function extensionOf(partName: string): string {
  const file = partName.slice(partName.lastIndexOf('/') + 1);
  const dot = file.lastIndexOf('.');
  return dot === -1 ? '' : file.slice(dot + 1).toLowerCase();
}

/** A relative target from `source`'s folder to `target` (both absolute part names). */
export function relativeTarget(source: string, target: string): string {
  const from = source.split('/').slice(1, -1);
  const to = target.split('/').slice(1);
  let common = 0;
  while (
    common < from.length &&
    common < to.length - 1 &&
    from[common] === to[common]
  )
    common++;
  return [...from.slice(common).map(() => '..'), ...to.slice(common)].join('/');
}
