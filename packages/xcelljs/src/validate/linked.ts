import type { OpcPackage, Relationship } from '../opc';

import { Spelling } from '../codec/namespace';
import { Scope } from '../codec/scope';
import { skimSheet } from '../codec/skim';
import { WorkbookPart } from '../codec/workbook';
import { isType } from '../opc';
import { Utf8Decoder } from '../util/bytes';
import { SaxParser } from '../xml';

/** The parts Excel would read as the workbook's, in the order of the tabs. */
export interface Linked {
  /** The worksheets the workbook names. */
  readonly sheets: readonly string[];
  /** The tables a `<tablePart>` of those sheets names. */
  readonly tables: readonly string[];
}

/**
 * What the workbook leads to. A relationship by itself makes no table, and a
 * sheet with no tab may hold anything at all.
 *
 * `undefined` where the way to any of them is broken: a tab or a `<tablePart>`
 * that leads to no part, a part that cannot be read, a workbook without a tab.
 * What is left over may then be the very part that was meant, so nothing can be
 * told of any.
 */
export async function linked(pkg: OpcPackage): Promise<Linked | undefined> {
  try {
    const sheets = await worksheets(pkg);
    if (sheets === undefined) return undefined;
    const tables: string[] = [];
    for (const sheet of sheets) {
      const own = await tablesOf(pkg, sheet);
      if (own === undefined) return undefined;
      tables.push(...own);
    }
    return { sheets, tables };
  } catch {
    return undefined;
  }
}

async function worksheets(pkg: OpcPackage): Promise<string[] | undefined> {
  const root = (await pkg.relationships('/')).find((one) =>
    isType(one, 'officeDocument'),
  );
  const workbook = root && pkg.targetOf('/', root);
  if (workbook === undefined) return undefined;
  const { sheets } = WorkbookPart.parse(await pkg.readText(workbook));
  if (sheets.length === 0) return undefined;
  const parts = await targets(
    pkg,
    workbook,
    sheets.map((one) => one.relationshipId),
  );
  // The others are chart sheets and the like, which hold no cells.
  return parts
    ?.filter((one) => isType(one.relationship, 'worksheet'))
    .map((one) => one.part);
}

async function tablesOf(
  pkg: OpcPackage,
  sheet: string,
): Promise<string[] | undefined> {
  const ids: (string | undefined)[] = [];
  /** The scope of each open element, and how many are on the way to a table. */
  const scopes: Scope[] = [];
  let inside = 0;
  const PATH = ['worksheet', 'tableParts', 'tablePart'];
  const parser = new SaxParser({
    openTag(name, attributes) {
      const scope = (
        scopes.at(-1) ?? Scope.of(Spelling.fromRoot(name, attributes))
      ).enter(attributes);
      if (scopes.length === inside && scope.local(name) === PATH[inside]) {
        inside += 1;
        if (inside === PATH.length)
          ids.push(scope.relationshipAttribute(attributes, 'id'));
      }
      scopes.push(scope);
    },
    closeTag() {
      if (scopes.length === inside) inside -= 1;
      scopes.pop();
    },
  });
  parser.write(await skimSheet(textOf(await pkg.stream(sheet))));
  parser.end();
  const parts = await targets(pkg, sheet, ids);
  return parts?.every((one) => isType(one.relationship, 'table'))
    ? parts.map((one) => one.part)
    : undefined;
}

async function* textOf(
  bytes: ReadableStream<Uint8Array>,
): AsyncGenerator<string> {
  const decoder = new Utf8Decoder();
  for await (const piece of bytes) yield decoder.write(piece);
  yield decoder.end();
}

interface Target {
  readonly relationship: Relationship;
  readonly part: string;
}

/**
 * The parts those relationships of `source` lead to, in the order asked, or
 * `undefined` where one of them leads to none.
 */
async function targets(
  pkg: OpcPackage,
  source: string,
  ids: readonly (string | undefined)[],
): Promise<Target[] | undefined> {
  if (ids.length === 0) return [];
  const relationships = new Map<string | undefined, Relationship>(
    (await pkg.relationships(source)).map((one) => [one.id, one]),
  );
  const found: Target[] = [];
  for (const id of ids) {
    const relationship = relationships.get(id);
    const part = relationship && pkg.targetOf(source, relationship);
    if (part === undefined || !pkg.has(part)) return undefined;
    found.push({ relationship: relationship!, part });
  }
  return found;
}
