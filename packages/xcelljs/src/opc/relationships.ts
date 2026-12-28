import type { Edit, TagSpan, XmlAttribute } from '../xml';

import { OpcError } from '../util/errors';
import {
  SaxParser,
  XmlWriter,
  attr,
  childElements,
  localName,
  parseXml,
  splice,
} from '../xml';

const NS_RELATIONSHIPS =
  'http://schemas.openxmlformats.org/package/2006/relationships';

export interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  /**
   * `"External"` for targets outside the package. Kept as a plain string so a
   * non-standard value survives instead of being normalised away.
   */
  readonly targetMode?: string;
}

/** What the types of an Office document's own relationships start with. */
export const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const REL_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/';

/** Whether a relationship is of that type, Transitional or Strict. */
export function isType(relationship: Relationship, name: string): boolean {
  return (
    relationship.type === REL + name || relationship.type === REL_STRICT + name
  );
}

export function isExternal(relationship: Relationship): boolean {
  return relationship.targetMode === 'External';
}

export function parseRelationships(
  xml: string,
  partName: string,
): Relationship[] {
  const root = parseXml(xml);
  if (localName(root.name) !== 'Relationships') {
    throw new OpcError(`${partName}: root element is not <Relationships>`);
  }
  const relationships: Relationship[] = [];
  const ids = new Set<string>();
  for (const child of childElements(root)) {
    if (localName(child.name) !== 'Relationship') continue;
    const id = attr(child, 'Id');
    const type = attr(child, 'Type');
    const target = attr(child, 'Target');
    if (id === undefined || type === undefined || target === undefined) {
      throw new OpcError(
        `${partName}: <Relationship> needs Id, Type and Target`,
      );
    }
    if (ids.has(id))
      throw new OpcError(`${partName}: duplicate relationship id ${id}`);
    ids.add(id);
    const targetMode = attr(child, 'TargetMode');
    relationships.push(
      targetMode === undefined
        ? { id, type, target }
        : { id, type, target, targetMode },
    );
  }
  return relationships;
}

export function serializeRelationships(
  relationships: readonly Relationship[],
): string {
  const writer = new XmlWriter()
    .declaration()
    .open('Relationships', { xmlns: NS_RELATIONSHIPS });
  for (const r of relationships) {
    writer.leaf('Relationship', {
      Id: r.id,
      Type: r.type,
      Target: r.target,
      TargetMode: r.targetMode,
    });
  }
  return writer.close().toString();
}

/** Relationship types the package layer needs to recognise. */
export const RelationshipType = {
  officeDocument:
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  calcChain:
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain',
  digitalSignatureOrigin:
    'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin',
  digitalSignature:
    'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature',
} as const;

/** One `<Relationship>` of a part, and where its markup is. */
interface Written {
  readonly relationship: Relationship;
  readonly start: number;
  readonly end: number;
}

/** Where a relationships part holds what, for editing it where it stands. */
interface Scan {
  readonly items: readonly Written[];
  /** The edit putting new relationships inside the root. */
  insert(markup: string): Edit;
}

/**
 * Finds the `<Relationship>` elements of a part and where new ones go.
 * This walks the markup itself rather than using the codec's `outline`,
 * because the package layer sits below the codec: what it needs is only
 * the children of the root.
 */
function scan(text: string): Scan | undefined {
  let depth = 0;
  let root: { name: string; open: TagSpan; selfClosing: boolean } | undefined;
  let open:
    | { name: string; attributes: readonly XmlAttribute[]; start: number }
    | undefined;
  /** Where the root's end tag starts, which is where new ones go. */
  let closeStart: number | undefined;
  const items: Written[] = [];
  const parser = new SaxParser({
    openTag(name, attributes, selfClosing, span) {
      depth++;
      if (depth === 1) root = { name, open: span, selfClosing };
      else if (depth === 2) open = { name, attributes, start: span.start };
    },
    closeTag(_name, span) {
      // The parser only reports balanced tags, so a child of the root
      // closing here is the one that opened.
      if (depth === 2) {
        const child = open!;
        if (localName(child.name) === 'Relationship') {
          const held = relationshipOf(child.attributes);
          if (held)
            items.push({
              relationship: held,
              start: child.start,
              end: span.end,
            });
        }
      }
      if (depth === 1) closeStart = span.start;
      depth--;
    },
  });
  try {
    parser.write(text);
    parser.end();
  } catch {
    return undefined;
  }
  if (
    !root ||
    localName(root.name) !== 'Relationships' ||
    closeStart === undefined
  )
    return undefined;
  const held = root;
  const at = closeStart;
  return {
    items,
    insert: (markup) => {
      // A root written as one tag (`<Relationships/>`) has no inside, so
      // it is opened to take them.
      if (!held.selfClosing) return { start: at, end: at, text: markup };
      const tag = text.slice(held.open.start, held.open.end);
      return {
        start: held.open.start,
        end: held.open.end,
        text: `${tag.slice(0, tag.lastIndexOf('/'))}>${markup}</${held.name}>`,
      };
    },
  };
}

/** The relationship an element's attributes say, or nothing where it says too little. */
function relationshipOf(
  attributes: readonly XmlAttribute[],
): Relationship | undefined {
  const value = (name: string) =>
    attributes.find((a) => a.name === name)?.value;
  const id = value('Id');
  const type = value('Type');
  const target = value('Target');
  if (id === undefined || type === undefined || target === undefined)
    return undefined;
  const targetMode = value('TargetMode');
  return targetMode === undefined
    ? { id, type, target }
    : { id, type, target, targetMode };
}

function same(one: Relationship, other: Relationship): boolean {
  return (
    one.id === other.id &&
    one.type === other.type &&
    one.target === other.target &&
    one.targetMode === other.targetMode
  );
}

/** One `<Relationship/>`, as this package writes one. */
function element(relationship: Relationship): string {
  return new XmlWriter()
    .leaf('Relationship', {
      Id: relationship.id,
      Type: relationship.type,
      Target: relationship.target,
      TargetMode: relationship.targetMode,
    })
    .toString();
}

/**
 * The part with these relationships, changing only what differs: the ones
 * it already holds stay where and as they are written, so comments, other
 * elements and anything else the file carries are kept (P2). Gives
 * nothing back where the part cannot be read that way — the caller then
 * writes a part of its own.
 */
export function editRelationships(
  text: string,
  relationships: readonly Relationship[],
): string | undefined {
  const held = scan(text);
  if (!held) return undefined;
  const wanted = new Map(relationships.map((r) => [r.id, r]));
  const edits: Edit[] = [];
  const written = new Set<string>();
  for (const item of held.items) {
    const want = wanted.get(item.relationship.id);
    if (want === undefined) {
      edits.push({ start: item.start, end: item.end, text: '' });
      continue;
    }
    written.add(want.id);
    // What the file says is kept as it is written; one that says
    // something else is written afresh.
    if (!same(item.relationship, want))
      edits.push({ start: item.start, end: item.end, text: element(want) });
  }
  const added = relationships
    .filter((r) => !written.has(r.id))
    .map(element)
    .join('');
  if (added.length > 0) edits.push(held.insert(added));
  return splice(text, edits);
}
