import type { OutlineNode } from './outline';

import { WriteError } from '../util/errors';
import { XML_DECLARATION } from '../xml';
import { type Edit, splice } from '../xml';
import { getAttribute, isTrue } from './attributes';
import { type Located, children, enter, localIn } from './names';
import { NS_MAIN } from './namespace';
import { outline } from './outline';
import { editTag, opened } from './tag';

export const METADATA_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';
export const METADATA_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';

const NS_XDA =
  'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
const EXTENSION = '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}';

/** Excel's metadata type for dynamic array formulas. */
const TYPE =
  'name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" ' +
  'splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"';
const PROPERTIES = `<xda:dynamicArrayProperties xmlns:xda="${NS_XDA}" fDynamic="1" fCollapsed="0"/>`;
const FUTURE_BLOCK = `<extLst><ext uri="${EXTENSION}">${PROPERTIES}</ext></extLst>`;

/** Where each child of `<metadata>` goes (CT_Metadata). */
const ORDER = [
  'metadataTypes',
  'metadataStrings',
  'mdxMetadata',
  'futureMetadata',
  'cellMetadata',
  'valueMetadata',
  'extLst',
];

/**
 * The workbook's cell metadata part (`metadata.xml`), as far as dynamic
 * array formulas go: a formula cell whose `cm` points at a cell-metadata
 * block of type XLDAPR with `fDynamic="1"` spills. The rest of the part
 * (rich values' `vm` metadata and anything else) stays as written; a block
 * for dynamic arrays is added only when the part has none.
 */
export class MetadataPart {
  /** `cm` values (1-based) that mark dynamic array formulas. */
  private readonly dynamic = new Set<string>();
  private root: Located | undefined;
  private index: number | undefined;
  private modified = false;
  private edited: string | undefined;

  private constructor(private readonly text: string) {}

  /** Reads the part; one that cannot be read lists nothing and is not changed. */
  static parse(text: string): MetadataPart {
    const part = new MetadataPart(text);
    let node: OutlineNode;
    try {
      node = outline(text, 5);
    } catch {
      return part;
    }
    const root = enter(new Map(), node);
    if (localIn(root, NS_MAIN) === 'metadata' && node.open !== node.close) {
      part.root = root;
      part.read();
    }
    return part;
  }

  /** A new part holding one dynamic array block, as Excel writes it. */
  static create(): MetadataPart {
    const part = MetadataPart.parse(
      `${XML_DECLARATION}<metadata xmlns="${NS_MAIN}" xmlns:xda="${NS_XDA}">` +
        `<metadataTypes count="1"><metadataType ${TYPE}/></metadataTypes>` +
        `<futureMetadata name="XLDAPR" count="1"><bk>${FUTURE_BLOCK}</bk></futureMetadata>` +
        `<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`,
    );
    part.modified = true;
    return part;
  }

  private read(): void {
    const sections = this.sections();
    const type = this.typeIndex(sections);
    if (type === undefined) return;
    const dynamicBlocks = new Set<number>();
    for (const future of sections.get('futureMetadata') ?? []) {
      if (getAttribute(future.node.attributes, 'name') !== 'XLDAPR') continue;
      blocks(future).forEach((block, i) => {
        if (isDynamic(block)) dynamicBlocks.add(i);
      });
    }
    const cells = sections.get('cellMetadata')?.[0];
    if (!cells) return;
    blocks(cells).forEach((block, i) => {
      const dynamic = children(block).some(
        (rc) =>
          localIn(rc, NS_MAIN) === 'rc' &&
          unsignedInt(getAttribute(rc.node.attributes, 't')) === type &&
          dynamicBlocks.has(
            unsignedInt(getAttribute(rc.node.attributes, 'v')) ?? -1,
          ),
      );
      if (dynamic) this.dynamic.add(String(i + 1));
    });
  }

  private sections(): Map<string, Located[]> {
    const sections = new Map<string, Located[]>();
    for (const child of children(this.root!)) {
      const local = localIn(child, NS_MAIN);
      if (local === undefined) continue;
      const list = sections.get(local) ?? [];
      list.push(child);
      sections.set(local, list);
    }
    return sections;
  }

  /** The 1-based index of the XLDAPR metadata type, if there is one. */
  private typeIndex(sections: Map<string, Located[]>): number | undefined {
    const types = sections.get('metadataTypes')?.[0];
    if (!types) return undefined;
    const list = children(types).filter(
      (t) => localIn(t, NS_MAIN) === 'metadataType',
    );
    const i = list.findIndex(
      (t) => getAttribute(t.node.attributes, 'name') === 'XLDAPR',
    );
    return i === -1 ? undefined : i + 1;
  }

  /** `cm` values that mark dynamic array formulas. */
  dynamicCells(): ReadonlySet<string> {
    return this.dynamic;
  }

  /**
   * `vm` values (1-based) a copy may carry: those whose type says both that
   * the metadata is copied and that a paste brings it along (`copy` and
   * `pasteAll` on its `<metadataType>`), which is what inserting copied
   * rows does. Both default to false, so a type that does not say so keeps
   * its metadata off copies. A part that cannot be read carries nothing.
   */
  copiedValues(): ReadonlySet<number> {
    const copied = new Set<number>();
    if (!this.root) return copied;
    const sections = this.sections();
    const list = sections.get('metadataTypes')?.[0];
    const values = sections.get('valueMetadata')?.[0];
    if (!list || !values) return copied;
    const types = children(list)
      .filter((t) => localIn(t, NS_MAIN) === 'metadataType')
      .map(
        (t) =>
          isTrue(getAttribute(t.node.attributes, 'copy')) &&
          isTrue(getAttribute(t.node.attributes, 'pasteAll')),
      );
    blocks(values).forEach((block, i) => {
      const may = children(block).every((rc) => {
        if (localIn(rc, NS_MAIN) !== 'rc') return true;
        const t = unsignedInt(getAttribute(rc.node.attributes, 't'));
        return t !== undefined && types[t - 1] === true;
      });
      if (may) copied.add(i + 1);
    });
    return copied;
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Whether blocks can be added (the part could be read). */
  get editable(): boolean {
    return this.root !== undefined;
  }

  /**
   * The `cm` value for a dynamic array formula: an existing block, or one
   * added (with its metadata type and future-metadata block if missing).
   */
  dynamicIndex(): number {
    if (this.index !== undefined) return this.index;
    if (!this.root)
      throw new WriteError(
        "cannot write a dynamic array formula: the workbook's cell metadata part cannot be read",
      );
    const existing = [...this.dynamic][0];
    if (existing !== undefined) return (this.index = Number(existing));
    const text = this.text;
    const sections = this.sections();
    const edits: Edit[] = [];
    const rootNode = this.root!.node;
    /** Where a new top-level element goes, in schema order. */
    const at = (local: string) => {
      const rank = ORDER.indexOf(local);
      for (const child of children(this.root!)) {
        const childRank = ORDER.indexOf(localIn(child, NS_MAIN) ?? '');
        if (childRank > rank) return child.node.open.start;
      }
      return rootNode.close.start;
    };
    // New elements are written with the bindings where they go.
    const top = spelling(this.root!);

    // The metadata type.
    let type = this.typeIndex(sections);
    if (type === undefined) {
      const types = sections.get('metadataTypes')?.[0];
      const typeElement = (q: (l: string) => string) =>
        `<${q('metadataType')} ${TYPE}/>`;
      if (types) {
        const count = children(types).filter(
          (t) => localIn(t, NS_MAIN) === 'metadataType',
        ).length;
        type = count + 1;
        const q = spelling(types);
        edits.push(...appendTo(text, types.node, typeElement(q), count + 1));
      } else {
        type = 1;
        const point = at('metadataTypes');
        const q = top;
        edits.push({
          start: point,
          end: point,
          text: `<${q('metadataTypes')} count="1">${typeElement(q)}</${q('metadataTypes')}>`,
        });
      }
    }
    // The future-metadata block.
    const future = (sections.get('futureMetadata') ?? []).find(
      (f) => getAttribute(f.node.attributes, 'name') === 'XLDAPR',
    );
    const futureBlock = (q: (l: string) => string) =>
      `<${q('bk')}>${FUTURE_BLOCK.replace(/<(\/?)(extLst|ext)\b/g, (_, slash, tag) => `<${slash}${q(tag)}`)}</${q('bk')}>`;
    let v: number;
    if (future) {
      v = blocks(future).length;
      const q = spelling(future);
      edits.push(...appendTo(text, future.node, futureBlock(q), v + 1));
    } else {
      v = 0;
      const point = at('futureMetadata');
      const q = top;
      edits.push({
        start: point,
        end: point,
        text: `<${q('futureMetadata')} name="XLDAPR" count="1">${futureBlock(q)}</${q('futureMetadata')}>`,
      });
    }
    // The cell-metadata block.
    const cells = sections.get('cellMetadata')?.[0];
    const cellBlock = (q: (l: string) => string) =>
      `<${q('bk')}><${q('rc')} t="${type}" v="${v}"/></${q('bk')}>`;
    if (cells) {
      const count = blocks(cells).length;
      this.index = count + 1;
      const q = spelling(cells);
      edits.push(...appendTo(text, cells.node, cellBlock(q), count + 1));
    } else {
      this.index = 1;
      const point = at('cellMetadata');
      const q = top;
      edits.push({
        start: point,
        end: point,
        text: `<${q('cellMetadata')} count="1">${cellBlock(q)}</${q('cellMetadata')}>`,
      });
    }
    this.edited = splice(text, edits);
    this.dynamic.add(String(this.index));
    this.modified = true;
    return this.index;
  }

  /** The part's text, with what was added. */
  serialize(): string {
    return this.edited ?? this.text;
  }
}

/**
 * An `xsd:unsignedInt` value (`"01"` is 1), or `undefined` if it is not one.
 * Whitespace is not collapsed away first, because Excel does not collapse it
 * (see {@link isTrue}): a padded number is no number to it.
 */
export function unsignedInt(value: string | undefined): number | undefined {
  return value !== undefined && /^\+?\d+$/.test(value)
    ? Number(value)
    : undefined;
}

/**
 * How to write new SpreadsheetML elements inside `parent`, a SpreadsheetML
 * element: under its own prefix, which is bound to SpreadsheetML there
 * whatever other declarations hide.
 */
function spelling(parent: Located): (local: string) => string {
  const name = parent.node.name;
  const colon = name.indexOf(':');
  const prefix = colon === -1 ? '' : name.slice(0, colon + 1);
  return (local) => prefix + local;
}

/** The `<bk>` children of an element. */
function blocks(parent: Located): Located[] {
  return children(parent).filter((c) => localIn(c, NS_MAIN) === 'bk');
}

/** Whether a future-metadata block holds dynamic array properties with `fDynamic="1"`. */
function isDynamic(block: Located): boolean {
  for (const list of children(block)) {
    if (localIn(list, NS_MAIN) !== 'extLst') continue;
    for (const ext of children(list))
      for (const properties of children(ext))
        if (
          localIn(properties, NS_XDA) === 'dynamicArrayProperties' &&
          isTrue(getAttribute(properties.node.attributes, 'fDynamic'))
        )
          return true;
  }
  return false;
}

/** Edits appending `xml` as the last child of `node`, with its `count` set. */
function appendTo(
  text: string,
  node: OutlineNode,
  xml: string,
  count: number,
): Edit[] {
  const open = text.slice(node.open.start, node.open.end);
  const edited = editTag(open, [['count', String(count)]]);
  if (node.open === node.close)
    return [
      {
        start: node.open.start,
        end: node.open.end,
        text: `${opened(edited)}${xml}</${node.name}>`,
      },
    ];
  return [
    { start: node.open.start, end: node.open.end, text: edited },
    { start: node.close.start, end: node.close.start, text: xml },
  ];
}
