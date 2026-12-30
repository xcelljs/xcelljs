import type {
  ZipEntry,
  ZipInput,
  ZipReadLimits,
  ZipWriterOptions,
} from '../zip';
import type { Relationship } from './relationships';

import {
  collectStream,
  streamFromBytes,
  utf8Decode,
  utf8Encode,
} from '../util/bytes';
import { OpcError } from '../util/errors';
import { ZipReader, ZipWriter } from '../zip';
import { ContentTypes } from './content-types';
import {
  CONTENT_TYPES_ZIP_NAME,
  PACKAGE_ROOT,
  isRelationshipsPart,
  partKey,
  partNameToZipName,
  relationshipsPartFor,
  resolveTarget,
  sourceOfRelationshipsPart,
  zipNameToPartName,
} from './part-name';
import {
  RelationshipType,
  editRelationships,
  isExternal,
  parseRelationships,
  serializeRelationships,
} from './relationships';

const RELATIONSHIPS_CONTENT_TYPE =
  'application/vnd.openxmlformats-package.relationships+xml';

export interface OpcReadOptions {
  limits?: Partial<ZipReadLimits>;
}

export interface OpcWriteOptions extends ZipWriterOptions {
  /**
   * When the package was modified, drop parts that would become false
   * statements: the formula calculation chain (a cache Excel rebuilds) and
   * digital signatures (which no longer match the content). Default `true`.
   * Unmodified packages are always written back unchanged.
   */
  dropStaleParts?: boolean;
}

export interface OpcIssue {
  readonly severity: 'error' | 'warning';
  readonly message: string;
}

/** One ZIP item: a part, or a directory entry carried along for fidelity. */
interface Item {
  readonly zipName: string;
  /** Undefined for directory entries, which are not parts. */
  readonly partName: string | undefined;
  /** Where the original bytes live; copied verbatim if `data` is unset. */
  readonly source: ZipEntry | undefined;
  data: Uint8Array | undefined;
}

/**
 * An Open Packaging Conventions package (the container format of .xlsx).
 *
 * Every part is kept, whether or not anything above this layer understands it
 * (P2). Parts that are not modified are written back by copying their compressed bytes verbatim, so an unmodified package
 * round-trips to the same part contents, part order and compression.
 */
export class OpcPackage {
  private constructor(
    private items: Item[],
    private index: Map<string, Item>,
    private contentTypes: ContentTypes,
    private readonly contentTypesSource: ZipEntry | undefined,
    private modified: boolean,
    private relationshipsCache: Map<string, Relationship[]>,
  ) {}

  /** Creates an empty package. */
  static create(): OpcPackage {
    const types = new ContentTypes();
    types.setDefault('rels', RELATIONSHIPS_CONTENT_TYPE);
    types.setDefault('xml', 'application/xml');
    return new OpcPackage([], new Map(), types, undefined, true, new Map());
  }

  static async open(
    input: ZipInput,
    options: OpcReadOptions = {},
  ): Promise<OpcPackage> {
    const zip = await ZipReader.open(input, options.limits);
    const contentTypesEntry = zip.entries.find(
      (e) => e.name.toLowerCase() === CONTENT_TYPES_ZIP_NAME.toLowerCase(),
    );
    if (!contentTypesEntry)
      throw new OpcError('not an OPC package: [Content_Types].xml is missing');
    const contentTypes = ContentTypes.parse(
      utf8Decode(await contentTypesEntry.bytes()),
    );

    const items: Item[] = [];
    const index = new Map<string, Item>();
    for (const entry of zip.entries) {
      if (entry === contentTypesEntry) continue;
      const partName = entry.isDirectory
        ? undefined
        : zipNameToPartName(entry.name);
      const item: Item = {
        zipName: entry.name,
        partName,
        source: entry,
        data: undefined,
      };
      items.push(item);
      if (partName !== undefined) {
        const key = partKey(partName);
        if (index.has(key))
          throw new OpcError(`part names differ only by case: ${partName}`);
        index.set(key, item);
      }
    }
    return new OpcPackage(
      items,
      index,
      contentTypes,
      contentTypesEntry,
      false,
      new Map(),
    );
  }

  /** Whether anything was changed since the package was opened. */
  get isModified(): boolean {
    return this.modified;
  }

  /**
   * Part names in package order. An item whose name leads out of the package
   * (`../x`) is not a part: it is kept in the file and not named here.
   */
  get partNames(): string[] {
    return this.items.flatMap((item) =>
      item.partName === undefined ? [] : [item.partName],
    );
  }

  has(partName: string): boolean {
    return this.index.has(partKey(partName));
  }

  contentTypeOf(partName: string): string | undefined {
    return this.contentTypes.get(partName);
  }

  async read(partName: string): Promise<Uint8Array> {
    const item = this.require(partName);
    if (item.data) return item.data;
    return item.source!.bytes();
  }

  /** Streams a part's bytes; a part read from a file is inflated as it is read. */
  async stream(partName: string): Promise<ReadableStream<Uint8Array>> {
    const item = this.require(partName);
    return item.data ? streamFromBytes(item.data) : item.source!.stream();
  }

  async readText(partName: string): Promise<string> {
    return utf8Decode(await this.read(partName));
  }

  /** Relationships whose source is `source` (a part name, or `/` for the package). */
  async relationships(
    source: string = PACKAGE_ROOT,
  ): Promise<readonly Relationship[]> {
    const relsPart = relationshipsPartFor(source);
    const key = partKey(relsPart);
    const cached = this.relationshipsCache.get(key);
    if (cached) return cached;
    const relationships = this.has(relsPart)
      ? parseRelationships(await this.readText(relsPart), relsPart)
      : [];
    this.relationshipsCache.set(key, relationships);
    return relationships;
  }

  /** The part a relationship points to, or `undefined` for external targets. */
  targetOf(source: string, relationship: Relationship): string | undefined {
    return isExternal(relationship)
      ? undefined
      : resolveTarget(source, relationship.target);
  }

  /** Follows the first relationship of `type` from `source`. */
  async findTarget(source: string, type: string): Promise<string | undefined> {
    const relationship = (await this.relationships(source)).find(
      (r) => r.type === type,
    );
    return relationship ? this.targetOf(source, relationship) : undefined;
  }

  /** Adds or replaces a part. A content type is required unless one already applies. */
  setPart(partName: string, data: Uint8Array, contentType?: string): void {
    const zipName = partNameToZipName(partName);
    if (partKey(zipName) === partKey(CONTENT_TYPES_ZIP_NAME))
      throw new OpcError('[Content_Types].xml is managed by the package');
    if (contentType !== undefined) this.contentTypes.set(partName, contentType);
    if (this.contentTypes.get(partName) === undefined) {
      throw new OpcError(`${partName}: no content type; pass one to setPart()`);
    }
    const existing = this.index.get(partKey(partName));
    if (existing) {
      existing.data = data;
    } else {
      const item: Item = {
        zipName,
        partName,
        source: undefined,
        data,
      };
      this.items.push(item);
      this.index.set(partKey(partName), item);
    }
    if (isRelationshipsPart(partName))
      this.relationshipsCache.delete(partKey(partName));
    this.modified = true;
  }

  /** Replaces the relationships of `source`, removing the relationships part when empty. */
  async setRelationships(
    source: string,
    relationships: readonly Relationship[],
  ): Promise<void> {
    const relsPart = relationshipsPartFor(source);
    if (relationships.length === 0) {
      if (this.has(relsPart)) this.removeItem(relsPart);
    } else {
      const contentType =
        this.contentTypes.get(relsPart) ?? RELATIONSHIPS_CONTENT_TYPE;
      this.setPart(
        relsPart,
        utf8Encode(await this.rels(relsPart, relationships)),
        contentType,
      );
    }
    this.relationshipsCache.set(partKey(relsPart), [...relationships]);
    this.modified = true;
  }

  /**
   * The text of a relationships part holding these: the one the package
   * has, changed where it differs, so that everything else it carries
   * stays (P2). A part the package does not have, or one that cannot be
   * read as relationships markup, is written afresh.
   */
  private async rels(
    relsPart: string,
    relationships: readonly Relationship[],
  ): Promise<string> {
    if (this.has(relsPart)) {
      try {
        const edited = editRelationships(
          await this.readText(relsPart),
          relationships,
        );
        if (edited !== undefined) return edited;
      } catch {
        // Bytes that are not text at all: written afresh, as before.
      }
    }
    return serializeRelationships(relationships);
  }

  /**
   * Removes a part together with its own relationships part, its content-type
   * override, and every relationship in the package that targets it.
   */
  async removePart(partName: string): Promise<void> {
    this.require(partName);
    const relsPart = relationshipsPartFor(partName);
    if (this.has(relsPart)) this.removeItem(relsPart);
    this.removeItem(partName);

    const key = partKey(partName);
    for (const candidate of this.partNames.filter(isRelationshipsPart)) {
      const source = sourceOfRelationshipsPart(candidate);
      const relationships = await this.relationships(source);
      const kept = relationships.filter((r) => {
        const target = this.targetOf(source, r);
        return target === undefined || partKey(target) !== key;
      });
      if (kept.length !== relationships.length)
        await this.setRelationships(source, kept);
    }
    this.modified = true;
  }

  /** Structural problems: missing content types, dangling internal relationships. */
  async check(): Promise<OpcIssue[]> {
    const issues: OpcIssue[] = [];
    for (const item of this.items) {
      if (item.partName === undefined) continue;
      // setPart() refuses parts without a content type, so this can only be a
      // source file's own defect, carried through unchanged (P2) and reported.
      if (this.contentTypes.get(item.partName) === undefined) {
        issues.push({
          severity: 'warning',
          message: `${item.partName}: no content type`,
        });
      }
    }
    for (const relsPart of this.partNames.filter(isRelationshipsPart)) {
      const source = sourceOfRelationshipsPart(relsPart);
      if (source !== PACKAGE_ROOT && !this.has(source)) {
        issues.push({
          severity: 'warning',
          message: `${relsPart}: source part ${source} does not exist`,
        });
      }
      for (const relationship of await this.relationships(source)) {
        const target = this.targetOf(source, relationship);
        if (target !== undefined && !this.has(target)) {
          issues.push({
            severity: 'warning',
            message: `${relsPart}: ${relationship.id} targets missing part ${target}`,
          });
        }
      }
    }
    return issues;
  }

  /** Serializes the package to ZIP bytes. */
  async write(options: OpcWriteOptions = {}): Promise<Uint8Array<ArrayBuffer>> {
    const stream = await this.writeStream(options);
    return collectStream(stream);
  }

  /** Serializes the package as a stream of ZIP bytes. */
  async writeStream(
    options: OpcWriteOptions = {},
  ): Promise<ReadableStream<Uint8Array>> {
    const target = await this.forWriting(options);
    const writer = new ZipWriter(options);
    void target.emit(writer).catch((error: unknown) => writer.abort(error));
    return writer.readable;
  }

  private async emit(writer: ZipWriter): Promise<void> {
    if (!this.modified && this.contentTypesSource) {
      await writer.addRaw(
        this.contentTypesSource.name,
        await this.contentTypesSource.raw(),
      );
    } else {
      await writer.add(
        CONTENT_TYPES_ZIP_NAME,
        utf8Encode(this.contentTypes.serialize()),
      );
    }
    for (const item of this.items) {
      if (item.data) await writer.add(item.zipName, item.data);
      else await writer.addRaw(item.zipName, await item.source!.raw());
    }
    await writer.close();
  }

  /**
   * The package as {@link write} would write it: the parts a save
   * drops are already gone. A caller that must look at what will
   * actually be written — the check before a save does — takes this
   * and writes it with `dropStaleParts: false`, so that what was
   * looked at and what goes out are one and the same object.
   *
   * @internal
   */
  async forWriting(options: OpcWriteOptions = {}): Promise<OpcPackage> {
    // Always a copy, never the live package. Writing a part is three
    // steps — commit, look it over, emit — and a `setPart` landing
    // between the last two put a part into the very package going out,
    // behind the check: measured 2026-12-22, a formula committed in
    // that gap was written with nothing said. The copy is shallow, so
    // it shares every part's bytes and costs a few maps.
    const copy = this.clone();
    if (this.modified && options.dropStaleParts !== false)
      await copy.dropStaleParts();
    return copy;
  }

  private async dropStaleParts(): Promise<void> {
    const officeDocument = await this.findTarget(
      PACKAGE_ROOT,
      RelationshipType.officeDocument,
    );
    if (officeDocument && this.has(officeDocument)) {
      const calcChain = await this.findTarget(
        officeDocument,
        RelationshipType.calcChain,
      );
      if (calcChain && this.has(calcChain)) await this.removePart(calcChain);
    }
    const origin = await this.findTarget(
      PACKAGE_ROOT,
      RelationshipType.digitalSignatureOrigin,
    );
    if (origin && this.has(origin)) {
      for (const relationship of await this.relationships(origin)) {
        if (relationship.type !== RelationshipType.digitalSignature) continue;
        const signature = this.targetOf(origin, relationship);
        if (signature && this.has(signature)) await this.removePart(signature);
      }
      await this.removePart(origin);
    }
  }

  private clone(): OpcPackage {
    const items = this.items.map((item) => ({ ...item }));
    const index = new Map<string, Item>();
    for (const item of items)
      if (item.partName !== undefined) index.set(partKey(item.partName), item);
    return new OpcPackage(
      items,
      index,
      this.contentTypes.clone(),
      this.contentTypesSource,
      this.modified,
      new Map(this.relationshipsCache),
    );
  }

  private removeItem(partName: string): void {
    const key = partKey(partName);
    this.items = this.items.filter(
      (item) => item.partName === undefined || partKey(item.partName) !== key,
    );
    this.index.delete(key);
    this.contentTypes.remove(partName);
    if (isRelationshipsPart(partName)) this.relationshipsCache.set(key, []);
    this.modified = true;
  }

  private require(partName: string): Item {
    const item = this.index.get(partKey(partName));
    if (!item) throw new OpcError(`no such part: ${partName}`);
    return item;
  }
}
