import { OpcError } from '../util/errors';
import { XmlWriter, attr, childElements, localName, parseXml } from '../xml';
import { extensionOf, partKey } from './part-name';

const NS_CONTENT_TYPES =
  'http://schemas.openxmlformats.org/package/2006/content-types';

/** The `[Content_Types].xml` stream: defaults by extension plus per-part overrides. */
export class ContentTypes {
  /** Extension (lower case) → [extension as written, content type]. */
  private readonly defaults = new Map<string, [string, string]>();
  /** Part key → [part name as written, content type]. */
  private readonly overrides = new Map<string, [string, string]>();

  static parse(xml: string): ContentTypes {
    const root = parseXml(xml);
    if (localName(root.name) !== 'Types')
      throw new OpcError('[Content_Types].xml: root element is not <Types>');
    const types = new ContentTypes();
    for (const child of childElements(root)) {
      const kind = localName(child.name);
      const contentType = attr(child, 'ContentType');
      if (kind === 'Default') {
        const extension = attr(child, 'Extension');
        if (extension === undefined || contentType === undefined) {
          throw new OpcError(
            '[Content_Types].xml: <Default> needs Extension and ContentType',
          );
        }
        types.defaults.set(extension.toLowerCase(), [extension, contentType]);
      } else if (kind === 'Override') {
        const partName = attr(child, 'PartName');
        if (partName === undefined || contentType === undefined) {
          throw new OpcError(
            '[Content_Types].xml: <Override> needs PartName and ContentType',
          );
        }
        types.overrides.set(partKey(partName), [partName, contentType]);
      }
    }
    return types;
  }

  clone(): ContentTypes {
    const copy = new ContentTypes();
    for (const [k, v] of this.defaults) copy.defaults.set(k, v);
    for (const [k, v] of this.overrides) copy.overrides.set(k, v);
    return copy;
  }

  get(partName: string): string | undefined {
    return (
      this.overrides.get(partKey(partName))?.[1] ??
      this.defaults.get(extensionOf(partName))?.[1]
    );
  }

  /** Records a part's content type, using an Override unless the extension default already matches. */
  set(partName: string, contentType: string): void {
    const fallback = this.defaults.get(extensionOf(partName))?.[1];
    if (fallback === contentType) this.overrides.delete(partKey(partName));
    else this.overrides.set(partKey(partName), [partName, contentType]);
  }

  setDefault(extension: string, contentType: string): void {
    this.defaults.set(extension.toLowerCase(), [extension, contentType]);
  }

  remove(partName: string): void {
    this.overrides.delete(partKey(partName));
  }

  serialize(): string {
    const writer = new XmlWriter()
      .declaration()
      .open('Types', { xmlns: NS_CONTENT_TYPES });
    for (const [extension, contentType] of this.defaults.values()) {
      writer.leaf('Default', {
        Extension: extension,
        ContentType: contentType,
      });
    }
    for (const [partName, contentType] of this.overrides.values()) {
      writer.leaf('Override', { PartName: partName, ContentType: contentType });
    }
    return writer.close().toString();
  }
}
