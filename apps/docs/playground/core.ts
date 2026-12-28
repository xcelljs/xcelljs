/**
 * Everything the demo uses from the core, in one place. Cell editing goes
 * through the public API (`Workbook`); the package inspector also needs the
 * internal ZIP/OPC/XML layers, which are not part of the public API.
 */
export { Workbook } from '../../../packages/xcelljs/src/index';
export { OpcPackage } from '../../../packages/xcelljs/src/opc/index';
export type {
  OpcIssue,
  Relationship,
} from '../../../packages/xcelljs/src/opc/index';
export {
  PACKAGE_ROOT,
  isExternal,
  isRelationshipsPart,
  sourceOfRelationshipsPart,
} from '../../../packages/xcelljs/src/opc/index';
export { ZipReader } from '../../../packages/xcelljs/src/zip/index';
export type { ZipInput } from '../../../packages/xcelljs/src/zip/index';
export { SaxParser } from '../../../packages/xcelljs/src/xml/index';
export type { XmlAttribute } from '../../../packages/xcelljs/src/xml/index';
export {
  bytesEqual,
  utf8Decode,
  utf8Encode,
} from '../../../packages/xcelljs/src/util/bytes';
