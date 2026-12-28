export { MAX_NAMESPACES, SaxParser } from './sax';
export type { SaxHandler, TagSpan, XmlAttribute } from './sax';
export { splice } from './splice';
export type { Edit } from './splice';
export { attr, childElements, localName, parseXml } from './tree';
export type { XmlElement, XmlNode } from './tree';
export {
  assertXmlText,
  escapeAttribute,
  escapeText,
  XML_DECLARATION,
  XmlWriter,
} from './writer';
