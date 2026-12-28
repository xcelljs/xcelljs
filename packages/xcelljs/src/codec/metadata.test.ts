import { describe, expect, it } from 'vitest';

import { assertNamespacesBound } from '../testing/namespaces';
import { MetadataPart } from './metadata';
import { NS_MAIN } from './namespace';

const XDA =
  'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
const ROOT = (
  body: string,
  root = `<metadata xmlns="${NS_MAIN}" xmlns:xda="${XDA}">`,
) => `${root}${body}</metadata>`;
const TYPES = (...names: string[]) =>
  `<metadataTypes count="${names.length}">${names.map((n) => `<metadataType name="${n}"/>`).join('')}</metadataTypes>`;
const FUTURE = (...dynamic: string[]) =>
  `<futureMetadata name="XLDAPR" count="${dynamic.length}">${dynamic
    .map(
      (f) =>
        `<bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="${f}" fCollapsed="0"/></ext></extLst></bk>`,
    )
    .join('')}</futureMetadata>`;
const CELLS = (...rcs: string[]) =>
  `<cellMetadata count="${rcs.length}">${rcs.map((rc) => `<bk>${rc}</bk>`).join('')}</cellMetadata>`;

describe('cell metadata', () => {
  it('finds the blocks that mark dynamic array formulas', () => {
    const part = MetadataPart.parse(
      ROOT(
        TYPES('XLRICHVALUE', 'XLDAPR') +
          '<futureMetadata name="XLRICHVALUE" count="1"><bk/></futureMetadata>' +
          FUTURE('1', '0') +
          CELLS(
            '<rc t="2" v="0"/>',
            '<rc t="2" v="1"/>',
            '<rc t="1" v="0"/>',
            '<rc t="2" v="0"/><x/>',
          ) +
          '<valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata>',
      ),
    );
    expect([...part.dynamicCells()]).toEqual(['1', '4']);
    expect(part.editable).toBe(true);
    // An existing block is used as it is.
    expect(part.dynamicIndex()).toBe(1);
    expect(part.isModified).toBe(false);
    expect(part.dynamicIndex()).toBe(1);
  });

  it('reads booleans and numbers as Excel reads them, padding and all', () => {
    const part = MetadataPart.parse(
      ROOT(
        TYPES('XLDAPR') +
          FUTURE('true', ' 1 ', 'false') +
          CELLS(
            '<rc t="01" v="00"/>',
            '<rc t=" 1" v="+1"/>',
            '<rc t="1" v="2"/>',
            '<rc t="x" v="0"/>',
            '<rc t="1"/>',
          ),
      ),
    );
    // Only the first block: the second's `t` is padded, and the type the
    // third reads is flagged with a padded `1`.
    expect([...part.dynamicCells()]).toEqual(['1']);
  });

  it('writes new elements with the bindings where they go', () => {
    const OTHER = 'urn:other';
    const part = MetadataPart.parse(
      `<metadata xmlns="${NS_MAIN}" xmlns:s="${NS_MAIN}">` +
        TYPES('XLDAPR') +
        `<s:futureMetadata xmlns="${OTHER}" name="XLDAPR" count="0"/>` +
        `<s:cellMetadata xmlns="${OTHER}" count="0"></s:cellMetadata></metadata>`,
    );
    expect(part.dynamicIndex()).toBe(1);
    const xml = part.serialize();
    assertNamespacesBound(xml);
    expect(xml).toContain('<s:bk><s:extLst><s:ext uri=');
    expect(xml).toContain(
      '<s:cellMetadata xmlns="urn:other" count="1"><s:bk><s:rc t="1" v="0"/></s:bk></s:cellMetadata>',
    );
    expect([...MetadataPart.parse(xml).dynamicCells()]).toEqual(['1']);
    // Every binding hidden: the namespace is declared on the new element.
    const hidden = MetadataPart.parse(
      `<s:metadata xmlns:s="${NS_MAIN}">${TYPES('XLDAPR').replace(/<(\/?)metadata/g, '<$1s:metadata')}` +
        `<t:cellMetadata xmlns:t="${NS_MAIN}" xmlns:s="${OTHER}" count="0"></t:cellMetadata></s:metadata>`,
    );
    expect([...hidden.dynamicCells()]).toEqual([]);
    expect(hidden.dynamicIndex()).toBe(1);
    const declared = hidden.serialize();
    assertNamespacesBound(declared);
    expect(declared).toContain('<t:bk><t:rc t="1" v="0"/></t:bk>');
    const lone = MetadataPart.parse(
      `<s:metadata xmlns:s="${NS_MAIN}"><s:cellMetadata xmlns:s="${OTHER}" count="0"></s:cellMetadata></s:metadata>`,
    );
    lone.dynamicIndex();
    const loneXml = lone.serialize();
    assertNamespacesBound(loneXml);
    expect([...MetadataPart.parse(loneXml).dynamicCells()]).toEqual(['1']);
  });

  it('lists nothing for parts without the type or the blocks', () => {
    for (const text of [
      ROOT(TYPES('XLRICHVALUE')),
      ROOT(FUTURE('1') + CELLS('<rc t="1" v="0"/>')),
      ROOT(TYPES('XLDAPR') + FUTURE('1')),
      ROOT(
        TYPES('XLDAPR') +
          '<futureMetadata name="XLDAPR"><bk><extLst><ext><z:x xmlns:z="urn:z"/></ext></extLst><other/></bk></futureMetadata>' +
          CELLS('<rc t="1" v="0"/>', '<rc/>'),
      ),
    ])
      expect([...MetadataPart.parse(text).dynamicCells()]).toEqual([]);
  });

  it('adds a block to a part that has none, keeping what is there', () => {
    const text = ROOT(
      TYPES('XLRICHVALUE') +
        '<futureMetadata name="XLRICHVALUE" count="1"><bk/></futureMetadata>' +
        '<valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata>',
    );
    const part = MetadataPart.parse(text);
    expect(part.dynamicIndex()).toBe(1);
    expect(part.dynamicIndex()).toBe(1);
    expect(part.isModified).toBe(true);
    const xml = part.serialize();
    assertNamespacesBound(xml);
    expect(xml).toContain(
      '<metadataTypes count="2"><metadataType name="XLRICHVALUE"/><metadataType name="XLDAPR" minSupportedVersion="120000"',
    );
    expect(xml).toContain(
      '<futureMetadata name="XLRICHVALUE" count="1"><bk/></futureMetadata><futureMetadata name="XLDAPR" count="1"><bk><extLst>',
    );
    expect(xml).toContain(
      '</futureMetadata><cellMetadata count="1"><bk><rc t="2" v="0"/></bk></cellMetadata><valueMetadata',
    );
    expect([...MetadataPart.parse(xml).dynamicCells()]).toEqual(['1']);
  });

  it('adds after the last element, past ones in other namespaces', () => {
    const part = MetadataPart.parse(
      ROOT(TYPES('XLDAPR') + '<z:x xmlns:z="urn:z"/>' + CELLS('<rc t="1"/>')),
    );
    expect([...part.dynamicCells()]).toEqual([]);
    expect(part.dynamicIndex()).toBe(2);
    const xml = part.serialize();
    expect(xml).toContain(
      '<z:x xmlns:z="urn:z"/><futureMetadata name="XLDAPR" count="1">',
    );
    const last = MetadataPart.parse(ROOT(TYPES('XLRICHVALUE')));
    last.dynamicIndex();
    expect(last.serialize()).toMatch(
      /<\/futureMetadata><cellMetadata count="1"><bk><rc t="2" v="0"\/><\/bk><\/cellMetadata><\/metadata>$/,
    );
  });

  it('appends to existing lists, opening self-closing ones', () => {
    const part = MetadataPart.parse(
      ROOT(
        TYPES('XLDAPR') +
          FUTURE('0') +
          '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata><extLst/>',
      ),
    );
    expect(part.dynamicIndex()).toBe(2);
    const xml = part.serialize();
    expect(xml).toContain('<futureMetadata name="XLDAPR" count="2">');
    expect(xml).toContain(
      '<cellMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk></cellMetadata><extLst/>',
    );
    expect([...MetadataPart.parse(xml).dynamicCells()]).toEqual(['2']);
    const closed = MetadataPart.parse(
      ROOT(
        '<metadataTypes count="0"/><futureMetadata name="XLDAPR" count="0"/><cellMetadata count="0"/>',
      ),
    );
    expect(closed.dynamicIndex()).toBe(1);
    const opened = closed.serialize();
    expect(opened).toContain(
      '<metadataTypes count="1"><metadataType name="XLDAPR"',
    );
    expect(opened).toContain(
      '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>',
    );
    expect([...MetadataPart.parse(opened).dynamicCells()]).toEqual(['1']);
  });

  it('writes new elements with the root’s prefix', () => {
    const part = MetadataPart.parse(
      `<x:metadata xmlns:x="${NS_MAIN}"><x:extLst/></x:metadata>`,
    );
    expect(part.dynamicIndex()).toBe(1);
    const xml = part.serialize();
    assertNamespacesBound(xml);
    expect(xml).toBe(
      `<x:metadata xmlns:x="${NS_MAIN}"><x:metadataTypes count="1"><x:metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></x:metadataTypes>` +
        `<x:futureMetadata name="XLDAPR" count="1"><x:bk><x:extLst><x:ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties xmlns:xda="${XDA}" fDynamic="1" fCollapsed="0"/></x:ext></x:extLst></x:bk></x:futureMetadata>` +
        '<x:cellMetadata count="1"><x:bk><x:rc t="1" v="0"/></x:bk></x:cellMetadata><x:extLst/></x:metadata>',
    );
    expect([...MetadataPart.parse(xml).dynamicCells()]).toEqual(['1']);
  });

  it('creates a part as Excel writes one', () => {
    const part = MetadataPart.create();
    expect(part.isModified).toBe(true);
    expect([...part.dynamicCells()]).toEqual(['1']);
    expect(part.dynamicIndex()).toBe(1);
    expect(part.serialize()).toContain(
      '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>',
    );
  });

  it('lists the values a copy may carry, as their types say', () => {
    const types =
      '<metadataTypes count="4">' +
      // `true` spells the same as `1`. Whitespace around a value is not
      // collapsed away, because Excel does not collapse it; a type that a
      // paste leaves behind is not copied either.
      '<metadataType name="XLRICHVALUE" copy="true" pasteAll="1"/>' +
      '<metadataType name="XLKEPT"/>' +
      '<metadataType name="XLNOPASTE" copy="1" pasteAll="0"/>' +
      '<metadataType name="XLPADDED" copy=" true " pasteAll=" 1 "/>' +
      '</metadataTypes>';
    const part = MetadataPart.parse(
      ROOT(
        `${types}<valueMetadata count="6">` +
          // Copied; kept off copies; a type that is not there; no type at
          // all; and one whose type's flags are padded, which is no flag.
          '<bk><rc t="1" v="0"/></bk>' +
          '<bk><rc t="2" v="0"/></bk>' +
          '<bk><rc t="3" v="0"/></bk>' +
          '<bk><rc t="9" v="0"/></bk>' +
          '<bk><extLst/><rc v="0"/></bk>' +
          '<bk><rc t="4" v="0"/></bk>' +
          '</valueMetadata>',
      ),
    );
    expect([...part.copiedValues()]).toEqual([1]);
    // Nothing to go by: a part without the two sections, or one unread.
    expect([...MetadataPart.parse(ROOT(types)).copiedValues()]).toEqual([]);
    expect([
      ...MetadataPart.parse(
        ROOT(
          '<valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata>',
        ),
      ).copiedValues(),
    ]).toEqual([]);
    expect([...MetadataPart.parse('<metadata').copiedValues()]).toEqual([]);
  });

  it('keeps a part it cannot read, and refuses to add to it', () => {
    for (const text of [
      '<metadata',
      `<other xmlns="${NS_MAIN}"/>`,
      `<metadata xmlns="${NS_MAIN}"/>`,
    ]) {
      const part = MetadataPart.parse(text);
      expect(part.editable).toBe(false);
      expect([...part.dynamicCells()]).toEqual([]);
      expect(() => part.dynamicIndex()).toThrow(
        /cell metadata part cannot be read/,
      );
      expect(part.serialize()).toBe(text);
    }
  });
});
