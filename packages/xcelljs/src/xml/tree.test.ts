import { describe, expect, it } from 'vitest';

import { XmlError } from '../util/errors';
import { attr, childElements, localName, parseXml } from './index';

const SAMPLE =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<root xmlns:r="urn:r" a="1" r:id=\'rId1\'>' +
  '<!-- note --><t xml:space="preserve"> A &amp; B &lt;&#x41;&#66;&gt; </t>' +
  '<c/><![CDATA[<raw> & stuff]]><v attr="x&quot;y&#10;z	w">값</v></root>';

describe('parseXml', () => {
  it('builds an element tree', () => {
    const root = parseXml(SAMPLE);
    expect(root.name).toBe('root');
    expect(attr(root, 'r:id')).toBe('rId1');
    expect(childElements(root).map((e) => e.name)).toEqual(['t', 'c', 'v']);
    expect(root.children).toContain('<raw> & stuff');
  });

  it('merges adjacent text and CDATA into one string child', () => {
    const root = parseXml('<a>x &amp; <![CDATA[<y>]]>z<b/>w<![CDATA[]]></a>');
    expect(root.children).toEqual([
      'x & <y>z',
      { name: 'b', attributes: [], children: [] },
      'w',
    ]);
  });

  it('nests elements and ignores comments and processing instructions', () => {
    const root = parseXml(
      '<?xml version="1.0"?><!--c--><a><b k="v"><c/></b><?pi x?></a>',
    );
    expect(root).toEqual({
      name: 'a',
      attributes: [],
      children: [
        {
          name: 'b',
          attributes: [{ name: 'k', value: 'v' }],
          children: [{ name: 'c', attributes: [], children: [] }],
        },
      ],
    });
  });

  it('keeps whitespace text between elements', () => {
    expect(parseXml('<a>\n <b/>\n</a>').children).toHaveLength(3);
  });

  it('throws XmlError for malformed input', () => {
    expect(() => parseXml('<a>')).toThrow(XmlError);
    expect(() => parseXml('')).toThrow('document has no root element');
  });
});

describe('attr', () => {
  it('returns the value of a named attribute or undefined', () => {
    const root = parseXml('<a x="1" r:id="2"/>');
    expect(attr(root, 'x')).toBe('1');
    expect(attr(root, 'r:id')).toBe('2');
    expect(attr(root, 'id')).toBeUndefined();
  });
});

describe('childElements', () => {
  it('returns only element children', () => {
    expect(childElements(parseXml('<a>t</a>'))).toEqual([]);
  });
});

describe('localName', () => {
  it('strips a namespace prefix', () => {
    expect(localName('r:id')).toBe('id');
    expect(localName('id')).toBe('id');
    expect(localName('a:b:c')).toBe('b:c');
  });
});
