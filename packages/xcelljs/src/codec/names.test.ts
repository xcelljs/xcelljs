import { describe, expect, it } from 'vitest';

import {
  attributeIn,
  children,
  decodeNumericReferences,
  decodeReferences,
  enter,
  localIn,
  readMentions,
  withoutNumber,
} from './names';
import { outline } from './outline';

describe('names by namespace', () => {
  it('follows declarations down the tree', () => {
    const root = enter(
      new Map(),
      outline(
        '<a:root xmlns:a="urn:a"><b:x xmlns:b="urn:a" b:id="1" c:id="2" plain="3"/><y xmlns="urn:a"/><a:z xmlns:a="urn:other"/></a:root>',
        1,
      ),
    );
    expect(localIn(root, 'urn:a')).toBe('root');
    const [x, y, z] = children(root);
    expect(localIn(x!, 'urn:a')).toBe('x');
    expect(attributeIn(x!, 'urn:a', 'id')).toBe('1');
    expect(attributeIn(x!, 'urn:a', 'plain')).toBeUndefined();
    expect(attributeIn(x!, 'urn:a', 'missing')).toBeUndefined();
    expect(attributeIn(x!, 'urn:none', 'id')).toBeUndefined();
    expect(localIn(y!, 'urn:a')).toBe('y');
    expect(localIn(z!, 'urn:a')).toBeUndefined();
    // Without declarations an element shares its parent's bindings.
    expect(enter(root.bindings, x!.node).bindings.get('b')).toBe('urn:a');
    expect(enter(root.bindings, outline('<p/>', 0)).bindings).toBe(
      root.bindings,
    );
  });

  it('decodes entity references too, for searching', () => {
    // Once: a reference spelling out another stays one.
    expect(decodeReferences('&#38;amp;&#x26;lt;&AMP;&#x110000;')).toBe(
      '&amp;&lt;&AMP;&#x110000;',
    );
    expect(decodeReferences('A&amp;B&lt;&gt;&quot;&apos;&#33;&unknown;')).toBe(
      'A&B<>"\'!&unknown;',
    );
  });

  it('decodes numeric character references', () => {
    expect(decodeNumericReferences('a&#49;&#x32;&#X33;&#x110000;&amp;')).toBe(
      'a123&#x110000;&amp;',
    );
  });
});

describe('readMentions', () => {
  it('reads decoded values, joining text split by CDATA or comments', () => {
    expect(
      readMentions(
        '<p a="x&amp;y"><s:worksheetSource xmlns:s="urn:s" sheet="My Data" name="Sales"/><f>Da<![CDATA[ta!]]>A<!-- c -->1<?pi x?></f><g>B</g></p>',
      ),
    ).toEqual({
      text: 'x&y\nurn:s\nmy data\nsales\ndata!a1\nb',
      sheets: ['my data'],
      // The table a pivot cache reads, apart from the rest.
      sources: ['sales'],
      // The `<f>` elements apart: what a chart reads its data with.
      formulas: ['data!a1'],
    });
    // A cache consolidating several ranges names each one's sheet.
    expect(
      readMentions('<p><rangeSet ref="A1:B2" sheet="Data"/></p>').sheets,
    ).toEqual(['data']);
    // Not well-formed: searched as decoded text.
    expect(
      readMentions('<p><f>Data&#33;A1</f><s sheet = "X" name = "T"'),
    ).toEqual({
      text: '<p><f>data!a1</f><s sheet = "x" name = "t"',
      sheets: ['x'],
      sources: ['t'],
      formulas: ['<p><f>data!a1</f><s sheet = "x" name = "t"'],
    });
  });
});

describe('withoutNumber', () => {
  it('takes off the digits a name ends in', () => {
    for (const [name, left] of [
      ['Button 12', 'Button '],
      ['a1b', 'a1b'],
      ['12', ''],
      ['', ''],
    ] as const)
      expect(withoutNumber(name)).toBe(left);
  });
});
