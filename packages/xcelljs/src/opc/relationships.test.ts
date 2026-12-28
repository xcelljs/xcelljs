import { describe, expect, it } from 'vitest';

import { OpcError, XmlError } from '../util/errors';
import {
  RelationshipType,
  editRelationships,
  isExternal,
  parseRelationships,
  serializeRelationships,
} from './relationships';

const NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const rels = (body: string, root = 'Relationships') =>
  `<${root} xmlns="${NS}">${body}</${root}>`;

describe('parseRelationships', () => {
  it('reads relationships in order, keeping TargetMode only when present', () => {
    expect(
      parseRelationships(
        rels(
          '<Relationship Id="rId2" Type="t:a" Target="a.xml"/>' +
            '<Relationship Id="rId1" Type="t:b" Target="https://x.test/?a=1&amp;b=2" TargetMode="External"/>' +
            '<Relationship Id="rId3" Type="t:c" Target="c.xml" TargetMode="Internal"/>',
        ),
        '/_rels/.rels',
      ),
    ).toEqual([
      { id: 'rId2', type: 't:a', target: 'a.xml' },
      {
        id: 'rId1',
        type: 't:b',
        target: 'https://x.test/?a=1&b=2',
        targetMode: 'External',
      },
      { id: 'rId3', type: 't:c', target: 'c.xml', targetMode: 'Internal' },
    ]);
  });

  it('accepts a prefixed root and skips foreign elements and text', () => {
    const xml =
      `<p:Relationships xmlns:p="${NS}">\n  <p:Relationship Id="a" Type="t" Target="x"/>` +
      '<Other Id="b"/>\n</p:Relationships>';
    expect(parseRelationships(xml, '/_rels/.rels')).toEqual([
      { id: 'a', type: 't', target: 'x' },
    ]);
  });

  it('returns an empty list for an empty part', () => {
    expect(parseRelationships(rels(''), '/_rels/.rels')).toEqual([]);
  });

  it('refuses a wrong root element', () => {
    expect(() =>
      parseRelationships(rels('', 'Types'), '/x/_rels/a.rels'),
    ).toThrow(OpcError);
    expect(() =>
      parseRelationships(rels('', 'Types'), '/x/_rels/a.rels'),
    ).toThrow('/x/_rels/a.rels: root element is not <Relationships>');
  });

  it.each([
    '<Relationship Type="t" Target="x"/>',
    '<Relationship Id="a" Target="x"/>',
    '<Relationship Id="a" Type="t"/>',
  ])('refuses a relationship with a missing attribute: %s', (body) => {
    expect(() => parseRelationships(rels(body), '/_rels/.rels')).toThrow(
      '/_rels/.rels: <Relationship> needs Id, Type and Target',
    );
  });

  it('refuses duplicate ids', () => {
    const body =
      '<Relationship Id="a" Type="t" Target="x"/><Relationship Id="a" Type="u" Target="y"/>';
    expect(() => parseRelationships(rels(body), '/_rels/.rels')).toThrow(
      OpcError,
    );
    expect(() => parseRelationships(rels(body), '/_rels/.rels')).toThrow(
      '/_rels/.rels: duplicate relationship id a',
    );
  });

  it('propagates XML errors', () => {
    expect(() => parseRelationships('<Relationships>', '/_rels/.rels')).toThrow(
      XmlError,
    );
  });
});

describe('serializeRelationships', () => {
  it('writes relationships that parse back to the same values', () => {
    const list = [
      {
        id: 'rId1',
        type: RelationshipType.officeDocument,
        target: 'xl/workbook.xml',
      },
      {
        id: 'rId2',
        type: 't',
        target: 'https://x.test/?a="1"&b',
        targetMode: 'External',
      },
    ];
    const xml = serializeRelationships(list);
    expect(xml).toMatch(/^<\?xml version="1\.0"/);
    expect(xml).toContain(`<Relationships xmlns="${NS}">`);
    expect(xml).not.toContain('TargetMode="undefined"');
    expect(parseRelationships(xml, '/_rels/.rels')).toEqual(list);
  });

  it('writes an empty element for no relationships', () => {
    expect(serializeRelationships([])).toContain(
      `<Relationships xmlns="${NS}"/>`,
    );
  });
});

describe('isExternal', () => {
  it('is true only for TargetMode="External"', () => {
    expect(
      isExternal({ id: 'a', type: 't', target: 'x', targetMode: 'External' }),
    ).toBe(true);
    expect(
      isExternal({ id: 'a', type: 't', target: 'x', targetMode: 'Internal' }),
    ).toBe(false);
    expect(
      isExternal({ id: 'a', type: 't', target: 'x', targetMode: 'external' }),
    ).toBe(false);
    expect(isExternal({ id: 'a', type: 't', target: 'x' })).toBe(false);
  });
});

describe('RelationshipType', () => {
  it('uses the standard relationship type URIs', () => {
    expect(RelationshipType.officeDocument).toMatch(/\/officeDocument$/);
    expect(RelationshipType.calcChain).toMatch(/\/calcChain$/);
    expect(RelationshipType.digitalSignatureOrigin).toMatch(/\/origin$/);
    expect(RelationshipType.digitalSignature).toMatch(/\/signature$/);
  });
});

describe('editRelationships', () => {
  const a = { id: 'rId1', type: 't:a', target: 'a.xml' };
  const b = { id: 'rId2', type: 't:b', target: 'b.xml' };

  it('keeps everything the part carries, and changes only what differs', () => {
    const held = rels(
      '<!-- why these are here -->' +
        '<Relationship Id="rId1" Type="t:a" Target="a.xml"/>' +
        '<Relationship Id="rId2" Type="t:b" Target="b.xml"/>',
    );
    // The same relationships: the part comes back as it was written.
    expect(editRelationships(held, [a, b])).toBe(held);
    // Order is the file's, not the list's; adding goes at the end.
    const c = { id: 'rId3', type: 't:c', target: 'c.xml' };
    expect(editRelationships(held, [c, b, a])).toBe(
      rels(
        '<!-- why these are here -->' +
          '<Relationship Id="rId1" Type="t:a" Target="a.xml"/>' +
          '<Relationship Id="rId2" Type="t:b" Target="b.xml"/>' +
          '<Relationship Id="rId3" Type="t:c" Target="c.xml"/>',
      ),
    );
    // Removing takes out that element and nothing else.
    expect(editRelationships(held, [b])).toBe(
      rels(
        '<!-- why these are here -->' +
          '<Relationship Id="rId2" Type="t:b" Target="b.xml"/>',
      ),
    );
    // An id that says something else is written afresh, in its place.
    expect(
      editRelationships(held, [
        { ...a, target: 'moved.xml', targetMode: 'External' },
        b,
      ]),
    ).toBe(
      rels(
        '<!-- why these are here -->' +
          '<Relationship Id="rId1" Type="t:a" Target="moved.xml" TargetMode="External"/>' +
          '<Relationship Id="rId2" Type="t:b" Target="b.xml"/>',
      ),
    );
  });

  it('keeps how each one is written, down to the spelling', () => {
    // Prefixed, spread over lines, with attributes in another order and
    // ones this package does not write: an untouched relationship is
    // byte for byte what it was.
    const held =
      `<r:Relationships xmlns:r="${NS}">\n` +
      '  <r:Relationship Target=\'a.xml\' Id="rId1" Type="t:a" x="1"/>\n' +
      '</r:Relationships>';
    expect(editRelationships(held, [a])).toBe(held);
    expect(editRelationships(held, [a, b])).toBe(
      held.replace(
        '\n</r:Relationships>',
        '\n<Relationship Id="rId2" Type="t:b" Target="b.xml"/></r:Relationships>',
      ),
    );
  });

  it('opens a part written as one tag', () => {
    expect(editRelationships(`<Relationships xmlns="${NS}"/>`, [a])).toBe(
      rels('<Relationship Id="rId1" Type="t:a" Target="a.xml"/>'),
    );
    // With nothing to add there is nothing to open.
    expect(editRelationships(`<Relationships xmlns="${NS}"/>`, [])).toBe(
      `<Relationships xmlns="${NS}"/>`,
    );
  });

  it('gives nothing back for a part it cannot edit that way', () => {
    // Not relationships markup, and not markup at all: the caller writes
    // a part of its own instead.
    expect(editRelationships(rels('', 'Other'), [a])).toBeUndefined();
    expect(editRelationships('<Relationships', [a])).toBeUndefined();
    expect(editRelationships('', [a])).toBeUndefined();
    // An element that says too little to be a relationship is left alone.
    const odd = rels('<Relationship Id="rId9"/>');
    expect(editRelationships(odd, [])).toBe(odd);
    // So is any other element the part carries beside them.
    const beside = rels(
      '<Other/><Relationship Id="rId1" Type="t:a" Target="a.xml"/>',
    );
    expect(editRelationships(beside, [a])).toBe(beside);
    // So is anything deeper than the relationships themselves.
    const deep = rels(
      '<Relationship Id="rId1" Type="t:a" Target="a.xml"><x><y/></x></Relationship>',
    );
    expect(editRelationships(deep, [a])).toBe(deep);
    expect(editRelationships(deep, [])).toBe(rels(''));
  });
});
