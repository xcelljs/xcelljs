import { describe, expect, it } from 'vitest';

import { SpreadsheetError } from '../util/errors';
import { NS_MAIN, Spelling } from './namespace';
import {
  SharedStringsPart,
  parseStringItem,
  serializeStringItem,
} from './shared-strings';

describe('shared strings', () => {
  const ns = Spelling.DEFAULT;

  it('reads the same values read-only, without keeping entry objects', () => {
    const long = 'a value of more than thirteen characters';
    const xml = `<sst xmlns="${NS_MAIN}"><si><t>a</t></si><si><r><rPr><b/></rPr><t>b</t></r></si><si><t>a</t></si><si><t>${long}</t></si></sst>`;
    const full = SharedStringsPart.parse(xml);
    const lean = SharedStringsPart.parse(xml, { readOnly: true });
    expect(lean.length).toBe(4);
    for (let i = 0; i < 4; i++) expect(lean.get(i)).toEqual(full.get(i));
    expect(lean.get(0)).not.toBe(lean.get(0)); // a fresh object per read
    expect(full.get(0)).toBe(full.get(0)); // the table's own object
    expect(lean.get(4)).toBeUndefined();
    expect(lean.isModified).toBe(false);
  });

  it('keeps appended rich text as it was when added', () => {
    const part = SharedStringsPart.create();
    const value = {
      kind: 'richText' as const,
      runs: [{ text: 'before', font: { bold: true } }],
    };
    expect(part.indexOf(value)).toBe(0);
    value.runs[0]!.text = 'after';
    expect(part.get(0)).toEqual({
      kind: 'richText',
      runs: [{ text: 'before', font: { bold: true } }],
    });
    // The changed object is new content: a new entry, not entry 0.
    expect(part.indexOf(value)).toBe(1);
    expect(
      part.indexOf({
        kind: 'richText',
        runs: [{ text: 'before', font: { bold: true } }],
      }),
    ).toBe(0);
    const xml = part.serialize()!;
    expect(xml).toContain('<t>before</t>');
    expect(xml).toContain('<t>after</t>');
  });

  it('builds its lookups on first use and keeps duplicates apart', () => {
    const xml = `<sst xmlns="${NS_MAIN}" count="3"><si><t>a</t></si><si><t>a</t></si></sst>`;
    const part = SharedStringsPart.parse(xml);
    const second = part.get(1)!;
    expect(part.indexOf(second)).toBe(1); // its own entry, not the first "a"
    expect(part.indexOf({ kind: 'string', value: 'a' })).toBe(0);
    expect(part.indexOf({ kind: 'string', value: 'new' })).toBe(2);
    expect(part.indexOf({ kind: 'string', value: 'new' })).toBe(2);
    expect(part.get(2)).toEqual({ kind: 'string', value: 'new' });
    expect(part.serialize()).toContain('<si><t>new</t></si></sst>');
    expect(part.serialize()).toContain('uniqueCount="3"');
  });

  it('adds nothing for a string that cannot be written', () => {
    const part = SharedStringsPart.create();
    expect(() => part.indexOf({ kind: 'string', value: '\ud800' })).toThrow();
    expect(part.isModified).toBe(false);
    expect(part.indexOf({ kind: 'string', value: 'good' })).toBe(0);
    expect(part.serialize()).toContain('uniqueCount="1"');
  });

  it('reads plain, rich and phonetic items', () => {
    expect(
      parseStringItem('<si><t xml:space="preserve"> a &amp; b </t></si>', ns),
    ).toEqual({
      kind: 'string',
      value: ' a & b ',
    });
    expect(
      parseStringItem(
        '<si><r><rPr><b/><rFont val="Arial"/></rPr><t>x</t></r><r><t>y</t></r></si>',
        ns,
      ),
    ).toEqual({
      kind: 'richText',
      runs: [{ text: 'x', font: { bold: true, name: 'Arial' } }, { text: 'y' }],
    });
    // Phonetic runs are not part of the value.
    expect(
      parseStringItem(
        '<si><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh></si>',
        ns,
      ),
    ).toEqual({
      kind: 'string',
      value: '漢字',
    });
  });

  it('serializes with xml:space only when needed', () => {
    expect(serializeStringItem({ kind: 'string', value: 'a<b' }, ns)).toBe(
      '<si><t>a&lt;b</t></si>',
    );
    expect(serializeStringItem({ kind: 'string', value: ' pad' }, ns)).toBe(
      '<si><t xml:space="preserve"> pad</t></si>',
    );
  });

  it('appends without touching existing items and keeps count consistent', () => {
    const part = SharedStringsPart.parse(
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="2">' +
        '<si><t>a</t><rPh sb="0" eb="1"><t>ア</t></rPh></si><si><t>b</t></si></sst>',
    );
    expect(part.indexOf({ kind: 'string', value: 'b' })).toBe(1);
    expect(part.serialize()).toBeUndefined();
    expect(part.indexOf({ kind: 'string', value: 'c' })).toBe(2);
    part.setReferenceCount(4);
    expect(part.serialize()).toBe(
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="3">' +
        '<si><t>a</t><rPh sb="0" eb="1"><t>ア</t></rPh></si><si><t>b</t></si><si><t>c</t></si></sst>',
    );
  });

  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const x = new Spelling('x', false, 'r');

  it('rejects a root that is not <sst>', () => {
    expect(() => SharedStringsPart.parse(`<worksheet xmlns="${NS}"/>`)).toThrow(
      SpreadsheetError,
    );
  });

  it('reads CDATA, empty <t/>, escapes and runs without text', () => {
    expect(
      parseStringItem('<si><t><![CDATA[a<b]]>&amp;c</t></si>', ns),
    ).toEqual({
      kind: 'string',
      value: 'a<b&c',
    });
    expect(parseStringItem('<si><t/></si>', ns)).toEqual({
      kind: 'string',
      value: '',
    });
    expect(parseStringItem('<si/>', ns)).toEqual({ kind: 'string', value: '' });
    expect(parseStringItem('<si><t>a_x0009_b</t></si>', ns)).toEqual({
      kind: 'string',
      value: 'a\tb',
    });
    expect(parseStringItem('<si><r><rPr><i/></rPr></r></si>', ns)).toEqual({
      kind: 'richText',
      runs: [{ text: '', font: { italic: true } }],
    });
  });

  it('keeps leading <t> text as the first run of rich text', () => {
    expect(
      parseStringItem(
        '<x:is><x:t>lead</x:t><x:r><x:t>run</x:t></x:r></x:is>',
        x,
      ),
    ).toEqual({
      kind: 'richText',
      runs: [{ text: 'lead' }, { text: 'run' }],
    });
  });

  it('serializes rich text with run properties, prefixes and tags', () => {
    expect(
      serializeStringItem(
        {
          kind: 'richText',
          runs: [
            { text: 'bold\n', font: { bold: true, name: 'Arial' } },
            { text: 'x\u0001' },
          ],
        },
        x,
        'is',
      ),
    ).toBe(
      '<x:is><x:r><x:rPr><x:b/><x:rFont val="Arial"/></x:rPr>' +
        '<x:t xml:space="preserve">bold\n</x:t></x:r>' +
        '<x:r><x:t>x_x0001_</x:t></x:r></x:is>',
    );
    expect(serializeStringItem({ kind: 'string', value: 'end ' }, ns)).toBe(
      '<si><t xml:space="preserve">end </t></si>',
    );
  });

  it('creates an empty table that appends without adding count', () => {
    const part = SharedStringsPart.create();
    expect(part.isModified).toBe(false);
    expect(part.get(0)).toBeUndefined();
    expect(part.indexOf({ kind: 'string', value: 'a' })).toBe(0);
    part.setReferenceCount(1);
    expect(part.serialize()).toMatch(
      /<sst xmlns="[^"]+" count="1" uniqueCount="1"><si><t>a<\/t><\/si><\/sst>$/,
    );
  });

  it('never adds count when the attribute is absent', () => {
    const text = `<sst xmlns="${NS}" uniqueCount="1"><si><t>a</t></si></sst>`;
    const part = SharedStringsPart.parse(text);
    part.setReferenceCount(7);
    expect(part.isModified).toBe(false);
    expect(part.serialize()).toBeUndefined();
    part.indexOf({ kind: 'string', value: 'b' });
    expect(part.serialize()).toBe(
      `<sst xmlns="${NS}" uniqueCount="2"><si><t>a</t></si><si><t>b</t></si></sst>`,
    );
  });

  it('leaves count alone when it already matches, and updates it alone otherwise', () => {
    const text = `<sst xmlns="${NS}" count="2" uniqueCount="1"><si><t>a</t></si></sst>`;
    const part = SharedStringsPart.parse(text);
    part.setReferenceCount(2);
    expect(part.serialize()).toBeUndefined();
    part.setReferenceCount(5);
    expect(part.isModified).toBe(true);
    expect(part.serialize()).toBe(
      `<sst xmlns="${NS}" count="5" uniqueCount="1"><si><t>a</t></si></sst>`,
    );
    part.setReferenceCount(2);
    expect(part.serialize()).toBeUndefined();
  });

  it('reuses the first index of duplicated plain strings', () => {
    const part = SharedStringsPart.parse(
      `<sst xmlns="${NS}"><si><t>a</t></si><si><t>a</t></si><other/></sst>`,
    );
    expect(part.length).toBe(2);
    expect(part.indexOf({ kind: 'string', value: 'a' })).toBe(0);
  });

  it('reuses rich text by identity, not by content', () => {
    const part = SharedStringsPart.parse(
      `<x:sst xmlns:x="${NS}"><x:si><x:r><x:t>r</x:t></x:r></x:si></x:sst>`,
    );
    const existing = part.get(0)!;
    expect(existing.kind).toBe('richText');
    expect(part.indexOf(existing)).toBe(0);
    const copy = { kind: 'richText' as const, runs: [{ text: 'r' }] };
    expect(part.indexOf(copy)).toBe(1);
    expect(part.indexOf(copy)).toBe(1);
    expect(part.serialize()).toBe(
      `<x:sst xmlns:x="${NS}" uniqueCount="2"><x:si><x:r><x:t>r</x:t></x:r></x:si>` +
        '<x:si><x:r><x:t>r</x:t></x:r></x:si></x:sst>',
    );
  });
});

describe('reading a whole table in one pass', () => {
  const NSM = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  it('decodes plain, CDATA, rich, phonetic and foreign content like parseStringItem', () => {
    const items = [
      '<si><t>plain _x0041_</t></si>',
      '<si><t><![CDATA[<cdata> & more]]></t></si>',
      '<si><t>lead</t><r><rPr><b/><rFont val="Arial"/></rPr><t>bold</t></r><r><t xml:space="preserve"> tail</t></r></si>',
      '<si><r><t>only run</t></r></si>',
      '<si><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh><phoneticPr fontId="0"/></si>',
      '<si/>',
      '<si><![CDATA[outside t]]><t>inside</t></si>',
    ];
    const part = SharedStringsPart.parse(
      `<sst xmlns="${NSM}" count="7" uniqueCount="7"><extLst/>${items.join('')}<other><t>no</t></other></sst>`,
    );
    const entries = items.map((_, i) => part.get(i));
    expect(entries).toEqual(
      items.map((xml) => parseStringItem(xml, Spelling.DEFAULT)),
    );
    expect(entries[1]).toEqual({
      kind: 'string',
      value: '<cdata> & more',
    });
  });

  it('rejects a root that is not <sst>', () => {
    expect(() => SharedStringsPart.parse(`<foo xmlns="${NSM}"/>`)).toThrow(
      /expected <sst>/,
    );
  });

  it('reads a run spelled with another prefix, font and all', () => {
    const part = SharedStringsPart.parse(
      `<sst xmlns="${NSM}" xmlns:x="${NSM}" count="1" uniqueCount="1">` +
        '<si><x:r><x:rPr><x:b/></x:rPr><x:t>bold</x:t></x:r></si></sst>',
    );
    expect(part.get(0)).toEqual({
      kind: 'richText',
      runs: [{ text: 'bold', font: { bold: true } }],
    });
  });

  it('reads an entry whose own element declares the prefix it uses', () => {
    const part = SharedStringsPart.parse(
      `<sst xmlns="${NSM}" count="2" uniqueCount="2"><si><t>a</t></si>` +
        `<x:si xmlns:x="${NSM}"><x:t>b</x:t></x:si></sst>`,
    );
    expect(part.get(0)).toEqual({ kind: 'string', value: 'a' });
    expect(part.get(1)).toEqual({ kind: 'string', value: 'b' });
  });

  it('reads an entry spelled with another prefix for the same namespace', () => {
    // Dropping one does not only lose it: every entry after it moves
    // up, so a cell pointing at index 2 silently gets the wrong text.
    const part = SharedStringsPart.parse(
      `<sst xmlns="${NSM}" xmlns:x="${NSM}" count="3" uniqueCount="3">` +
        '<si><t>a</t></si><x:si><x:t>b</x:t></x:si><si><t>c</t></si></sst>',
    );
    expect(part.get(0)).toEqual({ kind: 'string', value: 'a' });
    expect(part.get(1)).toEqual({ kind: 'string', value: 'b' });
    expect(part.get(2)).toEqual({ kind: 'string', value: 'c' });
  });
});
