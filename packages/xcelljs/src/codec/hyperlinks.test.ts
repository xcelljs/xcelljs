import { describe, expect, it } from 'vitest';

import { cpuMillis } from '../testing/cpu';
import { XmlError } from '../util/errors';
import {
  HYPERLINK_RELATIONSHIP,
  Hyperlinks,
  MAX_HYPERLINKS,
} from './hyperlinks';
import { NS_MAIN, NS_RELATIONSHIPS, Spelling } from './namespace';

const ns = Spelling.DEFAULT;
const rel = (id: string, target: string, type = HYPERLINK_RELATIONSHIP) => ({
  id,
  type,
  target,
  targetMode: 'External',
});
const MARKUP =
  '<hyperlinks><hyperlink ref="A1" r:id="rId1" tooltip="tip" z:k="v"/>' +
  '<hyperlink ref="B2:C3" location="Other!A1" display="go"/>' +
  '<hyperlink ref="D1" r:id="rId1"/><z:note/></hyperlinks>';

describe('Hyperlinks', () => {
  it('reads links on cells and ranges, resolving external targets', () => {
    const links = new Hyperlinks(MARKUP, ns, [
      rel('rId1', 'https://a.example/'),
    ]);
    expect(links.size).toBe(3); // <hyperlink>s only, not <z:note/>
    expect(links.isModified).toBe(false);
    expect(links.get(1, 1)).toEqual({
      url: 'https://a.example/',
      tooltip: 'tip',
    });
    expect(links.get(3, 3)).toEqual({ location: 'Other!A1', display: 'go' });
    expect(links.get(9, 9)).toBeUndefined();
    // A target that is missing from the relationships leaves only the rest.
    expect(new Hyperlinks(MARKUP, ns, []).get(1, 1)).toEqual({
      tooltip: 'tip',
    });
    expect(new Hyperlinks(undefined, ns, []).size).toBe(0);
  });

  it('adds links with new relationships and keeps original markup', () => {
    const links = new Hyperlinks(MARKUP, ns, [
      rel('rId1', 'https://a.example/'),
      rel('rId2', 'x', 'other'),
    ]);
    links.set(5, 1, { url: 'https://b.example/', tooltip: 'a & b' });
    links.set(6, 1, { location: "'My Sheet'!B2" });
    expect(links.isModified).toBe(true);
    expect(links.added).toEqual([rel('rId3', 'https://b.example/')]);
    expect(links.get(5, 1)).toEqual({
      url: 'https://b.example/',
      tooltip: 'a & b',
    });
    expect(links.body()).toBe(
      '<hyperlink ref="A1" r:id="rId1" tooltip="tip" z:k="v"/><hyperlink ref="B2:C3" location="Other!A1" display="go"/>' +
        '<hyperlink ref="D1" r:id="rId1"/><z:note/>' +
        '<hyperlink ref="A5" r:id="rId3" tooltip="a &amp; b"/>' +
        `<hyperlink ref="A6" location="'My Sheet'!B2"/>`,
    );
  });

  it('replaces and removes links, dropping relationships nothing uses', () => {
    const links = new Hyperlinks(MARKUP, ns, [
      rel('rId1', 'https://a.example/'),
    ]);
    links.set(1, 1, { url: 'https://new.example/' }); // rId1 is still used by D1
    expect(links.removed.size).toBe(0);
    links.set(4, 1, undefined); // nothing there: no change
    links.set(1, 4, undefined); // D1 was the last user of rId1
    expect([...links.removed]).toEqual(['rId1']);
    links.set(1, 1, undefined); // its new relationship goes too
    expect(links.added).toEqual([]);
    expect([...links.removed]).toEqual(['rId1', 'rId2']);
    expect(links.body()).not.toContain('ref="A1"');
    // A relationship of another type is never removed.
    const other = new Hyperlinks(
      '<hyperlinks><hyperlink ref="A1" r:id="rId9"/></hyperlinks>',
      ns,
      [rel('rId9', 'x', 'other')],
    );
    other.set(1, 1, undefined);
    expect(other.removed.size).toBe(0);
  });

  it('refuses edits inside a range link and invalid links', () => {
    const links = new Hyperlinks(MARKUP, ns, []);
    expect(() => links.set(2, 2, { url: 'https://x/' })).toThrow(
      /B2 is in the hyperlink over B2:C3/,
    );
    expect(() => links.set(9, 9, {})).toThrow(/needs a url or a location/);
    expect(() => links.set(9, 9, { url: 1 as unknown as string })).toThrow(
      TypeError,
    );
    expect(() => links.set(9, 9, { url: '' })).toThrow(/1–2079 characters/);
    expect(() => links.set(9, 9, { url: 'h'.repeat(2080) })).toThrow(/2079/);
    expect(() =>
      links.set(9, 9, { location: 'A1', tooltip: 't'.repeat(256) }),
    ).toThrow(/255/);
    expect(() => links.set(9, 9, { location: 'A\u0001' })).toThrow(XmlError);
    expect(links.isModified).toBe(false);
  });

  it('picks a relationship id nothing uses', () => {
    const links = new Hyperlinks(undefined, ns, [
      rel('rId1', 'x', 'other'),
      rel('rId2', 'y', 'other'),
    ]);
    links.set(1, 1, { url: 'https://a/' });
    links.set(1, 2, { url: 'https://b/' });
    links.set(1, 1, undefined); // rId3 is freed, but never handed out again
    links.set(1, 3, { url: 'https://c/' });
    expect(links.added.map((r) => r.id)).toEqual(['rId4', 'rId5']);
  });

  it('refuses to remove the last link when that would drop other elements', () => {
    const links = new Hyperlinks(
      '<hyperlinks><hyperlink ref="A1" location="B1"/><z:note/></hyperlinks>',
      ns,
      [],
    );
    expect(() => links.set(1, 1, undefined)).toThrow(
      /last one, and <hyperlinks>/,
    );
    links.set(1, 1, { location: 'C1' }); // replacing is fine
    links.set(2, 1, { location: 'D1' });
    links.set(1, 1, undefined); // another link keeps the container
    expect(links.size).toBe(1);
  });

  it('holds at most Excel’s number of links on a sheet', () => {
    const links = new Hyperlinks(undefined, ns, []);
    (links as unknown as { links: number }).links = MAX_HYPERLINKS;
    expect(() => links.set(1, 1, { location: 'A2' })).toThrow(/at most 66530/);
  });

  it('stays fast with many links', () => {
    const links = new Hyperlinks(undefined, ns, []);
    const start = cpuMillis();
    for (let row = 1; row <= 50_000; row++)
      links.set(row, 2, { url: `https://example.com/${row}` });
    for (let row = 1; row <= 50_000; row++)
      links.set(row, 2, { url: `https://example.org/${row}` }); // replace each
    // CPU milliseconds (`cpuMillis`). Finding the link to replace by
    // walking the 50,000 already there would be quadratic.
    expect(cpuMillis() - start).toBeLessThan(2000);
    expect(links.size).toBe(50_000);
    expect(links.added).toHaveLength(50_000);
    expect(links.get(25_000, 2)).toEqual({ url: 'https://example.org/25000' });
  });

  it('reads r:id declared inside the fragment when the part declares none', () => {
    const links = new Hyperlinks(
      '<hyperlinks xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
      new Spelling('', false, undefined),
      [rel('rId1', 'https://a/')],
    );
    expect(links.get(1, 1)).toEqual({ url: 'https://a/' });
    // An undeclared prefix binds nothing.
    const unbound = new Hyperlinks(
      '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
      new Spelling('', false, undefined),
      [rel('rId1', 'https://a/')],
    );
    expect(unbound.get(1, 1)).toEqual({});
  });

  it('judges links and relationship ids by namespace', () => {
    const links = new Hyperlinks(
      '<hyperlinks xmlns:z="urn:z">' +
        '<hyperlink ref="A1" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" rel:id="rId1"/>' +
        '<z:hyperlink ref="B1" r:id="rId1"/>' +
        '<hyperlink ref="C1" z:id="rId1" location="X1"/></hyperlinks>',
      ns,
      [rel('rId1', 'https://a/')],
    );
    expect(links.get(1, 1)).toEqual({ url: 'https://a/' });
    expect(links.get(1, 2)).toBeUndefined(); // not a SpreadsheetML hyperlink
    expect(links.get(1, 3)).toEqual({ location: 'X1' }); // z:id is not r:id
    expect(links.size).toBe(2);
  });

  it('lists links with their refs, skipping other elements', () => {
    const links = new Hyperlinks(
      '<hyperlinks xmlns:z="urn:z"><hyperlink ref="A1" r:id="rId1" tooltip="T"/><z:x/><hyperlink location="X"/><hyperlink ref="B2:C3" location="S!A1"/></hyperlinks>',
      ns,
      [rel('rId1', 'https://a/')],
    );
    links.set(9, 1, { url: 'https://b/' });
    expect(links.list()).toEqual([
      { ref: 'A1', url: 'https://a/', tooltip: 'T' },
      { ref: 'B2:C3', location: 'S!A1' },
      { ref: 'A9', url: 'https://b/' },
    ]);
  });

  it('reads links under any alias the part root declares', () => {
    const root = Spelling.fromRoot('worksheet', [
      { name: 'xmlns', value: NS_MAIN },
      { name: 'xmlns:r', value: NS_RELATIONSHIPS },
      { name: 'xmlns:h', value: NS_RELATIONSHIPS },
    ]);
    const links = new Hyperlinks(
      '<hyperlinks><hyperlink ref="A1" h:id="rId1"/></hyperlinks>',
      root,
      [rel('rId1', 'https://a/')],
    );
    expect(links.get(1, 1)).toEqual({ url: 'https://a/' });
  });

  it('writes new links with the bindings in effect inside <hyperlinks>', () => {
    const markup =
      '<hyperlinks xmlns="urn:other" xmlns:r="urn:other"><hyperlink ref="Z1"/></hyperlinks>';
    const links = new Hyperlinks(markup, ns, []);
    expect(links.size).toBe(0); // not SpreadsheetML here
    links.set(1, 1, { url: 'https://a/' });
    const body = links.body();
    expect(body).toBe(
      `<hyperlink ref="Z1"/><hyperlink xmlns="${NS_MAIN}" ref="A1" xmlns:r="${NS_RELATIONSHIPS}" r:id="rId1"/>`,
    );
    // Read back as written, the new link and its URL survive.
    const back = new Hyperlinks(
      `<hyperlinks xmlns="urn:other" xmlns:r="urn:other">${body}</hyperlinks>`,
      ns,
      links.added,
    );
    expect(back.get(1, 1)).toEqual({ url: 'https://a/' });
  });

  it('keeps a new link in SpreadsheetML when the part spells it r:', () => {
    const spelling = new Spelling('r', false, undefined);
    const links = new Hyperlinks(undefined, spelling, []);
    links.set(1, 1, { url: 'https://a/' });
    const body = links.body();
    expect(body).toBe(
      `<r:hyperlink ref="A1" xmlns:r1="${NS_RELATIONSHIPS}" r1:id="rId1"/>`,
    );
    const back = new Hyperlinks(
      `<r:hyperlinks>${body}</r:hyperlinks>`,
      spelling,
      links.added,
    );
    expect(back.get(1, 1)).toEqual({ url: 'https://a/' });
  });

  it('declares the relationships prefix when the part has none', () => {
    const links = new Hyperlinks(
      undefined,
      new Spelling('x', false, undefined),
      [],
    );
    links.set(1, 1, { url: 'https://a/' });
    expect(links.body()).toBe(
      '<x:hyperlink ref="A1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>',
    );
  });
});

describe('following row edits', () => {
  const insert = { axis: 'row', at: 2, count: 2 } as const;
  const remove = { axis: 'row', at: 1, count: -1 } as const;

  it('moves links with their cells, editing only their ref', () => {
    const links = new Hyperlinks(MARKUP, ns, [
      rel('rId1', 'https://a.example/'),
    ]);
    links.set(9, 1, { url: 'https://n.example/' });
    expect(links.checkShift(insert)).toBeUndefined();
    links.shift(insert);
    expect(links.isModified).toBe(true);
    // A1 and D1 stay; the range moves down; places stay as written.
    expect(links.list().map((l) => l.ref)).toEqual([
      'A1',
      'B4:C5',
      'D1',
      'A11',
    ]);
    expect(links.body()).toBe(
      '<hyperlink ref="A1" r:id="rId1" tooltip="tip" z:k="v"/><hyperlink ref="B4:C5" location="Other!A1" display="go"/>' +
        '<hyperlink ref="D1" r:id="rId1"/><z:note/><hyperlink ref="A11" r:id="rId2"/>',
    );
    expect(links.get(11, 1)).toEqual({ url: 'https://n.example/' });
    expect(links.get(5, 3)).toEqual({ location: 'Other!A1', display: 'go' });
  });

  it('drops links whose cells all go, keeping shared targets', () => {
    const links = new Hyperlinks(MARKUP, ns, [
      rel('rId1', 'https://a.example/'),
    ]);
    // A1 goes, D1 (same target) too; the range shrinks.
    links.shift(remove);
    expect(links.list().map((l) => l.ref)).toEqual(['B1:C2']);
    expect([...links.removed]).toEqual(['rId1']);
    const shared = new Hyperlinks(
      '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A5" r:id="rId1"/></hyperlinks>',
      ns,
      [rel('rId1', 'https://a.example/')],
    );
    shared.shift(remove);
    expect(shared.removed.size).toBe(0);
    expect(shared.get(4, 1)).toEqual({ url: 'https://a.example/' });
  });

  it('keeps what it cannot read, and refuses to drop other elements', () => {
    // A link without a ref stays as it is.
    const odd = new Hyperlinks(
      '<hyperlinks><hyperlink location="X"/><hyperlink ref="A1"/></hyperlinks>',
      ns,
      [],
    );
    expect(odd.checkShift(remove)).toBeUndefined();
    odd.shift(remove);
    expect(odd.body()).toBe('<hyperlink location="X"/>');
    const last = new Hyperlinks(
      '<hyperlinks><hyperlink ref="A1"/><z:x xmlns:z="urn:z"/></hyperlinks>',
      ns,
      [],
    );
    expect(last.checkShift(remove)).toMatch(/every hyperlink/);
    expect(last.checkShift(insert)).toBeUndefined();
    expect(
      new Hyperlinks(undefined, ns, []).checkShift(remove),
    ).toBeUndefined();
  });
});
