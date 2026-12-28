import { describe, expect, it } from 'vitest';

import { assertNamespacesBound } from '../testing/namespaces';
import { CommentsPart } from './comments';
import { NS_MAIN } from './namespace';

const PART = (body: string, root = `<comments xmlns="${NS_MAIN}">`) =>
  `<?xml version="1.0"?>${root}${body}</comments>`;
const text = (value: string) => ({ kind: 'string' as const, value });

describe('comments parts', () => {
  it('reads notes with their authors and text', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author><author>A&amp;B</author></authors><commentList>' +
          '<comment ref="B2" authorId="1"><text><r><rPr><b/></rPr><t>Bold</t></r><t>plain</t></text></comment>' +
          '<comment ref="A1" authorId="0"><text><t>first</t></text></comment>' +
          '<comment ref="A1" authorId="0"><text><t>again</t></text></comment>' +
          '<comment ref="A1:B2" authorId="0"/><comment ref="C3" authorId="7"/><z:comment xmlns:z="urn:z" ref="D4"/>' +
          '</commentList><extLst/>',
      ),
    )!;
    expect(part.size).toBe(3);
    expect(part.get(1, 1)).toEqual({ text: text('first'), author: 'Kim' });
    expect(part.get(2, 2)).toEqual({
      text: {
        kind: 'richText',
        runs: [{ text: 'plain' }, { text: 'Bold', font: { bold: true } }],
      },
      author: 'A&B',
    });
    // No <text>, and an author id that points nowhere.
    expect(part.get(3, 3)).toEqual({ text: text(''), author: undefined });
    expect(part.get(9, 9)).toBeUndefined();
    expect(part.entries().map(([row, col]) => [row, col])).toEqual([
      [2, 2],
      [1, 1],
      [3, 3],
    ]);
    expect(part.isModified).toBe(false);
    expect(part.isEmpty).toBe(false);
  });

  it('leaves out parts it cannot model', () => {
    expect(CommentsPart.parse('<comments')).toBeUndefined();
    expect(
      CommentsPart.parse(`<worksheet xmlns="${NS_MAIN}"/>`),
    ).toBeUndefined();
    expect(CommentsPart.parse(PART('<authors/>'))).toBeUndefined();
  });

  it('changes a note’s text and author, keeping its start tag', () => {
    const source = PART(
      '<authors><author>Kim</author></authors><commentList>' +
        '<comment ref="A1" authorId="0" shapeId="0" xr:uid="{1}"><text><t>old</t></text></comment>' +
        '<comment ref="C1" authorId="0"/></commentList>',
      `<comments xmlns="${NS_MAIN}" xmlns:xr="urn:xr">`,
    );
    const part = CommentsPart.parse(source)!;
    expect(part.serialize()).toBe(source);
    part.set(1, 1, text('new'), undefined);
    part.set(1, 3, text('self-closing'), 'Lee');
    expect(part.get(1, 1)).toEqual({ text: text('new'), author: 'Kim' });
    expect(part.serialize()).toBe(
      PART(
        '<authors><author>Kim</author><author>Lee</author></authors><commentList>' +
          '<comment ref="A1" authorId="0" shapeId="0" xr:uid="{1}"><text><t>new</t></text></comment>' +
          '<comment ref="C1" authorId="1"><text><t>self-closing</t></text></comment></commentList>',
        `<comments xmlns="${NS_MAIN}" xmlns:xr="urn:xr">`,
      ),
    );
  });

  it('adds notes in row-major order with new authors', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          '<comment ref="A1" authorId="0"/><comment ref="A3" authorId="0"/></commentList>',
      ),
    )!;
    part.set(2, 5, text('<b>'), 'Kim');
    part.set(3, 2, text('after A3'), undefined);
    part.set(1, 2, text('same row'), 'Kim');
    expect(part.serialize()).toContain(
      '<comment ref="A1" authorId="0"/><comment ref="B1" authorId="0"><text><t>same row</t></text></comment>' +
        '<comment ref="E2" authorId="0"><text><t>&lt;b&gt;</t></text></comment>' +
        '<comment ref="A3" authorId="0"/><comment ref="B3" authorId="1"><text><t>after A3</t></text></comment>',
    );
    expect(part.serialize()).toContain('<author>Kim</author><author></author>');
  });

  it('adds an authors list where there is none, with the root’s prefix', () => {
    const part = CommentsPart.parse(
      `<x:comments xmlns:x="${NS_MAIN}"><x:commentList/></x:comments>`,
    )!;
    part.set(1, 1, text('a'), 'Kim');
    expect(part.serialize()).toBe(
      `<x:comments xmlns:x="${NS_MAIN}"><x:authors><x:author>Kim</x:author></x:authors>` +
        '<x:commentList><x:comment ref="A1" authorId="0"><x:text><x:t>a</x:t></x:text></x:comment></x:commentList></x:comments>',
    );
  });

  it('keeps what it does not model when it writes', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author><z:x xmlns:z="urn:z"/></authors><commentList>' +
          '<comment authorId="0"/><comment ref="A1:B2" authorId="0"/></commentList><extLst/>',
      ),
    )!;
    part.set(1, 1, text('a'), 'Lee');
    expect(part.serialize()).toBe(
      PART(
        '<authors><author>Kim</author><z:x xmlns:z="urn:z"/><author>Lee</author></authors><commentList>' +
          '<comment authorId="0"/><comment ref="A1:B2" authorId="0"/>' +
          '<comment ref="A1" authorId="1"><text><t>a</t></text></comment></commentList><extLst/>',
      ),
    );
  });

  it('appends notes added in order without a search, and reuses authors', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author><author>Kim</author></authors><commentList>' +
          '<comment ref="B2" authorId="1"/></commentList>',
      ),
    )!;
    part.set(2, 3, text('same row'), 'Kim');
    part.set(3, 1, text('next row'), 'Kim');
    part.set(2, 1, text('before'), undefined);
    expect(part.entries().map(([row, col]) => [row, col])).toEqual([
      [2, 1],
      [2, 2],
      [2, 3],
      [3, 1],
    ]);
    // After the furthest note is removed, a note before its cell still goes last.
    part.remove(3, 1);
    part.set(2, 9, text('end'), undefined);
    expect(part.entries().at(-1)!.slice(0, 2)).toEqual([2, 9]);
    // The first of two equal names is the one used.
    expect(part.serialize()).toContain('<comment ref="C2" authorId="0">');
  });

  it('finds elements by namespace, whatever their prefix', () => {
    const part = CommentsPart.parse(
      `<comments xmlns="${NS_MAIN}" xmlns:s="${NS_MAIN}"><s:authors><s:author>Kim</s:author></s:authors>` +
        '<s:commentList><s:comment ref="A1" authorId="0"><s:text><s:t>old</s:t></s:text></s:comment>' +
        '<s:comment ref="B1" authorId="0"/></s:commentList></comments>',
    )!;
    expect(part.get(1, 1)).toEqual({ text: text('old'), author: 'Kim' });
    part.set(1, 1, text('new'), undefined);
    part.set(1, 2, text('opened'), undefined);
    part.set(1, 3, text('added'), 'Lee');
    // One comment per cell, each closed with its own prefix.
    expect(part.serialize()).toContain(
      '<s:authors><s:author>Kim</s:author><author>Lee</author></s:authors><s:commentList>' +
        '<s:comment ref="A1" authorId="0"><text><t>new</t></text></s:comment>' +
        '<s:comment ref="B1" authorId="0"><text><t>opened</t></text></s:comment>' +
        '<comment ref="C1" authorId="1"><text><t>added</t></text></comment></s:commentList>',
    );
  });

  it('declares what new elements need where bindings are local or hidden', () => {
    const OTHER = 'urn:other';
    const part = CommentsPart.parse(
      `<s:comments xmlns:s="${NS_MAIN}"><s:authors/>` +
        `<list:commentList xmlns:list="${NS_MAIN}" xmlns:s="${OTHER}" xmlns="${OTHER}">` +
        `<list:comment ref="A1" authorId="0"><x:text xmlns:x="${NS_MAIN}"><x:t>old</x:t></x:text></list:comment>` +
        '</list:commentList></s:comments>',
    )!;
    expect(part.get(1, 1)?.text).toEqual(text('old'));
    part.set(1, 1, text('new'), undefined);
    part.set(2, 1, text('added'), 'Kim');
    const xml = part.serialize();
    // The prefix declared on the old <x:text> is gone with it: <list:text> is used.
    expect(xml).toContain(
      '<list:comment ref="A1" authorId="0"><list:text><list:t>new</list:t></list:text></list:comment>' +
        '<list:comment ref="A2" authorId="0"><list:text><list:t>added</list:t></list:text></list:comment>',
    );
    assertNamespacesBound(xml);
    // And the result reads back the same, in SpreadsheetML.
    const back = CommentsPart.parse(xml)!;
    expect(back.entries().map(([r, c, n]) => [r, c, n.text])).toEqual([
      [1, 1, text('new')],
      [2, 1, text('added')],
    ]);
    const hidden = CommentsPart.parse(
      `<comments xmlns="${NS_MAIN}"><authors/><commentList xmlns="${OTHER}"/></comments>`,
    );
    expect(hidden).toBeUndefined(); // that <commentList> is not SpreadsheetML
    const deep = CommentsPart.parse(
      `<comments xmlns="${NS_MAIN}"><authors/><commentList>` +
        `<comment ref="A1" authorId="0" xmlns:z="${OTHER}"><text xmlns="${OTHER}"/></comment></commentList></comments>`,
    )!;
    deep.set(1, 1, text('x'), undefined);
    expect(deep.serialize()).toContain(
      // A <text> in another namespace is no text: it stays, after ours.
      `<comment ref="A1" authorId="0" xmlns:z="${OTHER}"><text><t>x</t></text><text xmlns="${OTHER}"/></comment>`,
    );
  });

  it('reads a note’s text by namespace when its prefixes change inside', () => {
    const OTHER = 'urn:other';
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          '<comment ref="A1" authorId="0"><s:text><t>old</t></s:text></comment>' +
          '<comment ref="A2" authorId="0"><text><s:r><s:rPr><b/><s:i/></s:rPr><s:t>bold</s:t></s:r></text></comment>' +
          `<comment ref="A3" authorId="0"><s:text><s:t>kept</s:t><s:t xmlns:s="${OTHER}">foreign</s:t></s:text></comment>` +
          '<comment ref="A4" authorId="0"><text><t>a</t><t xmlns="">none</t></text></comment>' +
          `<comment ref="A5" authorId="0"><s:text><s:r><s:rPr><s:b/><s:ext xmlns:s="${OTHER}"/></s:rPr><s:t>x</s:t></s:r></s:text></comment>` +
          '</commentList>',
        `<comments xmlns="${NS_MAIN}" xmlns:s="${NS_MAIN}">`,
      ),
    )!;
    expect(part.get(1, 1)?.text).toEqual(text('old'));
    expect(part.get(2, 1)?.text).toEqual({
      kind: 'richText',
      runs: [{ text: 'bold', font: { bold: true, italic: true } }],
    });
    expect(part.get(3, 1)?.text).toEqual(text('kept'));
    expect(part.get(4, 1)?.text).toEqual(text('a'));
    // A foreign element in the run's font keeps its namespace.
    expect(part.get(5, 1)?.text).toEqual({
      kind: 'richText',
      runs: [
        {
          text: 'x',
          font: {
            bold: true,
            extra: `<xcelljs-other:ext xmlns:xcelljs-other="${OTHER}" xmlns:s="${OTHER}"/>`,
          },
        },
      ],
    });
  });

  it('picks a prefix for foreign elements that the markup does not use', () => {
    const OTHER = 'urn:other';
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          `<comment ref="A1" authorId="0"><s:text><s:t>a</s:t><s:t xmlns:s="${OTHER}" xmlns:xcelljs-other="${OTHER}">b</s:t></s:text></comment>` +
          `<comment ref="A2" authorId="0"><xcelljs-other:text xmlns:xcelljs-other="${NS_MAIN}"><t>c</t><xcelljs-other:t xmlns:xcelljs-other="${OTHER}">d</xcelljs-other:t></xcelljs-other:text></comment>` +
          '</commentList>',
        `<comments xmlns="${NS_MAIN}" xmlns:s="${NS_MAIN}">`,
      ),
    )!;
    expect(part.get(1, 1)?.text).toEqual(text('a'));
    expect(part.get(2, 1)?.text).toEqual(text('c'));
  });

  it('keeps a changed comment’s other children', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          '<comment ref="A1" authorId="0"><text><t>old</t></text><commentPr locked="0"/><x14:meta/></comment>' +
          '<comment ref="B1" authorId="0"><x14:meta/></comment></commentList>',
        `<comments xmlns="${NS_MAIN}" xmlns:mc="urn:mc" xmlns:x14="urn:x14" mc:Ignorable="x14">`,
      ),
    )!;
    part.set(1, 1, text('new'), 'Lee');
    part.set(1, 2, text('first'), undefined);
    expect(part.serialize()).toContain(
      '<comment ref="A1" authorId="1"><text><t>new</t></text><commentPr locked="0"/><x14:meta/></comment>' +
        '<comment ref="B1" authorId="0"><text><t>first</t></text><x14:meta/></comment>',
    );
  });

  it('removes notes', () => {
    const part = CommentsPart.create();
    expect(part.isEmpty).toBe(true);
    part.set(1, 1, text('a'), undefined);
    expect(part.remove(1, 1)).toBe(true);
    expect(part.remove(1, 1)).toBe(false);
    expect(part.isEmpty).toBe(true);
    expect(part.serialize()).toContain(
      '<authors><author></author></authors><commentList></commentList>',
    );
    const kept = CommentsPart.parse(
      PART('<commentList><comment ref="A1:B2" authorId="0"/></commentList>'),
    )!;
    expect(kept.isEmpty).toBe(false);
  });
});

describe('following row and column edits', () => {
  const read = () =>
    CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          '<comment ref="A1" authorId="0"><text><t>a</t></text></comment>' +
          '<comment ref="B3" authorId="0" xr:uid="{U}" xmlns:xr="urn:xr"><text><t>b</t></text></comment>' +
          '<comment ref="C5" authorId="0"/>' +
          '</commentList>',
      ),
    )!;

  it('moves comments, rewriting only their ref', () => {
    const part = read();
    part.set(5, 3, text('changed'), undefined);
    part.set(9, 1, text('new'), 'Kim');
    expect(part.checkShift({ axis: 'row', at: 2, count: 2 })).toBeUndefined();
    const moves = part.shift({ axis: 'row', at: 2, count: 2 });
    expect(moves).toEqual([
      { from: { row: 3, col: 2 }, to: { row: 5, col: 2 } },
      { from: { row: 5, col: 3 }, to: { row: 7, col: 3 } },
      { from: { row: 9, col: 1 }, to: { row: 11, col: 1 } },
    ]);
    const xml = part.serialize();
    assertNamespacesBound(xml);
    expect(xml).toContain(
      '<comment ref="A1" authorId="0"><text><t>a</t></text></comment>' +
        '<comment ref="B5" authorId="0" xr:uid="{U}" xmlns:xr="urn:xr"><text><t>b</t></text></comment>' +
        '<comment ref="C7" authorId="0"><text><t>changed</t></text></comment>' +
        '<comment ref="A11" authorId="0"><text><t>new</t></text></comment>',
    );
    // Added after the last note, in order.
    part.set(12, 1, text('z'), 'Kim');
    expect(part.entries().map(([r, c]) => `${r}:${c}`)).toEqual([
      '1:1',
      '5:2',
      '7:3',
      '11:1',
      '12:1',
    ]);
  });

  it('moves more notes than a call takes arguments', () => {
    const count = 200_000;
    let body = '';
    for (let i = 1; i <= count; i++)
      body += `<comment ref="A${i}" authorId="0"/>`;
    const part = CommentsPart.parse(
      PART(`<authors/><commentList>${body}</commentList>`),
    )!;
    expect(part.shift({ axis: 'row', at: 1, count: 1 })).toHaveLength(count);
    expect(part.size).toBe(count);
    expect(part.get(count + 1, 1)).toBeDefined();
    expect(part.get(1, 1)).toBeUndefined();
  });

  it('moves along columns, drops deleted cells, and changes nothing below', () => {
    const part = read();
    expect(part.shift({ axis: 'row', at: 20, count: 1 })).toEqual([]);
    expect(part.isModified).toBe(false);
    part.shift({ axis: 'col', at: 2, count: -1 });
    expect(part.entries().map(([r, c]) => `${r}:${c}`)).toEqual(['1:1', '5:2']);
    expect(part.serialize()).toContain('<comment ref="B5" authorId="0"/>');
  });

  it('appends after the furthest note once moved, in any file order', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors/><commentList><comment ref="C5" authorId="0"/><comment ref="B5" authorId="0"/><comment ref="D5" authorId="0"/></commentList>',
      ),
    )!;
    part.shift({ axis: 'row', at: 1, count: 1 });
    part.set(6, 5, text('after'), '');
    expect(part.entries().map(([r, c]) => `${r}:${c}`)).toEqual([
      '6:3',
      '6:2',
      '6:4',
      '6:5',
    ]);
  });

  it('refuses comments it cannot read, and notes pushed off the sheet', () => {
    const odd = CommentsPart.parse(
      PART(
        '<authors/><commentList><comment ref="bad" authorId="0"/></commentList>',
      ),
    )!;
    expect(odd.checkShift({ axis: 'row', at: 1, count: 1 })).toMatch(
      /cannot read/,
    );
    const end = CommentsPart.create();
    end.set(1, 16_384, text('x'), '');
    expect(end.checkShift({ axis: 'col', at: 1, count: 1 })).toMatch(
      /push the note on XFD1 off the sheet/,
    );
    expect(end.checkShift({ axis: 'col', at: 1, count: -1 })).toBeUndefined();
  });
});

describe('copying notes', () => {
  it('copies a read comment with its markup, less its revision id', () => {
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          '<comment ref="B3" authorId="0" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{U}" xmlns:c="urn:c" c:uid="C"><text><r><rPr><b/></rPr><t>bold</t></r></text></comment>' +
          '<comment ref="C9" authorId="0"><text><t>last</t></text></comment>' +
          '</commentList>',
      ),
    )!;
    part.copy({ row: 3, col: 2 }, { row: 7, col: 2 });
    part.set(3, 2, text('changed'), undefined);
    part.copy({ row: 3, col: 2 }, { row: 12, col: 2 });
    part.set(1, 1, text('mine'), 'Lee');
    part.copy({ row: 1, col: 1 }, { row: 5, col: 1 });
    expect(part.entries().map(([r, c, n]) => [r, c, n.author])).toEqual([
      [1, 1, 'Lee'],
      [3, 2, 'Kim'],
      [5, 1, 'Lee'],
      [7, 2, 'Kim'],
      [9, 3, 'Kim'],
      [12, 2, 'Kim'],
    ]);
    const xml = part.serialize();
    assertNamespacesBound(xml);
    expect(xml).toContain(
      '<comment ref="B7" authorId="0" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:c" c:uid="C"><text><r><rPr><b/></rPr><t>bold</t></r></text></comment>',
    );
    // A changed comment's copy is written from the copy's place.
    expect(xml).toContain(
      '<comment ref="B12" authorId="0" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:c" c:uid="C"><text><t>changed</t></text></comment>',
    );
    expect(xml).toContain(
      '<comment ref="A5" authorId="1"><text><t>mine</t></text></comment>',
    );
  });
});

describe('copying the sheet', () => {
  it('gives a copy the part as it is now, less revision ids', () => {
    const xr =
      'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
    const part = CommentsPart.parse(
      PART(
        '<authors><author>Kim</author></authors><commentList>' +
          `<comment ref="B3" authorId="0" xmlns:xr="${xr}" xr:uid="{U}"><text><t>b</t></text></comment>` +
          '<comment ref="B3" authorId="0"><text><t>twice</t></text></comment>' +
          `<comment ref="C4" authorId="0" xmlns:xr="${xr}" xr:uid="{V}"><text><t>c</t></text></comment>` +
          '</commentList>',
      ),
    )!;
    part.set(4, 3, text('changed'), 'Lee');
    const copied = part.copiedText();
    assertNamespacesBound(copied);
    expect(copied).not.toContain('uid');
    expect(copied).toContain(
      `<comment ref="B3" authorId="0" xmlns:xr="${xr}"><text><t>b</t></text></comment>`,
    );
    // What it cannot read comes as it is.
    expect(copied).toContain('<t>twice</t>');
    expect(
      CommentsPart.parse(copied)!
        .entries()
        .map(([r, c, n]) => [r, c, n.author]),
    ).toEqual([
      [3, 2, 'Kim'],
      [4, 3, 'Lee'],
    ]);
    // The part itself is untouched.
    expect(part.serialize()).toContain('xr:uid="{U}"');
  });
});
